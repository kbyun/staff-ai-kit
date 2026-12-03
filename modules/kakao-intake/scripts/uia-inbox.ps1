function Read-KakaoUiaInbox {
    param($Paths)
    $file = Join-Path $Paths.State 'uia-inbox.json'
    if ([IO.File]::Exists($file)) {
        $saved = Read-KakaoJson $file
        if ($saved.rooms -isnot [array]) { throw '카카오톡 화면 수집 기록을 읽을 수 없습니다.' }
        return $saved
    }
    return [pscustomobject]@{ rooms = @() }
}

function Save-KakaoUiaInbox {
    param($Paths, $Inbox)
    Write-KakaoAtomic (Join-Path $Paths.State 'uia-inbox.json') (ConvertTo-Json -InputObject $Inbox -Depth 8 -Compress)
    foreach ($room in $Inbox.rooms) {
        if ($room.gap) { Invalidate-KakaoRoomCandidates $Paths $room.room }
    }
}

function Find-KakaoUiaAnchor {
    param([object[]]$Previous, [object[]]$Current)
    # 직전 화면의 마지막 글을 포함하는 가장 긴 순서를 찾는다. 같은 분의 동일 문구는 주변 글로 확인한다.
    for ($length = [Math]::Min($Previous.Count, $Current.Count); $length -ge 1; $length--) {
        $ends = @(for ($start = 0; $start -le $Current.Count - $length; $start++) {
            $same = $true
            for ($i = 0; $i -lt $length; $i++) {
                if (-not [string]::Equals($Current[$start + $i].raw_id, $Previous[$Previous.Count - $length + $i], [StringComparison]::Ordinal)) {
                    $same = $false
                    break
                }
            }
            if ($same) { $start + $length - 1 }
        })
        if ($ends.Count -eq 1) {
            $end = $ends[0]
            # 같은 화면은 그대로 둔다. 바뀐 화면은 짧은 맞장구와 인사만으로 이어졌다고 확정하지 않는다.
            if ($length -eq $Previous.Count -and $length -eq $Current.Count) { return $end }
            $context = @($Current[($end - $length + 1)..$end] | Where-Object {
                $row = $_
                $body = [regex]::Replace($row.text, '[\p{P}\p{S}\s]', '')
                $repeats = @($Previous | Where-Object { [string]::Equals($_, $row.raw_id, [StringComparison]::Ordinal) }).Count -gt 1 -or
                    @($Current | Where-Object { [string]::Equals($_.raw_id, $row.raw_id, [StringComparison]::Ordinal) }).Count -gt 1
                $row.screen_kind -ceq 'message' -and $row.message_type -cne 'attachment' -and $body.Length -gt 2 -and
                    $body -cnotmatch '^(?i:감사합니다|고맙습니다|감사해요|고마워요|알겠습니다|확인했습니다|확인했어요|좋아요|네+|예+|넵+|넹+|응+|ㅇ+|ㅎ+|ㅋ+)$' -and
                    -not ($repeats -and $body.Length -le 12)
            })
            if ($context.Count -eq 0) { return -1 }
            return $end
        }
        if ($ends.Count -gt 1) { return -1 }
    }
    return -1
}

function Update-KakaoUiaRoom {
    param($State, [object[]]$Rows)
    # 읽지 않음 표시는 앱에서 사라지거나 위치가 바뀐다. 화면 연속성 판단에 쓰지 않는다.
    $anchors = @($Rows | Where-Object { $_.screen_kind -cne 'unread' })
    $fingerprints = @($anchors | ForEach-Object { $_.raw_id })
    $latest = [DateTimeOffset]::MinValue
    if ($anchors.Count -gt 0) { $latest = ConvertTo-KakaoTime $anchors[-1].time }

    if (-not $State.started) {
        $State.started = $true
        $State.anchors = $fingerprints
        $State.latest = $latest.ToString('o')
        return
    }

    $index = Find-KakaoUiaAnchor $State.anchors $anchors
    $oldLatest = ConvertTo-KakaoTime $State.latest
    $missing = $State.anchors.Count -gt 0 -and $index -lt 0
    if ($index -ge 0 -and $anchors[$index].time_source -cin @('observed', 'uia_inferred_date') -and
        (ConvertTo-KakaoTime $anchors[$index].time) -ne $oldLatest) { $missing = $true }

    if ($missing) {
        $State.gap = $true
        $State.floor = $oldLatest.ToString('o')
        if ($latest -gt $oldLatest) {
            $State.anchors = $fingerprints
            $State.latest = $latest.ToString('o')
        }
        return
    }

    $after = -1
    if ($index -ge 0) {
        $after = [Array]::IndexOf($Rows, $anchors[$index])
        if ($after -lt 0) { throw '카카오톡 화면의 글 순서를 확인할 수 없습니다.' }
    }
    $floor = ConvertTo-KakaoTime $State.floor
    $collected = [DateTimeOffset]::UtcNow.ToString('o')
    $advanced = $anchors.Count -gt $index + 1
    $new = @(for ($i = $after + 1; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        $time = ConvertTo-KakaoTime $row.time
        if ($time -lt $oldLatest -or $time -le $floor -or ($row.screen_kind -ceq 'unread' -and -not $advanced)) { continue }
        # 같은 분의 동일 문구도 보관한다. 반복 수집 시에는 화면 위치를 먼저 맞춘다.
        $row.raw_id = [Guid]::NewGuid().ToString('N')
        $row | Add-Member -NotePropertyName collected_at -NotePropertyValue $collected
        $row
    })
    $State.pending = @($State.pending) + $new
    if ($latest -ge $oldLatest) {
        $State.anchors = $fingerprints
        # 날짜 구분선이 없는 오래된 화면을 다시 읽을 때 날짜를 오늘로 바꾸지 않는다.
        if ($advanced) { $State.latest = $latest.ToString('o') }
    }
}

function Receive-KakaoUiaRoom {
    param($Paths, $Inbox, $Room, $Adapter)
    if (-not (Get-KakaoFlag $Room 'intake' $true)) { return }
    $existing = @($Inbox.rooms | Where-Object { [string]::Equals($_.room, $Room.name, [StringComparison]::Ordinal) })
    $state = $null
    if ($existing.Count -eq 1 -and $existing[0].members -eq $Room.members) { $state = $existing[0] }
    $temp = Join-Path $Paths.State ("uia-read-$([Guid]::NewGuid().ToString('N')).jsonl")
    $result = [ordered]@{ status = 'ok'; reason = $null; gap = $false; members_verified = $false; baseline = $false; state = $state }
    try {
        $null = & (Join-Path $Adapter.Dir 'read.ps1') -Room $Room.name -ExpectMembers $Room.members -Since ([DateTimeOffset]::MinValue) -Out $temp
        if (-not [IO.File]::Exists($temp)) { throw '카카오톡 화면에서 글 목록을 읽지 못했습니다.' }
        $rows = @(Read-KakaoJsonLines $temp)
        foreach ($row in $rows) { $null = ConvertTo-KakaoMessage $row $Room.name 'uia' }
        if ($null -eq $state) {
            $state = [pscustomobject]@{
                room = $Room.name; members = $Room.members; started = $false; anchors = @(); pending = @()
                latest = [DateTimeOffset]::MinValue.ToString('o'); floor = [DateTimeOffset]::MinValue.ToString('o'); gap = ($existing.Count -gt 0)
            }
        }
        $result.baseline = -not $state.started
        Update-KakaoUiaRoom $state $rows
        $Inbox.rooms = @($Inbox.rooms | Where-Object { -not [string]::Equals($_.room, $Room.name, [StringComparison]::Ordinal) }) + @($state)
        $result.members_verified = $true
        $result.state = $state
    } catch {
        $result.status = 'read_error'
        $result.reason = $_.Exception.Message
    } finally {
        [IO.File]::Delete($temp)
    }
    if ($null -ne $result.state) { $result.gap = $result.state.gap }
    if ($result.gap) {
        $warning = '놓친 글이 있을 수 있음. 이 구간은 방에서 직접 확인하거나 내보낸 대화 파일로 메워 주세요.'
        if ($null -eq $result.reason) { $result.reason = $warning } else { $result.reason += " $warning" }
    } elseif ($result.baseline) {
        $result.reason = '현재 화면의 마지막 글을 기준으로 삼았습니다. 다음 새 글부터 정리합니다.'
    }
    return [pscustomobject]$result
}
