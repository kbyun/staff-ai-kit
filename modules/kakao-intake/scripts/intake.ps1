[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkDir,
    [string]$Since
)

. (Join-Path $PSScriptRoot 'common.ps1')
. (Join-Path $PSScriptRoot 'uia-inbox.ps1')

function Save-IntakeBatch {
    param($Paths, $Batch, $Hashes, [string]$SeenPath)

    if ($Batch.day -cnotmatch '^\d{4}-\d{2}-\d{2}$') { throw '수집 기록의 날짜를 확인해 주세요.' }
    $dayDir = Join-Path $Paths.Results $Batch.day
    $null = [IO.Directory]::CreateDirectory($dayDir)
    $newPath = Join-Path $dayDir '새글.jsonl'
    $existing = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    foreach ($record in (Read-KakaoJsonLines $newPath)) {
        $null = $existing.Add($record.message_hash)
    }

    $lines = foreach ($record in $Batch.messages) {
        $null = $Hashes.Add($record.message_hash)
        if ($existing.Add($record.message_hash)) {
            ConvertTo-Json -InputObject $record -Depth 5 -Compress
        }
    }
    if (@($lines).Count -gt 0 -and $null -ne $lines) {
        $old = ''
        if ([IO.File]::Exists($newPath)) {
            $old = [IO.File]::ReadAllText($newPath, $script:KakaoUtf8)
        }
        Write-KakaoAtomic $newPath ($old + ($lines -join "`n") + "`n")
    } elseif (-not [IO.File]::Exists($newPath)) {
        Write-KakaoAtomic $newPath ''
    }

    $state = [ordered]@{ hashes = @($Hashes); room_starts = @($Batch.room_starts) }
    Write-KakaoAtomic $SeenPath (ConvertTo-Json -InputObject $state -Depth 5 -Compress)
    return $newPath
}

$paths = Get-KakaoPaths $WorkDir
$lock = Enter-KakaoLock $paths
try {
    Initialize-KakaoSendHistory $paths
    $settings = Read-KakaoSettings $paths
    $today = [DateTimeOffset]::Now
    $day = $today.ToString('yyyy-MM-dd', $script:KakaoCulture)
    $floor = [DateTimeOffset]$today.Date
    if ($PSBoundParameters.ContainsKey('Since')) { $floor = ConvertTo-KakaoTime $Since }

    $seenPath = Join-Path $paths.State 'seen.json'
    $pendingPath = Join-Path $paths.State 'pending-intake.json'
    $hashes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    $starts = @()
    if ([IO.File]::Exists($seenPath)) {
        $seen = Read-KakaoJson $seenPath
        foreach ($hash in $seen.hashes) { $null = $hashes.Add($hash) }
        $starts = @($seen.room_starts)
    }
    $messages = New-Object 'System.Collections.Generic.List[object]'
    $batchHashes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    $recovered = 0
    $inbox = $null
    $consumedUia = New-Object 'System.Collections.Generic.List[object]'
    $blockedUia = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    if ([IO.File]::Exists($pendingPath)) {
        $pending = Read-KakaoJson $pendingPath
        # 복구 글은 이미 저장됐더라도 이번 처리 후보에 넣는다. 완료 전에는 대기 파일을 지우지 않는다.
        foreach ($row in $pending.messages) {
            $registered = @($settings.rooms | Where-Object { [string]::Equals($_.name, $row.room, [StringComparison]::Ordinal) })
            if ($registered.Count -ne 1 -or -not (Get-KakaoFlag $registered[0] 'intake' $true)) { continue }
            $msg = ConvertTo-KakaoMessage $row $row.room $row.adapter
            if (-not [string]::Equals($msg.message_hash, $row.message_hash, [StringComparison]::Ordinal)) { throw '복구할 글의 식별 정보가 맞지 않습니다.' }
            if ($batchHashes.Add($msg.message_hash)) { $messages.Add($msg); $recovered++ }
        }
        $starts = @($pending.room_starts)
        foreach ($blocked in (Get-KakaoField $pending 'uia_blocked_rooms' @())) { $null = $blockedUia.Add($blocked) }
    }
    $intakeRooms = @($settings.rooms | Where-Object { Get-KakaoFlag $_ 'intake' $true })
    $progress = foreach ($room in $intakeRooms) {
        $record = [ordered]@{ room = $room.name; status = 'ok'; new = 0; reason = $null; target_verification = 'not_verified'; members_verified = $false; gap = $false; unreadable_count = 0; unreadable_notice = $null; deleted_count = 0; deleted_notice = $null; edited_count = 0; changed_unconfirmed_count = 0; changed_unconfirmed_notice = $null; screen_scale = $null; screen_scale_effective = 1.0; scale_notice = $null; screen_order = $null; order_notice = $null; kakao_versions = @(); version_notice = $null }
        $id = $null
        $temp = Join-Path $paths.State ("read-$([Guid]::NewGuid().ToString('N')).jsonl")
        try {
            $id = Get-KakaoAdapterId $room
            $adapter = Get-KakaoAdapter $id
            if ($id -ceq 'export-file') {
                $record.target_verification = 'name_only'
                $record.reason = '파일의 방 이름만 확인합니다. 인원 수와 같은 이름의 다른 방은 구분할 수 없어 초안만 만듭니다.'
            }
            if (-not $adapter.CanRead -or ($id -cne 'export-file' -and -not $adapter.Measured)) {
                $record.status = 'unavailable'
                $record.reason = '읽기를 확인한 어댑터가 필요합니다.'
                [pscustomobject]$record
                continue
            }

            if ($id -ceq 'uia') {
                if ($null -eq $inbox) { $inbox = Read-KakaoUiaInbox $paths }
                $roomProgress = Receive-KakaoUiaRoom $paths $inbox $room $adapter
                $record.screen_scale = $roomProgress.screen_scale
                $record.screen_scale_effective = $roomProgress.screen_scale_effective
                $record.scale_notice = $roomProgress.scale_notice
                $record.changed_unconfirmed_count = [int](Get-KakaoField $roomProgress.state 'changed_unconfirmed_count' 0)
                if ($record.changed_unconfirmed_count -gt 0) { $record.changed_unconfirmed_notice = '앞서 읽은 글이 바뀐 것 같습니다 — 카톡에서 확인해 주세요' }
                $record.status = $roomProgress.status
                $record.reason = $roomProgress.reason
                $record.gap = $roomProgress.gap
                $record.kakao_versions = $roomProgress.kakao_versions
                $record.version_notice = $roomProgress.version_notice
                $record.members_verified = $roomProgress.members_verified
                $record.screen_order = $roomProgress.screen_order
                if ($roomProgress.members_verified) { $record.target_verification = 'name_and_members' }
                if ($record.gap -or -not $record.members_verified) { $null = $blockedUia.Add($room.name) }
                if ($null -ne $roomProgress.state) {
                    $collected = @($roomProgress.state.pending | ForEach-Object { ConvertTo-KakaoMessage $_ $room.name $id })
                    foreach ($msg in $collected) {
                        if (-not $hashes.Contains($msg.message_hash) -and $batchHashes.Add($msg.message_hash)) {
                            $messages.Add($msg)
                            if ((Get-KakaoField $msg 'screen_kind') -cne 'deleted') { $record.new++ }
                        }
                    }
                    $consumedUia.Add($roomProgress.state)
                }
                $record.unreadable_count = @($messages | Where-Object { $_.message_type -ceq 'unreadable' -and [string]::Equals($_.room, $room.name, [StringComparison]::Ordinal) }).Count
                if ($record.unreadable_count -gt 0) {
                    $record.unreadable_notice = "읽지 못한 글 $($record.unreadable_count)건 — 카톡에서 직접 확인해 주세요"
                }
                $mine = @($messages | Where-Object { [string]::Equals($_.room, $room.name, [StringComparison]::Ordinal) })
                $record.deleted_count = @($mine | Where-Object { (Get-KakaoField $_ 'screen_kind') -ceq 'deleted' }).Count
                if ($record.deleted_count -gt 0) { $record.deleted_notice = "삭제된 글 $($record.deleted_count)건" }
                $record.edited_count = @($mine | Where-Object { (Get-KakaoField $_ 'edited' $false) -eq $true }).Count
                if ($record.screen_order -ceq 'tree' -or @($mine | Where-Object { (Get-KakaoField $_ 'order_unverified' $false) -eq $true }).Count -gt 0) {
                    $record.order_notice = '화면 위치를 확인하지 못한 읽기가 있습니다. 글 순서와 시각을 카톡에서 확인해 주세요. 이때 읽은 글은 초안까지만 만듭니다.'
                }
                [pscustomobject]$record
                continue
            }

            $start = @($starts | Where-Object { [string]::Equals($_.room, $room.name, [StringComparison]::Ordinal) })
            $sinceTime = $floor
            if ($start.Count -eq 1 -and -not $PSBoundParameters.ContainsKey('Since')) {
                $sinceTime = ConvertTo-KakaoTime $start[0].since
            }
            $argsForRead = @{ Room = $room.name; Since = $sinceTime; Out = $temp }
            $inputFile = Get-KakaoInput $paths $room $id
            if ($null -ne $inputFile) { $argsForRead.InputPath = $inputFile }
            $null = & (Join-Path $adapter.Dir 'read.ps1') @argsForRead
            if (-not [IO.File]::Exists($temp)) { throw '어댑터가 글 목록 파일을 만들지 않았습니다.' }
            $roomHashes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
            $occurrences = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([StringComparer]::Ordinal)
            $newRows = foreach ($row in (Read-KakaoJsonLines $temp)) {
                $utc = (ConvertTo-KakaoTime $row.time).UtcDateTime.ToString('o', $script:KakaoCulture)
                $kind = Get-KakaoField $row 'message_type' 'user'
                $base = Get-KakaoHash $row.room $row.sender $utc ($row.text.Replace("`r`n", "`n").Replace("`r", "`n")) '' $kind
                if (-not $occurrences.ContainsKey($base)) { $occurrences[$base] = 0 }
                $occurrences[$base]++
                $row | Add-Member -NotePropertyName occurrence -NotePropertyValue $occurrences[$base] -Force
                $msg = ConvertTo-KakaoMessage $row $room.name $id
                if ((ConvertTo-KakaoTime $msg.time) -ge $sinceTime -and -not $hashes.Contains($msg.message_hash) -and
                    $roomHashes.Add($msg.message_hash) -and $batchHashes.Add($msg.message_hash)) {
                    $msg
                }
            }
            if ($null -ne $newRows) {
                foreach ($msg in $newRows) { $messages.Add($msg) }
                $record.new = @($newRows).Count
            }
            if ($start.Count -eq 0) {
                $starts += [pscustomobject]@{ room = $room.name; since = $sinceTime.ToString('o', $script:KakaoCulture) }
            }
        } catch {
            if ($id -ceq 'uia') { $null = $blockedUia.Add($room.name) }
            $record.status = 'read_error'
            $record.reason = $_.Exception.Message
        } finally {
            [IO.File]::Delete($temp)
        }
        [pscustomobject]$record
    }

    $batchId = [Guid]::NewGuid().ToString('N')
    if ($null -ne $inbox) { Save-KakaoUiaInbox $paths $inbox }
    $batch = [ordered]@{
        batch_id = $batchId; day = $day; messages = $messages.ToArray()
        room_starts = $starts; uia_blocked_rooms = @($blockedUia)
    }
    Write-KakaoAtomic $pendingPath (ConvertTo-Json -InputObject $batch -Depth 5 -Compress)
    $newPath = Save-IntakeBatch $paths ([pscustomobject]$batch) $hashes $seenPath
    $receipt = [ordered]@{
        batch_id = $batchId; day = $day; created_at = [DateTimeOffset]::UtcNow.ToString('o', $script:KakaoCulture)
        new_hashes = @($messages | Where-Object {
                $_.message_type -cne 'unreadable' -and -not (Test-KakaoDraftOnly $_) -and
                ($_.adapter -cne 'uia' -or -not $blockedUia.Contains($_.room))
            } | ForEach-Object { $_.message_hash })
    }
    Write-KakaoAtomic (Join-Path $paths.State 'current-intake.json') (ConvertTo-Json -InputObject $receipt -Depth 5 -Compress)
    if ($consumedUia.Count -gt 0) {
        foreach ($state in $consumedUia) {
            $state.pending = @()
            $state | Add-Member -NotePropertyName changed_unconfirmed_count -NotePropertyValue 0 -Force
            $state | Add-Member -NotePropertyName unreadable_repeat_possible -NotePropertyValue $false -Force
            # 누락 차단은 경고 전달만으로 풀지 않는다. 사람이 확인한 뒤 별도 점검 기록을 남긴다.
        }
        Save-KakaoUiaInbox $paths $inbox
    }
    [IO.File]::Delete($pendingPath)

    $notice = $null
    if (-not [IO.File]::Exists($paths.Settings)) {
        $notice = '기관 설정 없음. 등록할 방을 정해 주세요.'
    } elseif ($intakeRooms.Count -eq 0) {
        $notice = '등록된 방 없음. 관리자에게 정리할 방을 등록해 달라고 알려 주세요.'
    } elseif (-not [IO.File]::Exists($paths.Rules)) {
        $notice = '기관 설정 없음. 자동 답장 기준이 없어 답장 초안을 만듭니다.'
    }

    [ordered]@{
        day = $day
        batch_id = $batchId
        recovered_count = $recovered
        unreadable_count = @($messages | Where-Object { $_.message_type -ceq 'unreadable' }).Count
        deleted_count = @($messages | Where-Object { (Get-KakaoField $_ 'screen_kind') -ceq 'deleted' }).Count
        new_count = @($messages | Where-Object { (Get-KakaoField $_ 'screen_kind') -cne 'deleted' }).Count
        new_hashes = @($messages | ForEach-Object { $_.message_hash })
        messages_path = $newPath
        rooms = @($progress | Where-Object { $null -ne $_ })
        notice = $notice
    } | ConvertTo-Json -Depth 6 -Compress
} finally {
    $lock.Dispose()
}
