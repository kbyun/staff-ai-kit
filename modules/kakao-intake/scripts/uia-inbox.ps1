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
    # 앞서 읽은 글이 고쳐지거나 지워진 방은 그 전 회차의 발신 후보를 먼저 무효로 한다.
    foreach ($room in $Inbox.rooms) {
        if ((Get-KakaoField $room 'changed' $false) -eq $true) {
            Invalidate-KakaoRoomCandidates $Paths $room.room
            $room.changed = $false
        }
    }
    Write-KakaoAtomic (Join-Path $Paths.State 'uia-inbox.json') (ConvertTo-Json -InputObject $Inbox -Depth 8 -Compress)
    foreach ($room in $Inbox.rooms) {
        if ($room.gap) { Invalidate-KakaoRoomCandidates $Paths $room.room }
    }
}

function Test-KakaoUiaStrongRow {
    param($Row, [object[]]$PreviousIds, [object[]]$Current)
    # 짧은 맞장구와 인사, 첨부 표시처럼 같은 모양이 흔한 글만으로는 자리를 확정하지 않는다.
    $body = [regex]::Replace($Row.text, '[\p{P}\p{S}\s]', '')
    $repeats = @($PreviousIds | Where-Object { [string]::Equals($_, $Row.raw_id, [StringComparison]::Ordinal) }).Count -gt 1 -or
        @($Current | Where-Object { [string]::Equals($_.raw_id, $Row.raw_id, [StringComparison]::Ordinal) }).Count -gt 1
    return ($Row.screen_kind -ceq 'message' -and $Row.message_type -cne 'attachment' -and $body.Length -gt 2 -and
        $body -cnotmatch '^(?i:감사합니다|고맙습니다|감사해요|고마워요|알겠습니다|확인했습니다|확인했어요|좋아요|네+|예+|넵+|넹+|응+|ㅇ+|ㅎ+|ㅋ+)$' -and
        -not ($repeats -and ($body.Length -le 12 -or (Get-KakaoField $Row 'truncated' $false) -eq $true)))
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
            $context = @($Current[($end - $length + 1)..$end] | Where-Object { Test-KakaoUiaStrongRow $_ $Previous $Current })
            if ($context.Count -eq 0) { return -1 }
            return $end
        }
        if ($ends.Count -gt 1) { return -1 }
    }
    return -1
}

# 다음 읽기에서 수정과 삭제를 확인할 수 있도록 글의 자리를 기억한다. 본문과 이름은 해시로만 둔다.
function ConvertTo-KakaoUiaPlace {
    param($Row)
    [pscustomobject]@{
        id = $Row.raw_id; kind = $Row.screen_kind; type = $Row.message_type; time = $Row.time
        edited = (Get-KakaoField $Row 'edited' $false) -eq $true
        reply = (Get-KakaoField $Row 'reply' $false) -eq $true
        truncated = (Get-KakaoField $Row 'truncated' $false) -eq $true
        link_card = (Get-KakaoField $Row 'link_card' $false) -eq $true
        slot = Get-KakaoHash $Row.room $Row.sender '' '' 'uia-place' $Row.message_type
    }
}

# 앞서 본 자리의 글과 지금 글의 관계. 실측한 수정·삭제 표시로 설명되지 않으면 아무것도 돌려주지 않는다.
function Get-KakaoUiaPair {
    param($Before, $Row)
    if ($Row.screen_kind -ceq 'deleted') {
        if ($Before.kind -ceq 'deleted') { return 'same' }
        if ($Before.kind -ceq 'message') { return 'deleted' }
        return
    }
    $sameTime = (ConvertTo-KakaoTime $Before.time) -eq (ConvertTo-KakaoTime $Row.time)
    if ([string]::Equals($Before.id, $Row.raw_id, [StringComparison]::Ordinal)) {
        if ($Row.time_source -cin @('observed', 'uia_inferred_date') -and -not $sameTime) { return }
        return 'same'
    }
    if ($sameTime -and $Before.kind -ceq 'message' -and $Row.screen_kind -ceq 'message' -and
        $Before.type -cin @('user', 'self') -and $Row.message_type -ceq $Before.type -and
        (Get-KakaoField $Row 'edit_confirmed' $false) -eq $true -and
        [string]::Equals($Before.slot, (ConvertTo-KakaoUiaPlace $Row).slot, [StringComparison]::Ordinal)) { return 'edited' }
}

# 100% 배율과 기본 글자 크기의 실측 근거(다른 사람 글 조각은 미실측).
# 묶음 높이는 39, 45, 40이다. 묶음 앞 정상 간격은 0, 5이며 조각 다음 묶음은 7, 32다.
# 조각 사이 최대 간격은 38이다. 다른 배율과 UIA 좌표 단위는 확인하지 않았다.
# 배율로 상한을 늘리면 빠진 글을 가릴 수 있으므로 묶음끼리 9, 조각 포함 40으로 고정한다.
# 반올림 여유는 하한 -2, 상한 +2다.
# 좌표와 시각 연결만 검사하며 본문은 추측하지 않는다.
function Test-KakaoUiaCoordinate {
    param($Value)
    if ($Value -isnot [double] -and $Value -isnot [int] -and $Value -isnot [long] -and $Value -isnot [decimal]) { return $false }
    return -not ([double]::IsNaN([double]$Value) -or [double]::IsInfinity([double]$Value))
}

function Get-KakaoUiaGapLimit {
    param($Before, $Row)
    $maximum = 7.0
    if ((Get-KakaoField $Before 'fragment' $false) -eq $true -or (Get-KakaoField $Row 'fragment' $false) -eq $true) { $maximum = 38.0 }
    return ($maximum + 2.0)
}

function Test-KakaoUiaContinuousRows {
    param([object[]]$Rows, [int]$Start, [int]$End)
    if ($Start -lt 0 -or $End -lt $Start -or $End -ge $Rows.Count) { return $false }
    for ($i = $Start; $i -le $End; $i++) {
        $row = $Rows[$i]
        $top = Get-KakaoField $row 'screen_top'
        $height = Get-KakaoField $row 'screen_height'
        # 맨 아래 본문 없는 끝 조각은 아래 이웃이 없다. 높이 0도 읽지 못한 글로만 알린다.
        $openTail = $i -eq $Rows.Count - 1 -and $row.screen_kind -ceq 'unreadable' -and
            (Get-KakaoField $row 'fragment' $false) -eq $true -and (Get-KakaoField $row 'unreadable_reason') -ceq 'fragment_without_body'
        if (-not (Test-KakaoUiaCoordinate $top) -or -not (Test-KakaoUiaCoordinate $height) -or
            $height -lt 0 -or ($height -eq 0 -and -not $openTail)) { return $false }
        if ($i -eq $Start) { continue }
        $before = $Rows[$i - 1]
        $distance = [double]$top - ([double]$before.screen_top + [double]$before.screen_height)
        if ($distance -lt -2 -or $distance -gt (Get-KakaoUiaGapLimit $before $row) -or (Get-KakaoField $row 'continuity_break_before' $false) -eq $true) { return $false }
        if ((ConvertTo-KakaoTime $before.time) -gt (ConvertTo-KakaoTime $row.time)) { return $false }
        # 날짜 추정이 위아래 시각 모순을 전날로 숨기는 경우도 설명 근거로 쓰지 않는다.
        $a = Get-KakaoField $before 'screen_minute'; $b = Get-KakaoField $row 'screen_minute'
        if ($null -ne $a -and $null -ne $b -and $a -gt $b -and $row.screen_kind -cne 'date') { return $false }
    }
    return $true
}

# 기준 행의 모양과 상관없이 화면 끝까지 모든 이웃의 좌표를 확인한다.
# 마지막 행에는 다음 이웃이 없으므로 연결할 구간도 없다.
function Test-KakaoUiaBridge {
    param([object[]]$Rows, [int]$Start)
    if ($Start -lt 0 -or $Start -ge $Rows.Count) { return $false }
    if ($Start -eq $Rows.Count - 1) { return $true }
    return Test-KakaoUiaContinuousRows $Rows $Start ($Rows.Count - 1)
}

# 두 자리에서 위로 한 글씩 맞춰 간다. 읽지 못한 행을 빼지 않고 경계로 보존한다.
function Get-KakaoUiaAlignment {
    param([object[]]$Places, [int]$PlaceEnd, [object[]]$Rows, [int]$RowEnd)
    $lastMinute = $null
    for ($i = 0; $i -le $RowEnd; $i++) {
        if ($Rows[$i].screen_kind -ceq 'date') { $lastMinute = $null; continue }
        if ($i -gt 0 -and -not (Test-KakaoUiaContinuousRows $Rows ($i - 1) $i)) {
            # 떨어진 옛 조각의 시각을 가져오지 않는다. 읽지 못한 행의 시각 모순은 계속 확인한다.
            $left = $Rows[$i - 1]; $right = $Rows[$i]
            $top = Get-KakaoField $right 'screen_top'; $oldTop = Get-KakaoField $left 'screen_top'; $height = Get-KakaoField $left 'screen_height'
            if (-not (Test-KakaoUiaCoordinate $top) -or -not (Test-KakaoUiaCoordinate $oldTop) -or
                -not (Test-KakaoUiaCoordinate $height) -or [double]$top - [double]$oldTop - [double]$height -gt (Get-KakaoUiaGapLimit $left $right) -or [double]$top - [double]$oldTop - [double]$height -lt -2) { $lastMinute = $null }
        }
        $minute = Get-KakaoField $Rows[$i] 'screen_minute'
        if ($null -eq $minute) { continue }
        if ($null -ne $lastMinute -and $minute -lt $lastMinute) {
            return [pscustomobject]@{ changes = @(); anchored = $false; unexplained = $true; gap_required = $true }
        }
        $lastMinute = $minute
    }
    $ids = @($Places | ForEach-Object { $_.id })
    $changes = @()
    $anchored = $false
    $unexplained = $false
    $gapRequired = $false
    for ($step = 0; $step -le $PlaceEnd -and $step -le $RowEnd; $step++) {
        $before = $Places[$PlaceEnd - $step]
        $at = $RowEnd - $step
        $row = $Rows[$at]
        $pair = Get-KakaoUiaPair $before $row
        if ($row.screen_kind -cin @('unreadable', 'unread')) {
            if ($anchored) { break }
            # 이전에도 본 읽기 불가 행은 자리만 유지한다. 수정 본문을 확정하는 근거로 쓰지 않는다.
            if ($pair -cne 'same') {
                if ($changes.Count -gt 0) { $unexplained = $true; $gapRequired = $true }
                break
            }
            if ($changes.Count -gt 0) { $unexplained = $true }
            continue
        }
        if ($null -eq $pair) { break }
        if ($pair -cne 'same') {
            # 수정과 삭제 모두 바로 위의 같은 자리를 확인한다. 행의 종류로 기준을 제한하지 않는다.
            if ($at -lt 1 -or $PlaceEnd - $step -lt 1) { $unexplained = $true; break }
            $preceding = $Rows[$at - 1]
            $precedingPair = Get-KakaoUiaPair $Places[$PlaceEnd - $step - 1] $preceding
            if ($precedingPair -cne 'same') {
                $unexplained = $true
                # 새 날짜 줄만으로 옛 수정 자리는 확정하지 않는다. 새 읽기 불가 행은 놓침이다.
                if ($preceding.screen_kind -cne 'date') { $gapRequired = $true }
                break
            }
            if (-not (Test-KakaoUiaContinuousRows $Rows ($at - 1) $at)) { $unexplained = $true; $gapRequired = $true; break }
            if ($preceding.screen_kind -cin @('unreadable', 'unread')) { $unexplained = $true }
            $changes = @([pscustomobject]@{ before = $before; row = $row; action = $pair; recent = (-not $anchored) }) + $changes
        } elseif ($changes.Count -gt 0 -and (Test-KakaoUiaStrongRow $row $ids $Rows)) {
            if (Test-KakaoUiaContinuousRows $Rows $at $RowEnd) { $anchored = $true } elseif (-not $anchored) { $gapRequired = $true }
        }
    }
    if (-not $anchored -and $changes.Count -gt 0) { $unexplained = $true }
    if ($unexplained) { $changes = @() }
    [pscustomobject]@{ changes = $changes; anchored = $anchored; unexplained = $unexplained; gap_required = $gapRequired }
}

function Find-KakaoUiaChange {
    param([object[]]$Places, [object[]]$Rows)
    # 앞선 마지막 자리까지가 수정·삭제만으로 설명되고, 바뀐 글 위에 그대로인 기준 글이 있어야 한다.
    # 설명할 수 있는 자리가 둘 이상이면 확정하지 않는다.
    if ($Places.Count -eq 0) { return }
    $placeEnd = $Places.Count - 1
    while ($placeEnd -ge 0 -and $Places[$placeEnd].kind -cin @('unread', 'unreadable')) { $placeEnd-- }
    $found = @(for ($end = 0; $end -lt $Rows.Count; $end++) {
        $alignment = Get-KakaoUiaAlignment $Places $placeEnd $Rows $end
        if ($alignment.anchored -and -not $alignment.gap_required -and (Test-KakaoUiaBridge $Rows $end)) { [pscustomobject]@{ end = $end; changes = $alignment.changes; unexplained = $alignment.unexplained } }
    })
    if ($found.Count -eq 1) { return $found[0] }
}

function New-KakaoUiaPending {
    param($Row, [string]$Collected, [bool]$OrderUnverified)
    # 같은 분의 동일 문구도 보관한다. 반복 수집 시에는 화면 위치를 먼저 맞춘다.
    $copy = $Row.PSObject.Copy()
    $copy | Add-Member -NotePropertyName screen_id -NotePropertyValue $Row.raw_id -Force
    $copy.raw_id = [Guid]::NewGuid().ToString('N')
    $copy | Add-Member -NotePropertyName collected_at -NotePropertyValue $Collected -Force
    if ($OrderUnverified) { $copy | Add-Member -NotePropertyName order_unverified -NotePropertyValue $true -Force }
    return $copy
}

# anchor_time은 마지막 기준 글의 시각으로 연결 확인에 쓴다. latest는 지금까지 본 가장 늦은 시각이며 줄지 않는다.
# 마지막 글이 지워져 앞 글이 기준이 되어도 latest를 되돌리지 않는다.
function Set-KakaoUiaLatest {
    param($State, [DateTimeOffset]$AnchorTime)
    $State | Add-Member -NotePropertyName anchor_time -NotePropertyValue $AnchorTime.ToString('o') -Force
    $reported = ConvertTo-KakaoTime $State.latest
    if ($AnchorTime -gt $reported) { $State.latest = $AnchorTime.ToString('o') }
}

# 중복 안내용 관찰 기록이다. 연결 확인과 발신 허용의 근거로는 쓰지 않는다.
function Get-KakaoUiaObservationFamily {
    param($Row)
    if ($Row.message_type -ceq 'attachment') {
        if ($Row.text -cmatch '^사진(?: [0-9]+장)?$') { return 'images' }
        return ('attachment:' + $Row.text)
    }
    if ((Get-KakaoField $Row 'unreadable_family') -ceq 'folded') { return 'folded' }
    $reason = [string](Get-KakaoField $Row 'unreadable_reason')
    if ($reason -cin @('folded_other_message', 'folded_fragment')) { return 'folded' }
    if ($reason -ceq 'fragment_images_count_unknown') { return 'images' }
    if ($reason -cin @('unrecognized_body_or_sender', 'unrecognized_label', 'unrecognized_time', 'unknown_empty_body',
        'unknown_universal', 'multiple_body_edits', 'ungrouped_message', 'fragment_without_body',
        'fragment_sender_unknown', 'fragment_time_unknown', 'fragment_conflict')) { return 'unknown' }
    return $reason
}

# AlignRow가 0 이상이면 그 행이 직전 마지막 기준 글이 놓인 행이다(정상 이어 읽기는 이어진 기준 글, 바뀐 자리 맞추기는 맞춘 행).
# 그 행 바로 뒤부터 다음 읽을 수 있는 글까지의 행은 AlignAnchor(직전 마지막 기준 글) 뒤의 자리로 기록하고 자리를 확정한 것으로 본다.
# 기준 글이 수정으로 바뀌었거나 삭제 표시로 바뀌어도 같은 물리적 자리이기 때문이다. 저장하는 기록에는 쓰지 않고 맞추는 데만 쓴다.
# 자리(seat)는 기준 글 뒤의 순서다. 생겼다 사라지는 「읽지 않음」 표시 행은 세지 않는다. 삭제 표시는 지워진 글의 자리라서 센다.
# ordinal은 「읽지 않음」 행까지 센 옛 순서이며, seat가 없는 옛 기록과 맞출 때만 쓴다.
function Get-KakaoUiaObservations {
    param([object[]]$Rows, [string]$BaseAnchor = '', [int]$AlignRow = -1, [string]$AlignAnchor = '')
    $lastAnchor = -1
    for ($i = 0; $i -lt $Rows.Count; $i++) { if ($Rows[$i].screen_kind -cnotin @('unread', 'unreadable', 'deleted')) { $lastAnchor = $i } }
    $anchor = ''; $ordinal = 0; $seat = 0; $unique = $true; $aligned = $false
    # 읽을 수 있는 글이 화면에 하나도 없으면 행은 상태에 남은 마지막 기준 글 뒤에 있는 것으로 기록한다. 유일한 기준인지는 모른다.
    if ($lastAnchor -lt 0 -and $BaseAnchor) { $anchor = $BaseAnchor; $unique = $false }
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        $ordinal++
        if ($row.screen_kind -cne 'unread') { $seat++ }
        if ($row.screen_kind -ceq 'unreadable' -or $row.screen_kind -ceq 'deleted' -or $row.message_type -ceq 'attachment') {
            $minute = $null
            if ($row.time_source -cin @('observed', 'uia_inferred_date')) { $minute = (ConvertTo-KakaoTime $row.time).ToString('yyyy-MM-ddTHH:mm') }
            $sender = Get-KakaoField $row 'unreadable_sender'
            if ($row.screen_kind -cne 'unreadable') { $sender = Get-KakaoHash $row.sender }
            [pscustomobject]@{
                index = $i; id = $row.raw_id; anchor = $anchor; ordinal = $ordinal; seat = $seat; unique = $unique; aligned = $aligned
                minute = $minute; sender = $sender; family = Get-KakaoUiaObservationFamily $row
                unreadable = $row.screen_kind -ceq 'unreadable'; deleted = $row.screen_kind -ceq 'deleted'
                tail = $i -gt $lastAnchor; last_attachment = $i -eq $lastAnchor -and $row.message_type -ceq 'attachment'
                headless = $lastAnchor -lt 0
            }
        }
        if ($row.screen_kind -cnotin @('unread', 'unreadable', 'deleted')) {
            $anchor = $row.raw_id; $ordinal = 0; $seat = 0; $aligned = $false
            $unique = @($Rows | Where-Object { [string]::Equals($_.raw_id, $anchor, [StringComparison]::Ordinal) }).Count -eq 1
        }
        if ($i -eq $AlignRow -and $AlignAnchor) { $anchor = $AlignAnchor; $ordinal = 0; $seat = 0; $unique = $true; $aligned = $true }
    }
}

# 바뀐 자리 맞추기(Find-KakaoUiaChange)가 직전 마지막 자리까지를 현재 행에 맞췄을 때,
# 직전 마지막 기준 글이 놓였던 행과 그 기준 글을 돌려준다. 맞춘 자리는 행마다 하나씩 일대일이다.
function Get-KakaoUiaAlignedAnchor {
    param([object[]]$Places, $Change)
    $placeEnd = $Places.Count - 1
    while ($placeEnd -ge 0 -and $Places[$placeEnd].kind -cin @('unread', 'unreadable')) { $placeEnd-- }
    $last = $placeEnd
    while ($last -ge 0 -and $Places[$last].kind -cin @('unread', 'unreadable', 'deleted')) { $last-- }
    if ($last -lt 0) { return }
    $row = $Change.end - ($placeEnd - $last)
    if ($row -lt 0) { return }
    [pscustomobject]@{ row = $row; anchor = [string]$Places[$last].id }
}

# 앞 기록과 지금 행을 「자리」(같은 기준 글 뒤의 같은 순서)로 먼저 맞춘다. 식별값·분·보낸 쪽·종류는 그 자리의 행이 같은 글인지 확인하는 데만 쓴다.
# 지금 행의 자리를 아는 경우는 직전 마지막 기준 글의 행을 확인한 구간(AlignRow)이거나 기준 글이 화면에 하나뿐일 때다.
# 앞 기록은 Scope 'tail'(연결이 확인된 읽기와 기준을 기다리는 읽기)에서 직전 마지막 기준 글 뒤의 꼬리 기록만 자리로 쓴다.
# Scope 'place'(연결을 확인하지 못한 놓침 읽기)는 유일한 기준 글 뒤의 꼬리 아닌 기록도 자리로 쓰고, 기준 글이 화면 위로 사라져
# 지금은 맨 위(읽을 수 있는 글보다 위)에 남은 행을 같은 식별값의 앞 행으로 본다.
#  1) 자리에 지금 삭제 표시가 있으면 그 자리의 앞 기록은 그 삭제로 소비된다. 새 글은 맨 아래에만 붙으므로 다른 행과 맞추지 않는다.
#  2) 자리에 읽지 못한 행이 있으면 같은 식별값(분·보낸 쪽 모순 없음)은 같은 행, 모양만 같으면 건수 대신 안내한다. 그 밖이면 새 행이다.
#  3) 자리를 모르는 지금 행(읽을 글이 하나도 없는 읽기, 맨 위 빈 기준 행끼리, 맞추지 않은 겹친 기준 글 뒤)은 꼬리 기록과 같은 식별값이면
#     건수를 늘리지 않되 같은 글일 수 있다고 안내한다. 기준 글을 기록하지 않은 옛 상태(legacy)는 식별값으로만 맞춘다.
function Test-KakaoUiaSameSeat {
    param($Old, $Now)
    $oldAnchor = [string](Get-KakaoField $Old 'anchor')
    if (-not $oldAnchor -or $oldAnchor -cne [string]$Now.anchor) { return $false }
    $oldSeat = Get-KakaoField $Old 'seat'
    if ($null -ne $oldSeat -and $null -ne (Get-KakaoField $Now 'seat')) { return [int]$oldSeat -eq [int]$Now.seat }
    return [int](Get-KakaoField $Old 'ordinal' -1) -eq [int](Get-KakaoField $Now 'ordinal' -2)
}

function Test-KakaoUiaCompatible {
    param($Old, $Now)
    $oldMinute = Get-KakaoField $Old 'minute'; $oldSender = Get-KakaoField $Old 'sender'
    if ($oldMinute -and $Now.minute -and $oldMinute -cne $Now.minute) { return $false }
    if ($oldSender -and $Now.sender -and $oldSender -cne $Now.sender) { return $false }
    return $true
}

function Find-KakaoUiaRepeatedUnreadable {
    param([object[]]$Before, [object[]]$Current, [string]$Scope = 'tail')
    $used = @{}; $matched = @{}
    $placed = @{}
    foreach ($now in $Current) {
        $placed[$now.index] = [string]$now.anchor -and (Get-KakaoField $now 'headless' $false) -ne $true -and
            ((Get-KakaoField $now 'aligned' $false) -eq $true -or $now.unique -eq $true)
    }
    $seated = @(for ($j = 0; $j -lt $Before.Count; $j++) {
        $old = $Before[$j]
        if ((Get-KakaoField $old 'legacy' $false) -eq $true -or -not [string](Get-KakaoField $old 'anchor')) { continue }
        if ((Get-KakaoField $old 'tail' $false) -eq $true -or (Get-KakaoField $old 'last_attachment' $false) -eq $true -or
            ($Scope -ceq 'place' -and (Get-KakaoField $old 'unique' $false) -eq $true)) { $j }
    })
    # 1) 삭제 표시가 앞 기록의 자리에 있으면 그 기록은 소비된다.
    foreach ($now in @($Current | Where-Object { (Get-KakaoField $_ 'deleted' $false) -eq $true -and $placed[$_.index] })) {
        foreach ($j in $seated) {
            if (-not $used.ContainsKey($j) -and (Test-KakaoUiaSameSeat $Before[$j] $now)) { $used[$j] = $true }
        }
    }
    # 2) 자리를 아는 읽지 못한 행은 그 자리의 앞 기록과만 맞춘다. 같은 식별값을 먼저, 그다음 같은 종류를 본다.
    foreach ($now in @($Current | Where-Object { $_.unreadable -and $placed[$_.index] })) {
        $here = @($seated | Where-Object { -not $used.ContainsKey($_) -and (Test-KakaoUiaSameSeat $Before[$_] $now) })
        $same = @($here | Where-Object { $Before[$_].unreadable -and [string]::Equals($Before[$_].id, $now.id, [StringComparison]::Ordinal) -and
            (Test-KakaoUiaCompatible $Before[$_] $now) })
        if ($same.Count -gt 0) { $used[$same[0]] = $true; $matched[$now.index] = $false; continue }
        # 같은 자리다. 모양이 바뀌었거나 시각·보낸 쪽을 모르면 건수 대신 안내한다.
        $alike = @($here | Where-Object { ((Get-KakaoField $Before[$_] 'tail' $false) -eq $true -or (Get-KakaoField $Before[$_] 'last_attachment' $false) -eq $true) -and
            [string](Get-KakaoField $Before[$_] 'family') -ceq [string]$now.family -and (Test-KakaoUiaCompatible $Before[$_] $now) })
        if ($alike.Count -gt 0) { $used[$alike[0]] = $true; $matched[$now.index] = $true; continue }
        # 그 자리에 다른 글이 보이면 앞 기록은 더 쓰지 않는다. 지금 행은 새 행이다.
        foreach ($j in $here) { $used[$j] = $true }
    }
    # 3) 자리를 모르는 행과 옛 상태 기록.
    foreach ($now in @($Current | Where-Object { $_.unreadable -and -not $matched.ContainsKey($_.index) })) {
        $nowAnchor = [string]$now.anchor
        $headless = (Get-KakaoField $now 'headless' $false) -eq $true
        for ($j = 0; $j -lt $Before.Count; $j++) {
            $old = $Before[$j]
            if ($used.ContainsKey($j) -or -not $old.unreadable -or -not [string]::Equals($old.id, $now.id, [StringComparison]::Ordinal)) { continue }
            if (-not (Test-KakaoUiaCompatible $old $now)) { continue }
            if ((Get-KakaoField $old 'legacy' $false) -eq $true) { $used[$j] = $true; $matched[$now.index] = $false; break }
            if ($placed[$now.index]) { continue }
            $oldAnchor = [string](Get-KakaoField $old 'anchor')
            $oldTail = (Get-KakaoField $old 'tail' $false) -eq $true
            # 맨 위 빈 기준 행으로 꼬리 밖이나 다른 기준 글 뒤의 옛 기록을 맞추지 않는다(R6 C1).
            $guess = $oldTail -and ($headless -or $oldAnchor -ceq $nowAnchor)
            if ($guess) { $used[$j] = $true; $matched[$now.index] = $true; break }
            # 놓침 읽기에서 앞 기준 글이 화면 위로 사라져 맨 위에 남은 행은 이미 지나간 자리다.
            if ($Scope -ceq 'place' -and $oldAnchor -and -not $nowAnchor -and -not $headless) { $used[$j] = $true; $matched[$now.index] = $false; break }
        }
    }
    return $matched
}

# 모양이 바뀌어 같은 글인지 불확실한 행이 있으면 건수를 늘리지 않고 안내만 남긴다.
function Set-KakaoUiaRepeatPossible {
    param($State, $Repeated)
    if (@($Repeated.Values | Where-Object { $_ -eq $true }).Count -gt 0) {
        $State | Add-Member -NotePropertyName unreadable_repeat_possible -NotePropertyValue $true -Force
    }
}

function Update-KakaoUiaRoom {
    param($State, [object[]]$Rows, $ScreenScale = $null)
    if ($PSBoundParameters.ContainsKey('ScreenScale')) {
        foreach ($row in $Rows) { $row | Add-Member -NotePropertyName screen_scale -NotePropertyValue $ScreenScale -Force }
    }
    # 이전 결과를 읽는 도구와 호환되도록 필드는 남기되 계산에는 쓰지 않는다.
    $State | Add-Member -NotePropertyName screen_scale_effective -NotePropertyValue 1.0 -Force
    # 읽지 못한 글과 읽지 않음 표시는 앞뒤를 연결하는 증거로 쓰지 않는다.
    $readable = @($Rows | Where-Object { $_.screen_kind -cnotin @('unread', 'unreadable') })
    # 삭제 표시는 시각과 보낸 사람이 없어 기준 글로 쓰지 않고 자리만 기억한다.
    $anchors = @($readable | Where-Object { $_.screen_kind -cne 'deleted' })
    $lastAnchor = -1
    if ($anchors.Count -gt 0) { $lastAnchor = [Array]::IndexOf($Rows, $anchors[-1]) }
    $tail = @(for ($i = $lastAnchor + 1; $i -lt $Rows.Count; $i++) {
        if ($Rows[$i].screen_kind -ceq 'unreadable') { $Rows[$i].raw_id }
    })
    # 마지막 정상 글 뒤의 읽지 못한 행은 재수집 때 세지 않기 위한 관찰 기록이다.
    # 이 기록의 일치 여부로 화면 연속성이나 누락 여부를 판정하지 않는다.
    $previousTail = Get-KakaoField $State 'unreadable_tail' @()
    $observed = @($Rows | Where-Object { $_.screen_kind -ceq 'unreadable' } | ForEach-Object { $_.raw_id })
    $State | Add-Member -NotePropertyName unreadable_observed -NotePropertyValue $observed -Force
    $fingerprints = @($anchors | ForEach-Object { $_.raw_id })
    $places = @($Rows | ForEach-Object { ConvertTo-KakaoUiaPlace $_ })
    $savedPlaces = Get-KakaoField $State 'places'
    $previousPlaces = @()
    if ($null -ne $savedPlaces) { $previousPlaces = @($savedPlaces) }
    $previousObservations = Get-KakaoField $State 'unreadable_places' @()
    # 관찰 기록 필드가 없는 옛 상태는 자리 기록(places)에서 마지막 기준 글 뒤의 꼬리 자리를 만들어 같은 규칙으로 맞춘다.
    # 자리 기록도 없거나 기준 글이 없으면 8차처럼 꼬리 기록의 식별값별 개수로만 맞춘다. 모르는 자리는 맞추지 않는다.
    if ($previousObservations.Count -eq 0) {
        $lastPlace = -1
        for ($i = 0; $i -lt $previousPlaces.Count; $i++) { if ($previousPlaces[$i].kind -cnotin @('unread', 'unreadable', 'deleted')) { $lastPlace = $i } }
        if ($lastPlace -ge 0) {
            $seat = 0
            $previousObservations = @(for ($i = $lastPlace + 1; $i -lt $previousPlaces.Count; $i++) {
                $place = $previousPlaces[$i]
                if ($place.kind -ceq 'unread') { continue }
                $seat++
                if ($place.kind -cnotin @('unreadable', 'deleted')) { continue }
                [pscustomobject]@{
                    index = $i; id = $place.id; anchor = [string]$previousPlaces[$lastPlace].id; seat = $seat; unique = $false; aligned = $false
                    minute = $null; sender = $null; family = $null; unreadable = $place.kind -ceq 'unreadable'; deleted = $place.kind -ceq 'deleted'
                    tail = $true; last_attachment = $false; headless = $false
                }
            })
        } else {
            $previousObservations = @(foreach ($id in $previousTail) {
                [pscustomobject]@{ id = $id; unreadable = $true; unique = $false; tail = $true; legacy = $true }
            })
        }
    }
    # 시작한 상태일 때만 상태에 남은 마지막 기준 글을 쓴다. 기준을 기다리는 상태나 재개 직후에는 빈 값이다.
    $baseAnchor = ''
    if ($State.started -and @($State.anchors).Count -gt 0) { $baseAnchor = [string]@($State.anchors)[-1] }
    $observations = @(Get-KakaoUiaObservations $Rows $baseAnchor)
    $repeatedUnreadable = Find-KakaoUiaRepeatedUnreadable $previousObservations $observations 'tail'
    $State | Add-Member -NotePropertyName unreadable_places -NotePropertyValue $observations -Force
    $latest = [DateTimeOffset]::MinValue
    if ($anchors.Count -gt 0) { $latest = ConvertTo-KakaoTime $anchors[-1].time }

    # 좌표를 확인하지 못한 읽기와 그 직후 좌표로 돌아온 읽기는 순서가 달라질 수 있어 새 글을 초안으로만 쓴다.
    $order = $null
    $sources = @($Rows | ForEach-Object { Get-KakaoField $_ 'order_source' })
    if ($sources -ccontains 'tree') { $order = 'tree' } elseif ($sources -ccontains 'screen') { $order = 'screen' }
    $unverified = $order -ceq 'tree' -or ($order -ceq 'screen' -and (Get-KakaoField $State 'screen_order') -ceq 'tree')
    if ($null -ne $order) { $State | Add-Member -NotePropertyName screen_order -NotePropertyValue $order -Force }

    # 옛 버전이 지문 없는 화면을 시작 상태로 저장했어도 새 기준이 생길 때까지 후보를 만들지 않는다.
    if (-not $State.started -or $State.anchors.Count -eq 0) {
        foreach ($pending in @($State.pending)) { $pending | Add-Member -NotePropertyName order_unverified -NotePropertyValue $true -Force }
        $State.started = $fingerprints.Count -gt 0
        # 첫 기준을 잡는 읽기는 새 글을 만들지 않으므로 놓침을 켜지 않는다.
        # 화면 맨 위에 멀리 떨어져 남는 낡은 묶음(실측)이 있어도 처음 등록이 거짓 경보가 되지 않게 한다.
        if (-not $State.started) {
            Set-KakaoUiaRepeatPossible $State $repeatedUnreadable
            $collected = [DateTimeOffset]::UtcNow.ToString('o')
            for ($i = 0; $i -lt $Rows.Count; $i++) {
                if ($Rows[$i].screen_kind -ceq 'unreadable' -and -not $repeatedUnreadable.ContainsKey($i)) {
                    $State.pending = @($State.pending) + @(New-KakaoUiaPending $Rows[$i] $collected $true)
                }
            }
        }
        $State.anchors = $fingerprints
        Set-KakaoUiaLatest $State $latest
        $State | Add-Member -NotePropertyName places -NotePropertyValue $places -Force
        $State | Add-Member -NotePropertyName unreadable_tail -NotePropertyValue $tail -Force
        return
    }

    # 본문 지문이 같아도 새 안전 표시를 관측하면 옛 발신 후보를 무효로 한다.
    # 예전 상태의 표시 누락은 「모름」이며, 새 true 표시는 무효 쪽으로 처리한다.
    foreach ($row in $readable) {
        $before = @($previousPlaces | Where-Object { [string]::Equals($_.id, $row.raw_id, [StringComparison]::Ordinal) })
        if ($before.Count -eq 0) {
            if (@($State.anchors | Where-Object { [string]::Equals($_, $row.raw_id, [StringComparison]::Ordinal) }).Count -eq 0) { continue }
            # 자리 기록도 없는 예전 상태에서 이미 읽은 지문만 남았으면 안전 표시는 모름이다.
            $before = @([pscustomobject]@{ id = $row.raw_id })
        }
        foreach ($mark in @('edited', 'reply', 'truncated', 'link_card')) {
            if ((Get-KakaoField $row $mark $false) -ne $true -or
                @($before | Where-Object { (Get-KakaoField $_ $mark) -ne $true }).Count -eq 0) { continue }
            $State | Add-Member -NotePropertyName changed -NotePropertyValue $true -Force
            foreach ($pending in @($State.pending)) {
                if ([string]::Equals([string](Get-KakaoField $pending 'screen_id'), $row.raw_id, [StringComparison]::Ordinal)) {
                    $pending | Add-Member -NotePropertyName $mark -NotePropertyValue $true -Force
                    $pending | Add-Member -NotePropertyName changed_later -NotePropertyValue $true -Force
                }
            }
        }
    }
    $index = Find-KakaoUiaAnchor $State.anchors $anchors
    $change = $null
    if ($State.anchors.Count -gt 0 -and $index -lt 0) { $change = Find-KakaoUiaChange $previousPlaces $Rows }
    # 0.4.3 이전 상태에는 anchor_time이 없다. 그때까지 latest가 마지막 기준 글의 시각이었다.
    $oldLatest = ConvertTo-KakaoTime (Get-KakaoField $State 'anchor_time' $State.latest)
    $missing = $State.anchors.Count -gt 0 -and $index -lt 0 -and $null -eq $change
    if ($index -ge 0 -and $anchors[$index].time_source -cin @('observed', 'uia_inferred_date') -and
        (ConvertTo-KakaoTime $anchors[$index].time) -ne $oldLatest) { $missing = $true }

    if ($State.anchors.Count -eq 0 -and $Rows.Count -gt 0 -and -not (Test-KakaoUiaBridge $Rows 0)) { $missing = $true }
    if ($index -ge 0 -and
        -not (Test-KakaoUiaBridge $Rows ([Array]::IndexOf($Rows, $anchors[$index])))) { $missing = $true }

    # 마지막 글이 그대로 남아 있어도 위쪽 수정·삭제를 경계 너머로 설명하면 안 된다.
    $overlapAlignment = $null
    if ($index -ge 0 -and $previousPlaces.Count -gt 0) {
        $overlapEnd = $previousPlaces.Count - 1
        while ($overlapEnd -ge 0 -and $previousPlaces[$overlapEnd].kind -cin @('deleted', 'unread', 'unreadable')) { $overlapEnd-- }
        if ($overlapEnd -ge 0) {
            $overlapAlignment = Get-KakaoUiaAlignment $previousPlaces $overlapEnd $Rows ([Array]::IndexOf($Rows, $anchors[$index]))
            if ($overlapAlignment.gap_required) { $missing = $true }
            if ($overlapAlignment.unexplained) {
                # 아래 기준으로 이어져도 위 수정의 자리를 확정할 수 없으면 옛 후보와 대기 글은 보수적으로 취소한다.
                # 날짜 줄만 앞에 있는 오래된 수정은 새 본문으로 맞추지 않고 변경 표시만 남긴다.
                $State | Add-Member -NotePropertyName changed -NotePropertyValue $true -Force
                foreach ($pending in @($State.pending)) { $pending | Add-Member -NotePropertyName changed_later -NotePropertyValue $true -Force }
            }
        }
    }

    if ($null -ne $change -and $change.unexplained) {
        $State | Add-Member -NotePropertyName changed -NotePropertyValue $true -Force
        foreach ($pending in @($State.pending)) { $pending | Add-Member -NotePropertyName changed_later -NotePropertyValue $true -Force }
    }

    if (($null -ne $overlapAlignment -and $overlapAlignment.unexplained) -or ($null -ne $change -and $change.unexplained)) {
        # 내용이나 변경 건수를 추측하지 않는다. 이번 화면에서 확정하지 못한 변경 구간 한 건이다.
        $count = [int](Get-KakaoField $State 'changed_unconfirmed_count' 0)
        $State | Add-Member -NotePropertyName changed_unconfirmed_count -NotePropertyValue ($count + 1) -Force
    }

    if ($missing) {
        # 연결을 확인할 수 없는 화면에서도 새로 보인 읽지 못한 행은 알린다.
        # 이 차이로 본문이나 화면 연결을 추측하지 않는다.
        # 앞서 본 글보다 위에 있거나 앞서 본 마지막 기준 글보다 이른 시각의 읽지 못한 글은 이미 지나간 자리다.
        # 화면 밖으로 밀린 옛 글이 조각이 되어도 새 「읽지 못한 글」로 다시 세지 않는다.
        # 이 경로만 꼬리 기록에 더해 실제 기준 글 뒤에서 이미 본 같은 자리(같은 기준 글, 같은 순서)의 행을 같은 행으로 본다.
        $repeatedUnreadable = Find-KakaoUiaRepeatedUnreadable $previousObservations $observations 'place'
        Set-KakaoUiaRepeatPossible $State $repeatedUnreadable
        $known = @{}
        foreach ($key in @($State.anchors) + @($previousPlaces | ForEach-Object { $_.id })) { if ($key) { $known[[string]$key] = $true } }
        $knownEnd = -1
        for ($i = 0; $i -lt $Rows.Count; $i++) {
            if ($Rows[$i].screen_kind -cnotin @('unread', 'unreadable') -and $known.ContainsKey([string]$Rows[$i].raw_id)) { $knownEnd = $i }
        }
        for ($i = 0; $i -lt $Rows.Count; $i++) {
            $row = $Rows[$i]
            if ($row.screen_kind -cne 'unreadable') { continue }
            $hasTime = $row.time_source -cin @('observed', 'uia_inferred_date')
            $minute = Get-KakaoField $row 'screen_minute'
            $lateConflict = $row.time_source -ceq 'uia_inferred_date' -and $null -ne $minute -and
                $minute -gt ($oldLatest.Hour * 60 + $oldLatest.Minute) -and $i -lt $knownEnd
            # 바뀐 자리의 바로 앞을 처음 본 읽기 불가 행이 막으면 옛 글이라고 추측해 버리지 않는다.
            $changeBoundary = $i + 1 -lt $Rows.Count -and ($Rows[$i + 1].screen_kind -ceq 'deleted' -or
                (Get-KakaoField $Rows[$i + 1] 'edit_confirmed' $false) -eq $true)
            if ($i -lt $knownEnd -and -not $changeBoundary -and -not $lateConflict -and (-not $hasTime -or (ConvertTo-KakaoTime $row.time) -le $oldLatest)) { continue }
            if ($hasTime -and -not $changeBoundary -and -not $lateConflict -and (ConvertTo-KakaoTime $row.time) -lt $oldLatest) { continue }
            if ($repeatedUnreadable.ContainsKey($i)) { continue }
            $copy = $row.PSObject.Copy()
            $copy.raw_id = [Guid]::NewGuid().ToString('N')
            $copy | Add-Member -NotePropertyName collected_at -NotePropertyValue ([DateTimeOffset]::UtcNow.ToString('o')) -Force
            $State.pending = @($State.pending) + @($copy)
        }
        $State.gap = $true
        $State.floor = $oldLatest.ToString('o')
        $State | Add-Member -NotePropertyName unreadable_tail -NotePropertyValue $tail -Force
        if ($latest -gt $oldLatest) {
            $State.anchors = $fingerprints
            Set-KakaoUiaLatest $State $latest
            $State | Add-Member -NotePropertyName places -NotePropertyValue $places -Force
        } else {
            # 기준 글과 자리 기록을 그대로 두는 놓침 읽기(창을 위로 올린 화면 등)는 관찰 기록도 앞 기록을 잃지 않는다.
            # 다음 읽기가 그 기준 글로 이어지면 앞 기록과 맞춘다. 이번 화면의 기록은 놓침 읽기 표시를 붙여 한 화면분만 더 둔다.
            $kept = @($previousObservations | Where-Object { (Get-KakaoField $_ 'gap_read' $false) -ne $true })
            $marked = @(foreach ($item in $observations) {
                $copy = $item.PSObject.Copy()
                $copy | Add-Member -NotePropertyName gap_read -NotePropertyValue $true -Force
                $copy
            })
            $State | Add-Member -NotePropertyName unreadable_places -NotePropertyValue (@($kept) + @($marked)) -Force
        }
        return
    }

    # 직전 마지막 기준 글이 놓인 행을 아는 읽기는 그 행 뒤의 행을 직전 기준 글 뒤의 자리로 맞춘다.
    # 정상 이어 읽기는 이어진 기준 글의 행이다. 바뀐 자리로 이어진 읽기는 직전 마지막 기준 글이 수정·삭제로 바뀌었어도 맞춘 행이 같은 물리적 자리다.
    # 이미 알린 읽지 못한 행은 같은 자리라서 다시 세지 않고, 그 자리에 삭제 표시가 있으면 앞 기록은 그 삭제로 소비된다. 그 아래 새 행은 센다.
    $aligned = $null
    if ($null -ne $change) {
        $aligned = Get-KakaoUiaAlignedAnchor $previousPlaces $change
    } elseif ($index -ge 0 -and @($State.anchors).Count -gt 0) {
        $aligned = [pscustomobject]@{ row = [Array]::IndexOf($Rows, $anchors[$index]); anchor = [string]@($State.anchors)[-1] }
    }
    if ($null -ne $aligned -and $aligned.row -ge 0) {
        $alignedObservations = @(Get-KakaoUiaObservations $Rows $baseAnchor $aligned.row $aligned.anchor)
        $repeatedUnreadable = Find-KakaoUiaRepeatedUnreadable $previousObservations $alignedObservations 'tail'
    }
    # 이미 센 마지막 기준 글 뒤의 삭제 표시는 다시 세지 않는다. 그 아래에 읽지 못한 행이 있어도 같다.
    $deletedTail = 0
    for ($i = $previousPlaces.Count - 1; $i -ge 0 -and $previousPlaces[$i].kind -cin @('deleted', 'unread', 'unreadable'); $i--) {
        if ($previousPlaces[$i].kind -ceq 'deleted') { $deletedTail++ }
    }
    $after = -1
    $changes = @()
    $advanced = $anchors.Count -gt $index + 1
    if ($null -ne $change) {
        $after = [Array]::IndexOf($Rows, $Rows[$change.end])
        $changes = @($change.changes)
        $deletedTail = 0
        $advanced = @($anchors | Where-Object { [Array]::IndexOf($Rows, $_) -gt $after }).Count -gt 0
    } elseif ($index -ge 0) {
        $after = [Array]::IndexOf($Rows, $anchors[$index])
        if ($after -lt 0) { throw '카카오톡 화면의 글 순서를 확인할 수 없습니다.' }
        $placeEnd = $previousPlaces.Count - 1 - $deletedTail
        if ($placeEnd -ge 0) {
            # 기준 글 위의 오래된 글은 기존 규칙대로 다시 넣지 않는다. 바뀐 사실만 반영한다.
            $changes = @($overlapAlignment.changes)
            foreach ($item in $changes) { $item.recent = $false }
        }
    }
    $floor = ConvertTo-KakaoTime $State.floor
    $collected = [DateTimeOffset]::UtcNow.ToString('o')
    $pending = @($State.pending)
    $replaced = @(foreach ($item in $changes) {
        $at = -1
        for ($i = $pending.Count - 1; $i -ge 0; $i--) {
            if ([string]::Equals([string](Get-KakaoField $pending[$i] 'screen_id'), $item.before.id, [StringComparison]::Ordinal)) { $at = $i; break }
        }
        # 아직 정리하지 않은 옛 모양이 있으면 지운 글의 원문은 빼고, 고친 글은 새 모양으로 바꾼다.
        if ($at -ge 0) {
            if ($item.action -ceq 'deleted' -or $item.recent) {
                $pending = @(for ($i = 0; $i -lt $pending.Count; $i++) { if ($i -ne $at) { $pending[$i] } })
            } else {
                $pending[$at] | Add-Member -NotePropertyName changed_later -NotePropertyValue $true -Force
            }
        }
        $State | Add-Member -NotePropertyName changed -NotePropertyValue $true -Force
        if ($item.action -ceq 'deleted' -or $item.recent) { New-KakaoUiaPending $item.row $collected $unverified }
    })
    Set-KakaoUiaRepeatPossible $State $repeatedUnreadable
    $new = @(for ($i = $after + 1; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        $time = ConvertTo-KakaoTime $row.time
        if ($row.screen_kind -ceq 'unreadable') {
            if ($repeatedUnreadable.ContainsKey($i)) { continue }
        } elseif ($row.screen_kind -ceq 'deleted') {
            if ($deletedTail -gt 0) { $deletedTail--; continue }
        } elseif ($time -lt $oldLatest -or $time -le $floor -or ($row.screen_kind -ceq 'unread' -and -not $advanced)) { continue }
        New-KakaoUiaPending $row $collected $unverified
    })
    $State.pending = @($pending) + $replaced + $new
    $State | Add-Member -NotePropertyName unreadable_tail -NotePropertyValue $tail -Force
    if ($null -ne $change -or $latest -ge $oldLatest) {
        $State.anchors = $fingerprints
        $State | Add-Member -NotePropertyName places -NotePropertyValue $places -Force
        # 날짜 구분선이 없는 오래된 화면을 다시 읽을 때 날짜를 오늘로 바꾸지 않는다.
        if ($advanced -or $null -ne $change) { Set-KakaoUiaLatest $State $latest }
    }
}

function Receive-KakaoUiaRoom {
    param($Paths, $Inbox, $Room, $Adapter)
    if (-not (Get-KakaoFlag $Room 'intake' $true)) { return }
    $existing = @($Inbox.rooms | Where-Object { [string]::Equals($_.room, $Room.name, [StringComparison]::Ordinal) })
    $state = $null
    if ($existing.Count -eq 1 -and $existing[0].members -eq $Room.members) { $state = $existing[0] }
    $temp = Join-Path $Paths.State ("uia-read-$([Guid]::NewGuid().ToString('N')).jsonl")
    . (Join-Path $PSScriptRoot 'adapters/uia/versions.ps1')
    $contact = Get-KakaoContact $Paths
    $result = [ordered]@{ kakao_versions = @(); version_notice = $null; screen_scale = $null; screen_scale_effective = 1.0; scale_notice = $null; screen_order = $null; status = 'ok'; reason = $null; gap = $false; members_verified = $false; baseline = $false; state = $state }
    try {
        $null = & (Join-Path $Adapter.Dir 'read.ps1') -Room $Room.name -ExpectMembers $Room.members -Since ([DateTimeOffset]::MinValue) -Out $temp
        if (-not [IO.File]::Exists($temp)) { throw '카카오톡 화면에서 글 목록을 읽지 못했습니다.' }
        $rows = @(Read-KakaoJsonLines $temp)
        foreach ($row in $rows) { $null = ConvertTo-KakaoMessage $row $Room.name 'uia' }
        if ($null -eq $state) {
            $state = [pscustomobject]@{
                room = $Room.name; members = $Room.members; started = $false; anchors = @(); pending = @()
                latest = [DateTimeOffset]::MinValue.ToString('o'); floor = [DateTimeOffset]::MinValue.ToString('o'); gap = ($existing.Count -gt 0)
                places = @(); changed = $false
            }
        }
        $result.baseline = -not $state.started -or $state.anchors.Count -eq 0
        $scale = $null
        if ([IO.File]::Exists(($temp + '.meta.json'))) {
            try { $scale = Get-KakaoField (Read-KakaoJson ($temp + '.meta.json')) 'screen_scale' } catch { }
        }
        if (-not (Test-KakaoUiaCoordinate $scale) -or $scale -le 0) { $scale = $null }
        $result.screen_scale = $scale
        Update-KakaoUiaRoom $state $rows -ScreenScale $scale
        $result.screen_scale_effective = $state.screen_scale_effective
        if ($rows.Count -gt 0) { $result.screen_order = Get-KakaoField $state 'screen_order' }
        $Inbox.rooms = @($Inbox.rooms | Where-Object { -not [string]::Equals($_.room, $Room.name, [StringComparison]::Ordinal) }) + @($state)
        $result.members_verified = $true
        $result.state = $state
    } catch {
        $result.status = 'read_error'
        $result.reason = $_.Exception.Message
    } finally {
        if ([IO.File]::Exists(($temp + '.meta.json'))) {
            try {
                $result.kakao_versions = @((Read-KakaoJson ($temp + '.meta.json')).kakao_versions)
                $result.version_notice = Get-KakaoUiaVersionNotice $result.kakao_versions $contact
            } catch { }
        }
        $result.scale_notice = Get-KakaoUiaScaleNotice $result.screen_scale $contact
        if ($null -ne $result.state) {
            $result.state | Add-Member -NotePropertyName screen_scale -NotePropertyValue $result.screen_scale -Force
            $result.state | Add-Member -NotePropertyName kakao_versions -NotePropertyValue $result.kakao_versions -Force
            $result.state | Add-Member -NotePropertyName version_read_at -NotePropertyValue ([DateTimeOffset]::UtcNow.ToString('o')) -Force
        }
        [IO.File]::Delete($temp)
        [IO.File]::Delete(($temp + '.meta.json'))
    }
    if ($null -ne $result.state) { $result.gap = $result.state.gap }
    if ($result.gap) {
        $warning = "이 구간은 카톡에서 직접 확인해 주세요. 이 방의 자동 답장은 확인할 때까지 멈춥니다. 확인한 뒤 Claude에 '카톡에서 놓친 구간을 확인했어. 새 글 정리를 다시 시작해 줘'라고 요청하세요. 문의: $contact"
        if ($null -eq $result.reason) { $result.reason = $warning } else { $result.reason += " $warning" }
    }
    if ($null -ne $result.state -and -not $result.state.started) {
        $notice = '아직 기준으로 삼을 글이 화면에 없습니다. 방 창에 읽을 수 있는 글이 보이면 그때부터 정리합니다.'
        if ($null -eq $result.reason) { $result.reason = $notice } else { $result.reason += " $notice" }
    } elseif (-not $result.gap -and $result.baseline -and $result.status -ceq 'ok') {
        $result.reason = '현재 화면의 마지막 글을 기준으로 삼았습니다. 다음 새 글부터 정리합니다.'
    }
    if ((Get-KakaoField $result.state 'unreadable_repeat_possible' $false) -eq $true) {
        $notice = '앞서 알린 읽지 못한 글과 같은 글이거나 고쳐진 글일 수 있습니다. 카톡에서 한 번 더 확인해 주세요.'
        if ($null -eq $result.reason) { $result.reason = $notice } else { $result.reason += " $notice" }
    }
    return [pscustomobject]$result
}
