. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

# 본문(또는 첨부 표시)과 시각 사이에 끼는 것으로 확인한 표시
$script:KakaoUiaNameMark = '(?:읽지 않음 [0-9]+|수정됨|리액션 [0-9]+개?)'

# 실제 화면에서 확인한 첨부 표시만 인정한다. 새 종류는 실측 뒤 여기에 더한다.
# pattern은 보낸 사람과 덧붙은 표시를 뺀 이름이다. 파일은 글 안의 파일 칸까지 확인하며 파일 이름은 남기지 않는다.
# poll은 투표 묶음 아래 「투표하러 가기」가 있을 때만 쓰며, 이름의 앞부분은 첫 칸의 제목과 맞춰 본다. 항목과 번호는 쓰지 않는다.
$script:KakaoUiaAttachmentLabels = @(
    [pscustomobject]@{ pattern = '(?<head>.+)'; text = '투표'; file = $false; poll = $true },
    [pscustomobject]@{ pattern = '사진, 묶어보내기 (?<count>[1-9][0-9]{0,2})장'; text = '사진 {0}장'; file = $false },
    [pscustomobject]@{ pattern = '사진'; text = '사진'; file = $false },
    [pscustomobject]@{ pattern = '이모티콘'; text = '이모티콘'; file = $false },
    [pscustomobject]@{ pattern = '(?<head>.+), 유효기간: [^,]+, 용량: [^,]+'; text = '파일'; file = $true }
)

function New-KakaoUiaUnreadable {
    param($Item, [string]$Reason, $Minute = $null, [string]$KnownSender = '')
    # 읽지 못한 본문과 이름을 추측하거나 결과 본문에 옮기지 않는다.
    # 읽은 사람 수와 리액션 수는 바뀌므로 같은 글을 다시 세지 않게 식별값에서 뺀다.
    $stable = [regex]::Replace([string]$Item.name, ', (?:읽지 않음 [0-9]+|리액션 [0-9]+개?)(?=, |\z)', '')
    [pscustomobject]@{
        kind = 'unreadable'; type = 'unreadable'; sender = '[확인 필요]'; text = '읽지 못한 글'
        date = $null; minute = $Minute; unreadable_reason = $Reason
        unreadable_family = if ($Reason -ceq 'unrecognized_body_or_sender' -and (Get-KakaoField $Item 'full_view' $false) -eq $true) { 'folded' } else { $null }
        unreadable_sender = if ($KnownSender -and $KnownSender -cne '답장' -and $KnownSender -notmatch '[,，\p{C}]') { Get-KakaoHash $KnownSender } else { $null }
        unreadable_id = Get-KakaoHash $stable ([string]$Item.value) $Reason
    }
}

# 이름 끝의 덧붙은 표시를 하나씩 떼어 낸 모양을 차례대로 돌려준다. 본문도 같은 글자일 수 있다.
function Get-KakaoUiaLabelLevels {
    param([string]$Summary)
    $core = $Summary
    $edited = $false
    [pscustomobject]@{ core = $core; edited = $false }
    while ($true) {
        $match = [regex]::Match($core, "(?s)\A(?<core>.*), (?<mark>$script:KakaoUiaNameMark)\z")
        if (-not $match.Success) { break }
        $core = $match.Groups['core'].Value
        if ($match.Groups['mark'].Value -ceq '수정됨') { $edited = $true }
        [pscustomobject]@{ core = $core; edited = $edited }
    }
}

function Resolve-KakaoUiaAttachment {
    param($Item, [string]$Summary)
    $level = @(Get-KakaoUiaLabelLevels $Summary)[-1]
    $universal = (Get-KakaoField $Item 'universal' $false) -eq $true
    foreach ($label in $script:KakaoUiaAttachmentLabels) {
        if ((Get-KakaoField $label 'poll' $false) -eq $true) {
            if ((Get-KakaoField $Item 'poll' $false) -ne $true) { continue }
            $title = [string](Get-KakaoField $Item 'universal_title')
            if (-not $title) { continue }
            $title = $title.Replace("`r`n", "`n").Replace("`r", "`n")
            if ([string]::Equals($level.core, $title, [StringComparison]::Ordinal)) {
                return [pscustomobject]@{ sender = ''; text = $label.text; edited = $level.edited }
            }
            if ($level.core.EndsWith((', ' + $title), [StringComparison]::Ordinal)) {
                return [pscustomobject]@{ sender = $level.core.Substring(0, $level.core.Length - $title.Length - 2); text = $label.text; edited = $level.edited }
            }
            continue
        }
        # 투표가 아닌 묶음 카드는 다른 첨부 표시로 읽지 않는다.
        if ($universal) { continue }
        if ($label.file) {
            if ((Get-KakaoField $Item 'file_content' $false) -ne $true) { continue }
            $match = [regex]::Match($level.core, ('(?s)\A' + $label.pattern + '\z'))
            if (-not $match.Success) { continue }
            # 파일 칸의 이름과 맞춰 보낸 사람과 파일 이름의 경계를 확인한다.
            $head = $match.Groups['head'].Value
            # Get-KakaoField는 배열을 통째로 돌려주므로 변수에 담은 뒤 하나씩 거른다.
            $texts = Get-KakaoField $Item 'file_texts' @()
            $names = @($texts | Where-Object {
                $_ -is [string] -and $_.Length -gt 0 -and
                ([string]::Equals($head, $_, [StringComparison]::Ordinal) -or $head.EndsWith((', ' + $_), [StringComparison]::Ordinal))
            } | Sort-Object { $_.Length } -Descending)
            if ($names.Count -eq 0) { continue }
            $sender = ''
            if ($head.Length -gt $names[0].Length) { $sender = $head.Substring(0, $head.Length - $names[0].Length - 2) }
            return [pscustomobject]@{ sender = $sender; text = $label.text; edited = $level.edited }
        }
        $match = [regex]::Match($level.core, ('(?s)\A(?:(?<sender>.+), )?(?:' + $label.pattern + ')\z'))
        if (-not $match.Success) { continue }
        return [pscustomobject]@{
            sender = $match.Groups['sender'].Value
            text = ($label.text -f $match.Groups['count'].Value)
            edited = $level.edited
        }
    }
}

# 이름에서 본문의 자리를 찾아 보낸 사람을 정한다. 본문 자체는 Edit 값만 쓴다.
function Resolve-KakaoUiaSender {
    param([string]$Summary, [string]$Body, [string[]]$Cards = @())
    $card = ''
    if ($Cards.Count -gt 0) {
        # 링크 카드 글은 본문 뒤에 붙고 「링크」로 끝난다. 카드 설명은 이름에서 빠진 실측이 있다.
        $card = '(?:' + (($Cards | ForEach-Object { '(?: ' + [regex]::Escape($_) + ')?' }) -join '') + ' 링크)?'
    }
    $tail = '\A' + $card + "(?<marks>(?:, $script:KakaoUiaNameMark)*)\z"
    # 뒤에 확인한 표시만 남는 첫 자리를 쓴다. 본문이 「수정됨」 같은 표시와 같아도 보낸 사람이 밀리지 않는다.
    $offset = $Summary.IndexOf($Body, [StringComparison]::Ordinal)
    while ($offset -ge 0) {
        $prefix = $Summary.Substring(0, $offset)
        if ($prefix.Length -eq 0 -or $prefix.EndsWith(', ', [StringComparison]::Ordinal)) {
            $match = [regex]::Match($Summary.Substring($offset + $Body.Length), $tail)
            if ($match.Success) {
                $sender = ''
                if ($prefix.Length -gt 0) { $sender = $prefix.Substring(0, $prefix.Length - 2) }
                $edited = $match.Groups['marks'].Value -cmatch ', 수정됨(?=, |\z)'
                return [pscustomobject]@{ sender = $sender; edited = $edited; confirmed = $edited }
            }
        }
        $offset = $Summary.IndexOf($Body, $offset + 1, [StringComparison]::Ordinal)
    }
    if ($Cards.Count -gt 0) { return }
    # 확인하지 않은 덧붙은 표시는 뒤에서부터 본문을 찾는다. 이 경로의 수정 표시는 연결 근거로 쓰지 않는다.
    $offset = $Summary.LastIndexOf($Body, [StringComparison]::Ordinal)
    while ($offset -ge 0) {
        $prefix = $Summary.Substring(0, $offset)
        $suffix = $Summary.Substring($offset + $Body.Length)
        if (($prefix.Length -eq 0 -or $prefix.EndsWith(', ', [StringComparison]::Ordinal)) -and
            ($suffix.Length -eq 0 -or $suffix.StartsWith(', ', [StringComparison]::Ordinal))) {
            $sender = ''
            if ($prefix.Length -gt 0) { $sender = $prefix.Substring(0, $prefix.Length - 2) }
            return [pscustomobject]@{ sender = $sender; edited = ($suffix -cmatch ', 수정됨(?=, |\z)'); confirmed = $false }
        }
        if ($offset -eq 0) { break }
        $offset = $Summary.LastIndexOf($Body, $offset - 1, [StringComparison]::Ordinal)
    }
}

function New-KakaoUiaNoticeRow {
    [pscustomobject]@{ kind = 'notice'; type = 'system'; sender = '[시스템]'; text = '공지가 등록되었습니다.'; date = $null; minute = $null }
}

function New-KakaoUiaDeletedRow {
    [pscustomobject]@{ kind = 'deleted'; type = 'system'; sender = '[시스템]'; text = '삭제된 글'; date = $null; minute = $null }
}

function New-KakaoUiaMessageRow {
    param([string]$Sender, [string]$Type, [string]$Text, $Minute, [bool]$FullView = $false, [bool]$Truncated = $false,
        [bool]$Edited = $false, [bool]$Confirmed = $false, [bool]$LinkCard = $false, [bool]$Reply = $false)
    if ($Sender.Length -eq 0) {
        $Sender = '[나]'
        if ($Type -ceq 'user') { $Type = 'self' }
    }
    $row = [pscustomobject]@{
        kind = 'message'; type = $Type; sender = $Sender; text = $Text; date = $null; minute = $Minute; full_view = $FullView
        truncated = $Truncated; edited = $Edited; edit_confirmed = $Confirmed; link_card = $LinkCard
    }
    if ($Reply) { $row | Add-Member -NotePropertyName reply -NotePropertyValue $true }
    return $row
}

# 26.10 실측(내 답장): 이름은 「답장, 본문, 나에게 답장, 원본 메시지, 원문, 덧붙은 표시, 시각」이다.
# 본문은 TalkObjectText 하나에서만 읽고, 원문은 이름을 맞춰 보는 데만 쓴다. 한 가지로만 풀릴 때만 읽는다.
function ConvertFrom-KakaoUiaReply {
    param($Item, [string]$Summary, [int]$Clock)
    $body = [string]$Item.value
    $to = [string](Get-KakaoField $Item 'reply_to')
    $original = Get-KakaoField $Item 'reply_original'
    # Get-KakaoField는 배열을 통째로 돌려주므로 변수에 담은 뒤 센다.
    $cardValues = Get-KakaoField $Item 'link_cards' @()
    $cards = @($cardValues | Where-Object { $_ -is [string] -and $_.Length -gt 0 })
    if ([string]::IsNullOrWhiteSpace($body) -or (Get-KakaoField $Item 'body_edits') -ne 1 -or -not $to -or $original -isnot [string] -or $original.Length -eq 0 -or $cards.Count -gt 0 -or
        (Get-KakaoField $Item 'full_view' $false) -eq $true) {
        return New-KakaoUiaUnreadable $Item 'reply_unrecognized' $Clock
    }
    $body = $body.Replace("`r`n", "`n").Replace("`r", "`n")
    $middle = '답장, ' + $body + ', ' + $to + '에게 답장, 원본 메시지'
    if ($original -is [string] -and $original.Length -gt 0) { $middle += ', ' + $original.Replace("`r`n", "`n").Replace("`r", "`n") }
    $found = @()
    $offset = $Summary.IndexOf($middle, [StringComparison]::Ordinal)
    while ($offset -ge 0) {
        $prefix = $Summary.Substring(0, $offset)
        $suffix = $Summary.Substring($offset + $middle.Length)
        if (($prefix.Length -eq 0 -or $prefix.EndsWith(', ', [StringComparison]::Ordinal)) -and
            $suffix -cmatch "\A(?:, $script:KakaoUiaNameMark)*\z") {
            $sender = ''
            if ($prefix.Length -gt 0) { $sender = $prefix.Substring(0, $prefix.Length - 2) }
            $found += [pscustomobject]@{ sender = $sender; edited = ($suffix -cmatch ', 수정됨(?=, |\z)') }
        }
        $offset = $Summary.IndexOf($middle, $offset + 1, [StringComparison]::Ordinal)
    }
    if ($found.Count -ne 1 -or $found[0].sender -ceq '답장' -or $found[0].sender -match '[,，\p{C}]') { return New-KakaoUiaUnreadable $Item 'reply_unrecognized' $Clock }
    $marked = (Get-KakaoField $Item 'edited_mark' $false) -eq $true
    return New-KakaoUiaMessageRow $found[0].sender 'user' $body $Clock -Edited ($found[0].edited -or $marked) -Confirmed ($found[0].edited -and $marked) -Reply $true
}

function ConvertFrom-KakaoUiaItem {
    param($Item, [switch]$IncludeFoldedSelf)
    $name = [string]$Item.name
    if ((Get-KakaoField $Item 'ungrouped' $false) -eq $true) {
        return New-KakaoUiaUnreadable $Item 'ungrouped_message'
    }
    $body = $Item.value
    $bodyEdits = Get-KakaoField $Item 'body_edits'
    $noBody = [string]::IsNullOrWhiteSpace($body) -and ($null -eq $bodyEdits -or $bodyEdits -eq 0)
    # 26.10의 날짜 구분선은 글 요소이며 이름 앞에 「날짜 」가 붙는다. 앞머리 없는 이름은 글 요소가 아닐 때만 인정한다.
    $datePrefix = '(?:날짜 )?'
    if ($Item.is_message) { $datePrefix = '날짜 ' }
    if ((-not $Item.is_message -or $noBody) -and
        $name -cmatch "\A$datePrefix(?<label>(?<year>[0-9]{4})년\s*(?<month>[0-9]{1,2})월\s*(?<day>[0-9]{1,2})일\s+[월화수목금토일]요일)\z") {
        $label = $Matches.label
        $date = $null
        try { $date = [datetime]::new([int]$Matches.year, [int]$Matches.month, [int]$Matches.day) } catch { }
        if ($null -ne $date) {
            return [pscustomobject]@{ kind = 'date'; type = 'system'; sender = '[시스템]'; text = $label; date = $date; minute = $null }
        }
    }
    if (-not $Item.is_message) {
        if ($name -cmatch '^읽지 않음\s+[0-9]+$') {
            return [pscustomobject]@{ kind = 'unread'; type = 'system'; sender = '[시스템]'; text = $name; date = $null; minute = $null }
        }
        if ($name -cmatch '^.+님이\s+.+님을\s+초대했습니다\.?$|^.+님이\s+(?:들어왔습니다|나갔습니다|퇴장했습니다)\.?$|^.+님을\s+내보냈습니다\.?$') {
            return [pscustomobject]@{ kind = 'notice'; type = 'system'; sender = '[시스템]'; text = $name; date = $null; minute = $null }
        }
        return
    }
    # 공지 등록 안내는 이름과 글 안의 공지 칸이 모두 맞을 때만 시스템 안내로 읽는다. 시각과 보낸 사람이 없다.
    if ($noBody -and $name -ceq '공지가 등록되었습니다.' -and (Get-KakaoField $Item 'board_notice' $false) -eq $true) {
        return New-KakaoUiaNoticeRow
    }
    # 삭제 표시는 이름과 글 안의 안내가 모두 맞을 때만 인정한다. 원문과 보낸 사람, 시각은 남아 있지 않다.
    if ($noBody -and $name -ceq '삭제된 메시지' -and (Get-KakaoField $Item 'deleted_mark' $false) -eq $true) {
        return New-KakaoUiaDeletedRow
    }
    $label = [regex]::Match($name, '(?s)^(?<label>.+), (?<period>오전|오후)\s+(?<hour>[0-9]{1,2}):(?<minute>[0-9]{2})$')
    if (-not $label.Success) { return New-KakaoUiaUnreadable $Item 'unrecognized_label' }
    $hour = [int]$label.Groups['hour'].Value
    $minute = [int]$label.Groups['minute'].Value
    if ($hour -lt 1 -or $hour -gt 12 -or $minute -gt 59) { return New-KakaoUiaUnreadable $Item 'unrecognized_time' }
    $hour = $hour % 12
    if ([string]::Equals($label.Groups['period'].Value, '오후', [StringComparison]::Ordinal)) { $hour += 12 }
    $clock = $hour * 60 + $minute

    $summary = $label.Groups['label'].Value.Replace("`r`n", "`n").Replace("`r", "`n")
    if ($null -ne $bodyEdits -and $bodyEdits -gt 1) { return New-KakaoUiaUnreadable $Item 'multiple_body_edits' $clock }
    if ((Get-KakaoField $Item 'reply_header' $false) -eq $true) { return ConvertFrom-KakaoUiaReply $Item $summary $clock }
    # 답장 이름인데 하위 띠를 확인하지 못했으면 일반 글로 승격하지 않는다. 본문의 낱말 「답장」과 구분한다.
    if ($summary -cmatch '(?s)\A(?:[^,]+, )?답장, .*?, [^,]+에게 답장(?:, |\z)') {
        return New-KakaoUiaUnreadable $Item 'reply_unrecognized' $clock
    }
    $values = Get-KakaoField $Item 'link_cards' @()
    $cards = @($values | Where-Object { $_ -is [string] -and $_.Length -gt 0 } |
        ForEach-Object { $_.Replace("`r`n", "`n").Replace("`r", "`n") })
    $type = 'user'
    $sender = $null
    $edited = $false
    $confirmed = $false
    $truncated = $false
    $marked = (Get-KakaoField $Item 'edited_mark' $false) -eq $true
    $fullView = (Get-KakaoField $Item 'full_view' $false) -eq $true
    if ([string]::IsNullOrWhiteSpace($body)) {
        # 첨부는 표시 문구만 저장하고 내용을 읽거나 자동 답장하지 않는다.
        $attachment = $null
        if ($noBody -and $cards.Count -eq 0) { $attachment = Resolve-KakaoUiaAttachment $Item $summary }
        if ($null -eq $attachment) { return New-KakaoUiaUnreadable $Item 'unknown_empty_body' $clock }
        $sender = $attachment.sender
        $body = $attachment.text
        $edited = $attachment.edited
        $type = 'attachment'
    } else {
        $body = $body.Replace("`r`n", "`n").Replace("`r", "`n")
        $found = Resolve-KakaoUiaSender $summary $body $cards
        if ($null -ne $found) {
            $sender = $found.sender
            $edited = $found.edited
            $confirmed = $found.confirmed -and $marked
        } elseif ($IncludeFoldedSelf -and $fullView) {
            # 26.10 실측: 내 접힌 글의 접근성 이름에는 본문 앞부분과 덧붙은 표시, 시각이,
            # 읽기 전용 Edit에는 같은 앞부분 뒤에 '...'가 있다. 별도 요소 두 개와
            # 전체보기가 일치할 때만 이름에 있는 앞부분을 쓰고 잘린 글로 표시한다.
            # 보낸 사람 표시가 있는 다른 사람의 접힌 글은 이 경로로 읽지 않는다.
            foreach ($level in @(Get-KakaoUiaLabelLevels $summary)) {
                if ($level.core.Length -gt 0 -and [string]::Equals($body, ($level.core + '...'), [StringComparison]::Ordinal)) {
                    $sender = ''
                    $body = $level.core
                    $edited = $level.edited
                    $confirmed = $level.edited -and $marked
                    $truncated = $true
                    break
                }
            }
        }
    }
    if ($null -eq $sender) { return New-KakaoUiaUnreadable $Item 'unrecognized_body_or_sender' $clock }
    if ($type -ceq 'user' -and $sender.Length -gt 0 -and $fullView) {
        return New-KakaoUiaUnreadable $Item 'folded_other_message' $clock $sender
    }
    if ($sender.Length -eq 0) {
        $sender = '[나]'
        if ($type -ceq 'user') { $type = 'self' }
    }
    if ($sender -ceq '답장' -or $sender -match '[,，\p{C}]') { return New-KakaoUiaUnreadable $Item 'unrecognized_sender' $clock }
    return [pscustomobject]@{
        kind = 'message'; type = $type; sender = $sender; text = $body; date = $null; minute = $clock; full_view = $fullView
        truncated = $truncated; edited = ($edited -or $marked); edit_confirmed = $confirmed; link_card = ($cards.Count -gt 0)
    }
}

# 대화 영역의 요소는 트리 순서와 화면 순서가 다를 수 있다. 모든 글의 위쪽 좌표를 확인한 때만 좌표로 정렬한다.
function Get-KakaoUiaScreenOrder {
    param([object[]]$Entries)
    $tops = New-Object 'System.Collections.Generic.List[double]'
    foreach ($entry in $Entries) {
        $top = $entry.top
        if ($top -isnot [double] -and $top -isnot [int] -and $top -isnot [long] -and $top -isnot [decimal]) { return $false }
        if ([double]::IsNaN([double]$top) -or [double]::IsInfinity([double]$top)) { return $false }
        $tops.Add([double]$top)
    }
    # 여러 글이 모두 같은 자리라면 좌표를 믿지 않는다.
    return ($tops.Count -lt 2 -or @($tops | Sort-Object -Unique).Count -gt 1)
}

function Test-KakaoUiaNumber {
    param($Value)
    if ($Value -isnot [double] -and $Value -isnot [int] -and $Value -isnot [long] -and $Value -isnot [decimal]) { return $false }
    return -not ([double]::IsNaN([double]$Value) -or [double]::IsInfinity([double]$Value))
}

function ConvertTo-KakaoUiaClock {
    param([string]$Label)
    $match = [regex]::Match($Label, '\A(?<period>오전|오후)\s+(?<hour>[0-9]{1,2}):(?<minute>[0-9]{2})\z')
    if (-not $match.Success) { return }
    $hour = [int]$match.Groups['hour'].Value
    $minute = [int]$match.Groups['minute'].Value
    if ($hour -lt 1 -or $hour -gt 12 -or $minute -gt 59) { return }
    $hour = $hour % 12
    if ([string]::Equals($match.Groups['period'].Value, '오후', [StringComparison]::Ordinal)) { $hour += 12 }
    return ($hour * 60 + $minute)
}

# 조각 묶음의 거리 기준(화면 점 단위). 26.10 실측: 같은 사람의 이어진 글 사이 7, 이름 아래 본문 22,
# 링크 카드는 본문 6 아래, 시각과 「1」은 내용 묶음 높이 안이거나 아래로 2 이내.
$script:KakaoUiaPieceGap = [pscustomobject]@{ header = 40; header_row = 6; aux_above = 4; aux_below = 24; card = 30; next = 24; self_edge = 32 }

function New-KakaoUiaPieceGroup {
    param($Piece, [string]$Kind)
    [pscustomobject]@{
        kind = $Kind; top = [double]$Piece.top; bottom = [double]$Piece.bottom; right = (Get-KakaoField $Piece 'right')
        area_right = (Get-KakaoField $Piece 'area_right'); position = $Piece.position; value = (Get-KakaoField $Piece 'value')
        header = $null; time = $null; conflict = $false; edited = ((Get-KakaoField $Piece 'edited_mark' $false) -eq $true)
        full = $false; cards = @(); piece = $Piece
    }
}

# 화면 밖으로 밀린 글의 조각 하나를 글 한 건으로 바꾼다. 보낸 쪽이나 내용을 정할 수 없으면 읽지 못한 글이다.
function ConvertFrom-KakaoUiaPieceGroup {
    param($Group, [switch]$IncludeFoldedSelf)
    $piece = $Group.piece
    $label = [string]$Group.time
    # 읽지 못한 글의 식별값은 조각 종류, 시각 표시, 본문 값으로 만든다. 읽은 사람 수는 넣지 않는다.
    $stand = [pscustomobject]@{ name = ('조각 ' + $Group.kind + ' ' + $label); value = [string]$Group.value }
    $minute = $null
    if ($label) {
        $minute = ConvertTo-KakaoUiaClock $label
        if ($null -eq $minute) { return New-KakaoUiaUnreadable $stand 'unrecognized_time' }
    }
    if ($Group.conflict) { return New-KakaoUiaUnreadable $stand 'fragment_conflict' $minute }
    switch ($Group.kind) {
        'control' {
            if ((Get-KakaoField $piece 'deleted_mark' $false) -eq $true) { return New-KakaoUiaDeletedRow }
            if ((Get-KakaoField $piece 'board_notice' $false) -eq $true) { return New-KakaoUiaNoticeRow }
            $date = [string](Get-KakaoField $piece 'date_text')
            if ($date) {
                $row = ConvertFrom-KakaoUiaItem ([pscustomobject]@{ name = ('날짜 ' + $date); value = $null; is_message = $true })
                if ($null -ne $row -and $row.kind -ceq 'date') { return $row }
            }
            return New-KakaoUiaUnreadable $stand 'unrecognized_label' $minute
        }
        'images' { return New-KakaoUiaUnreadable $stand 'fragment_images_count_unknown' $minute }
        'unknown' { return New-KakaoUiaUnreadable $stand 'ungrouped_message' $minute }
        'orphan' { return New-KakaoUiaUnreadable $stand 'fragment_without_body' $minute }
    }
    # 보낸 쪽: 바로 위에 프로필과 이름 조각이 있으면 그 사람, 없고 대화 영역 오른쪽 끝에 붙어 있으면 나.
    $sender = $null
    $self = (Test-KakaoUiaNumber $Group.right) -and (Test-KakaoUiaNumber $Group.area_right) -and
        ([double]$Group.right -ge ([double]$Group.area_right - $script:KakaoUiaPieceGap.self_edge))
    if ($null -ne $Group.header) {
        if ($self -or -not $Group.header.sender -or $Group.header.sender -ceq '답장' -or $Group.header.sender -match '[,，\p{C}]') { return New-KakaoUiaUnreadable $stand 'fragment_sender_unknown' $minute }
        $sender = [string]$Group.header.sender
    } elseif ($self) {
        $sender = ''
    } else {
        return New-KakaoUiaUnreadable $stand 'fragment_sender_unknown' $minute
    }
    switch ($Group.kind) {
        'file' { return New-KakaoUiaMessageRow $sender 'attachment' '파일' $minute -Edited $Group.edited }
        'universal' {
            if ((Get-KakaoField $piece 'poll' $false) -eq $true) { return New-KakaoUiaMessageRow $sender 'attachment' '투표' $minute -Edited $Group.edited }
            return New-KakaoUiaUnreadable $stand 'unknown_universal' $minute
        }
    }
    $body = [string]$Group.value
    if ([string]::IsNullOrWhiteSpace($body)) { return New-KakaoUiaUnreadable $stand 'unknown_empty_body' $minute }
    $body = $body.Replace("`r`n", "`n").Replace("`r", "`n")
    $truncated = $false
    if ($Group.full) {
        # 접힌 글 조각: 내 글의 본문이 '...'로 끝날 때만 앞부분을 잘린 내 글로 쓴다. 묶인 글과 같은 앞부분이 된다.
        if ($sender.Length -gt 0) { return New-KakaoUiaUnreadable $stand 'folded_other_message' $minute $sender }
        if (-not $IncludeFoldedSelf -or $body.Length -le 3 -or -not $body.EndsWith('...', [StringComparison]::Ordinal)) {
            return New-KakaoUiaUnreadable $stand 'folded_fragment' $minute
        }
        $body = $body.Substring(0, $body.Length - 3)
        $truncated = $true
    }
    return New-KakaoUiaMessageRow $sender 'user' $body $minute -FullView $Group.full -Truncated $truncated -Edited $Group.edited -LinkCard ($Group.cards.Count -gt 0)
}

# 화면 밖 조각을 위쪽 좌표로 묶는다. 결과는 글 한 건마다 위치와, 시각을 다음 글에서 빌려야 하는지를 담는다.
# 묶을 수 없는 조각은 경계(barrier)로 남겨 그 너머로 시각을 빌리지 않게 한다.
function ConvertFrom-KakaoUiaPieces {
    param([object[]]$Pieces, [switch]$IncludeFoldedSelf)
    $contentKinds = @('body', 'file', 'images', 'universal', 'scrap', 'control', 'unknown')
    $placed = @($Pieces | Where-Object { (Test-KakaoUiaNumber $_.top) -and (Test-KakaoUiaNumber $_.bottom) }).Count -eq $Pieces.Count
    if (-not $placed) {
        # 좌표가 없으면 묶지 않는다. 내용 조각은 읽지 못한 글로 남기고 시스템 안내 이름만 읽는다.
        foreach ($piece in $Pieces) {
            $row = $null
            if ($piece.piece -ceq 'label') {
                $row = ConvertFrom-KakaoUiaItem ([pscustomobject]@{ name = $piece.name; value = $null; is_message = $false })
            } elseif ($piece.piece -cin $contentKinds) {
                $row = New-KakaoUiaUnreadable $piece 'ungrouped_message'
            }
            if ($null -ne $row) { [pscustomobject]@{ row = $row; top = $piece.top; bottom = $piece.bottom; position = $piece.position; borrow = $false; barrier = $false } }
        }
        return
    }
    $gap = $script:KakaoUiaPieceGap
    $sorted = @($Pieces | Sort-Object -Property @{ Expression = { [double]$_.top } }, @{ Expression = { $_.position } })
    $groups = New-Object 'System.Collections.Generic.List[object]'
    $header = $null
    $current = $null
    foreach ($piece in $sorted) {
        $kind = $piece.piece
        if ($kind -ceq 'profile') {
            if ($null -ne $header) { $groups.Add([pscustomobject]@{ kind = 'barrier'; top = $header.top; bottom = $header.top; position = $header.position }) }
            $header = [pscustomobject]@{ top = [double]$piece.top; sender = $null; position = $piece.position }
            continue
        }
        if ($kind -ceq 'label') {
            if ($null -ne $header -and $null -eq $header.sender -and [Math]::Abs([double]$piece.top - $header.top) -le $gap.header_row) {
                $header.sender = [string]$piece.name
                continue
            }
            $system = ConvertFrom-KakaoUiaItem ([pscustomobject]@{ name = $piece.name; value = $null; is_message = $false })
            if ($null -ne $system) {
                $groups.Add([pscustomobject]@{ kind = 'row'; row = $system; top = [double]$piece.top; bottom = [double]$piece.bottom; position = $piece.position })
            } else {
                $groups.Add([pscustomobject]@{ kind = 'barrier'; top = [double]$piece.top; bottom = [double]$piece.bottom; position = $piece.position })
            }
            $current = $null
            continue
        }
        if ($kind -ceq 'scrap') {
            # 링크 카드는 바로 앞 본문에 붙는다(26.10 실측: 본문 아래 6).
            if ($null -ne $current -and $current.kind -ceq 'body' -and [double]$piece.top -ge $current.top -and
                [double]$piece.top -le $current.bottom + $gap.card) {
                # 링크 카드 글이라는 표시만 남긴다. 카드 내용은 쓰지 않는다.
                $current.cards = @('링크')
                $current.bottom = [Math]::Max($current.bottom, [double]$piece.bottom)
                continue
            }
            $group = New-KakaoUiaPieceGroup $piece 'orphan'
            $groups.Add($group)
            $current = $null
            continue
        }
        if ($kind -cin $contentKinds) {
            $group = New-KakaoUiaPieceGroup $piece $kind
            if ($null -ne $header) {
                $distance = $group.top - $header.top
                if ($distance -ge 0 -and $distance -le $gap.header) { $group.header = $header }
                else { $groups.Add([pscustomobject]@{ kind = 'barrier'; top = $header.top; bottom = $header.top; position = $header.position }) }
                $header = $null
            }
            $groups.Add($group)
            $current = $group
            continue
        }
        if ($kind -cin @('time', 'count', 'edited', 'fullview')) {
            $top = [double]$piece.top
            if ($null -ne $current -and $top -ge $current.top - $gap.aux_above -and $top -le $current.bottom + $gap.aux_below) {
                switch ($kind) {
                    'time' { if ($null -ne $current.time) { $current.conflict = $true } else { $current.time = [string]$piece.name } }
                    'edited' { $current.edited = $true }
                    'fullview' { $current.full = $true }
                }
                continue
            }
            # 「1」만 떨어져 있으면 무시한다. 본문 없는 시각은 내용을 볼 수 없는 글(이모티콘 등)이다.
            if ($kind -ceq 'count') { continue }
            if ($kind -ceq 'time') {
                $group = New-KakaoUiaPieceGroup $piece 'orphan'
                $group.time = [string]$piece.name
                $groups.Add($group)
            } else {
                $groups.Add([pscustomobject]@{ kind = 'barrier'; top = $top; bottom = [double]$piece.bottom; position = $piece.position })
            }
            $current = $null
            continue
        }
        $groups.Add([pscustomobject]@{ kind = 'barrier'; top = [double]$piece.top; bottom = [double]$piece.bottom; position = $piece.position })
        $current = $null
    }
    if ($null -ne $header) { $groups.Add([pscustomobject]@{ kind = 'barrier'; top = $header.top; bottom = $header.top; position = $header.position }) }
    foreach ($group in $groups) {
        if ($group.kind -ceq 'barrier') {
            [pscustomobject]@{ row = $null; top = $group.top; bottom = $group.bottom; position = $group.position; borrow = $false; barrier = $true }
            continue
        }
        $row = $null
        if ($group.kind -ceq 'row') { $row = $group.row } else { $row = ConvertFrom-KakaoUiaPieceGroup $group -IncludeFoldedSelf:$IncludeFoldedSelf }
        $borrow = $row.kind -ceq 'message' -and $null -eq $row.minute
        [pscustomobject]@{ row = $row; top = $group.top; bottom = $group.bottom; position = $group.position; borrow = $borrow; barrier = $false }
    }
}

# 같은 사람이 같은 분에 이어 보낸 글은 마지막 글에만 시각이 있다. 시각 없는 조각은 바로 아래에 붙어 이어지는
# 같은 쪽 글의 시각을 쓰고 출처를 남긴다. 사이가 떨어졌거나 다른 사람이면 읽지 못한 글로 둔다.
function Resolve-KakaoUiaBorrowedMinutes {
    param([object[]]$Entries)
    for ($i = $Entries.Count - 1; $i -ge 0; $i--) {
        $entry = $Entries[$i]
        if (-not $entry.borrow) { continue }
        $next = $null
        if ($i + 1 -lt $Entries.Count) { $next = $Entries[$i + 1] }
        $ok = $null -ne $next -and -not $next.barrier -and $next.row.kind -ceq 'message' -and $null -ne $next.row.minute -and
            [string]::Equals($next.row.sender, $entry.row.sender, [StringComparison]::Ordinal) -and
            (Test-KakaoUiaNumber $next.top) -and (Test-KakaoUiaNumber $entry.bottom)
        if ($ok) {
            $distance = [double]$next.top - [double]$entry.bottom
            $ok = $distance -ge (0 - $script:KakaoUiaPieceGap.aux_above) -and $distance -le $script:KakaoUiaPieceGap.next
        }
        if ($ok) {
            $entry.row.minute = $next.row.minute
            $entry.row | Add-Member -NotePropertyName minute_source -NotePropertyValue 'next_message' -Force
        } else {
            $stand = [pscustomobject]@{ name = ('조각 시각 없음 ' + $entry.row.type); value = [string]$entry.row.text }
            $entry.row = New-KakaoUiaUnreadable $stand 'fragment_time_unknown'
        }
        $entry.borrow = $false
    }
}

function ConvertFrom-KakaoUiaItems {
    param([string]$Room, [object[]]$Items, [DateTimeOffset]$Now = [DateTimeOffset]::Now, [switch]$IncludeFoldedSelf, $ScreenScale = $null)
    $position = 0
    $pieces = New-Object 'System.Collections.Generic.List[object]'
    $entries = @(foreach ($item in $Items) {
        if ($null -ne (Get-KakaoField $item 'piece')) {
            $copy = $item.PSObject.Copy()
            $copy | Add-Member -NotePropertyName position -NotePropertyValue $position -Force
            $pieces.Add($copy)
        } else {
            $converted = ConvertFrom-KakaoUiaItem $item -IncludeFoldedSelf:$IncludeFoldedSelf
            if ($null -ne $converted) {
                [pscustomobject]@{ row = $converted; top = (Get-KakaoField $item 'top'); bottom = (Get-KakaoField $item 'bottom'); position = $position; borrow = $false; barrier = $false }
            }
        }
        $position++
    })
    if ($pieces.Count -gt 0) {
        $fragmentEntries = @(ConvertFrom-KakaoUiaPieces $pieces.ToArray() -IncludeFoldedSelf:$IncludeFoldedSelf)
        foreach ($entry in $fragmentEntries) { $entry | Add-Member -NotePropertyName fragment -NotePropertyValue $true }
        $entries += $fragmentEntries
    }
    $order = 'tree'
    if ($entries.Count -gt 0 -and (Get-KakaoUiaScreenOrder $entries)) {
        $order = 'screen'
        $entries = @($entries | Sort-Object -Property @{ Expression = { [double]$_.top } }, @{ Expression = { $_.position } })
    } else {
        $entries = @($entries | Sort-Object -Property @{ Expression = { $_.position } })
    }
    # 마지막 행 뒤의 경계나 머리 조각도 사라지지 않게 읽지 못한 글 한 건으로 남긴다.
    $tailStart = $entries.Count
    while ($tailStart -gt 0 -and $entries[$tailStart - 1].barrier) { $tailStart-- }
    if ($tailStart -lt $entries.Count) {
        $tail = $entries[$tailStart]
        # 좌표는 스크롤로 바뀐다. 앞 행과 조각 종류의 지문으로 같은 끝 조각만 중복 제외한다.
        $context = ''
        if ($tailStart -gt 0) {
            $before = $entries[$tailStart - 1].row
            $context = Get-KakaoHash $before.sender ([string]$before.minute) $before.text $before.kind $before.type
        }
        $marks = @(foreach ($entry in $entries[$tailStart..($entries.Count - 1)]) {
            foreach ($piece in $pieces) {
                if ($piece.position -eq $entry.position) { Get-KakaoHash $piece.piece ([string]$piece.name) ([string](Get-KakaoField $piece 'value')) }
            }
        })
        $stand = [pscustomobject]@{ name = '끝 조각'; value = (Get-KakaoHash $context ($marks -join ',')) }
        $tail.row = New-KakaoUiaUnreadable $stand 'fragment_without_body'
        $tail.barrier = $false
        if ($tailStart + 1 -lt $entries.Count) { $entries = @($entries[0..$tailStart]) }
    }
    Resolve-KakaoUiaBorrowedMinutes $entries
    # 지문은 그대로 두고, 이어 읽기가 조각의 불완전한 구간을 확인할 수 있도록 좌표와 출처를 넘긴다.
    $boundary = $false
    $parsed = @(foreach ($entry in $entries) {
        if ($entry.barrier) { $boundary = $true; continue }
        $entry.row | Add-Member -NotePropertyName screen_top -NotePropertyValue $entry.top -Force
        $height = $null
        if ((Test-KakaoUiaNumber $entry.top) -and (Test-KakaoUiaNumber $entry.bottom)) { $height = $entry.bottom - $entry.top }
        $entry.row | Add-Member -NotePropertyName screen_height -NotePropertyValue $height -Force
        $entry.row | Add-Member -NotePropertyName fragment -NotePropertyValue (Get-KakaoField $entry 'fragment' $false) -Force
        $entry.row | Add-Member -NotePropertyName continuity_break_before -NotePropertyValue $boundary -Force
        $boundary = $false
        $entry.row
    })
    $lastDate = $Now.Date
    $lastMinute = ($Now.Hour * 60 + $Now.Minute)
    $inferredDates = @{}
    # 날짜 구분선이 화면 밖이면 시각 순서로 날짜를 추정하고 그 출처를 표시한다.
    for ($i = $parsed.Count - 1; $i -ge 0; $i--) {
        $row = $parsed[$i]
        if ($null -ne $row.minute) {
            if ($row.minute -gt $lastMinute) { $lastDate = $lastDate.AddDays(-1) }
            $lastMinute = $row.minute
        }
        $inferredDates[$i] = $lastDate
        # 날짜 구분선보다 위의 글은 그 날짜 전의 글이다.
        if ($null -ne $row.date -and $lastDate -ge $row.date) {
            $lastDate = $row.date.AddDays(-1)
            $lastMinute = 24 * 60
        }
    }
    $date = $null
    $previousMinute = 0
    $occurrences = @{}
    for ($i = 0; $i -lt $parsed.Count; $i++) {
        $row = $parsed[$i]
        $source = 'uia_inferred_date'
        if ($null -ne $row.date) {
            $date = $row.date
            $previousMinute = 0
        }
        $rowDate = $inferredDates[$i]
        if ($null -ne $date) {
            $rowDate = $date
            $source = 'observed'
        }
        if ($null -ne $row.minute) {
            $previousMinute = $row.minute
            if ((Get-KakaoField $row 'minute_source') -ceq 'next_message') { $source = 'next_message' }
        } elseif ($row.kind -cne 'date') { $source = 'previous_context' }
        $local = $rowDate.AddMinutes($previousMinute)
        $time = [DateTimeOffset]::new($local, [TimeZoneInfo]::Local.GetUtcOffset($local))
        $fingerprint = Get-KakaoHash $Room $row.sender ([string]$row.minute) $row.text $row.kind $row.type
        if ($row.kind -ceq 'unreadable') { $fingerprint = Get-KakaoHash $Room (Get-KakaoField $row 'unreadable_id') 'unreadable' }
        if (-not $occurrences.ContainsKey($fingerprint)) { $occurrences[$fingerprint] = 0 }
        $occurrences[$fingerprint]++
        [pscustomobject]@{
            room = $Room; sender = $row.sender; time = $time.ToString('o'); text = $row.text
            raw_id = $fingerprint; message_type = $row.type; time_source = $source
            unreadable_reason = Get-KakaoField $row 'unreadable_reason'
            unreadable_sender = Get-KakaoField $row 'unreadable_sender'
            unreadable_family = Get-KakaoField $row 'unreadable_family'
            occurrence = $occurrences[$fingerprint]; screen_kind = $row.kind; full_view = (Get-KakaoField $row 'full_view' $false) -eq $true
            truncated = (Get-KakaoField $row 'truncated' $false) -eq $true
            edited = (Get-KakaoField $row 'edited' $false) -eq $true
            edit_confirmed = (Get-KakaoField $row 'edit_confirmed' $false) -eq $true
            link_card = (Get-KakaoField $row 'link_card' $false) -eq $true
            reply = (Get-KakaoField $row 'reply' $false) -eq $true
            order_source = $order
            screen_scale = $ScreenScale; screen_top = $row.screen_top; screen_height = $row.screen_height; fragment = $row.fragment
            continuity_break_before = $row.continuity_break_before; screen_minute = $row.minute
        }
    }
}
