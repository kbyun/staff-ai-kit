. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

# 본문(또는 첨부 표시)과 시각 사이에 끼는 것으로 확인한 표시
$script:KakaoUiaNameMark = '(?:읽지 않음 [0-9]+|수정됨|리액션 [0-9]+개?)'

# 실제 화면에서 확인한 첨부 표시만 인정한다. 새 종류는 실측 뒤 여기에 더한다.
# pattern은 보낸 사람과 덧붙은 표시를 뺀 이름이다. 파일은 글 안의 파일 칸까지 확인하며 파일 이름은 남기지 않는다.
$script:KakaoUiaAttachmentLabels = @(
    [pscustomobject]@{ pattern = '사진, 묶어보내기 (?<count>[1-9][0-9]{0,2})장'; text = '사진 {0}장'; file = $false },
    [pscustomobject]@{ pattern = '사진'; text = '사진'; file = $false },
    [pscustomobject]@{ pattern = '이모티콘'; text = '이모티콘'; file = $false },
    [pscustomobject]@{ pattern = '(?<head>.+), 유효기간: [^,]+, 용량: [^,]+'; text = '파일'; file = $true }
)

function New-KakaoUiaUnreadable {
    param($Item, [string]$Reason, $Minute = $null)
    # 읽지 못한 본문과 이름을 추측하거나 결과 본문에 옮기지 않는다.
    # 읽은 사람 수와 리액션 수는 바뀌므로 같은 글을 다시 세지 않게 식별값에서 뺀다.
    $stable = [regex]::Replace([string]$Item.name, ', (?:읽지 않음 [0-9]+|리액션 [0-9]+개?)(?=, |\z)', '')
    [pscustomobject]@{
        kind = 'unreadable'; type = 'unreadable'; sender = '[확인 필요]'; text = '읽지 못한 글'
        date = $null; minute = $Minute; unreadable_reason = $Reason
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
    foreach ($label in $script:KakaoUiaAttachmentLabels) {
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
    # 삭제 표시는 이름과 글 안의 안내가 모두 맞을 때만 인정한다. 원문과 보낸 사람, 시각은 남아 있지 않다.
    if ($noBody -and $name -ceq '삭제된 메시지' -and (Get-KakaoField $Item 'deleted_mark' $false) -eq $true) {
        return [pscustomobject]@{ kind = 'deleted'; type = 'system'; sender = '[시스템]'; text = '삭제된 글'; date = $null; minute = $null }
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
        return New-KakaoUiaUnreadable $Item 'folded_other_message' $clock
    }
    if ($sender.Length -eq 0) {
        $sender = '[나]'
        if ($type -ceq 'user') { $type = 'self' }
    }
    if ($sender -match '[\p{C}]') { return New-KakaoUiaUnreadable $Item 'unrecognized_sender' $clock }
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

function ConvertFrom-KakaoUiaItems {
    param([string]$Room, [object[]]$Items, [DateTimeOffset]$Now = [DateTimeOffset]::Now, [switch]$IncludeFoldedSelf)
    $position = 0
    $entries = @(foreach ($item in $Items) {
        $converted = ConvertFrom-KakaoUiaItem $item -IncludeFoldedSelf:$IncludeFoldedSelf
        if ($null -ne $converted) {
            [pscustomobject]@{ row = $converted; top = (Get-KakaoField $item 'top'); position = $position }
        }
        $position++
    })
    $order = 'tree'
    if ($entries.Count -gt 0 -and (Get-KakaoUiaScreenOrder $entries)) {
        $order = 'screen'
        $entries = @($entries | Sort-Object -Property @{ Expression = { [double]$_.top } }, @{ Expression = { $_.position } })
    }
    $parsed = @($entries | ForEach-Object { $_.row })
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
        if ($null -ne $row.minute) { $previousMinute = $row.minute }
        elseif ($row.kind -cne 'date') { $source = 'previous_context' }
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
            occurrence = $occurrences[$fingerprint]; screen_kind = $row.kind; full_view = (Get-KakaoField $row 'full_view' $false) -eq $true
            truncated = (Get-KakaoField $row 'truncated' $false) -eq $true
            edited = (Get-KakaoField $row 'edited' $false) -eq $true
            edit_confirmed = (Get-KakaoField $row 'edit_confirmed' $false) -eq $true
            link_card = (Get-KakaoField $row 'link_card' $false) -eq $true
            order_source = $order
        }
    }
}
