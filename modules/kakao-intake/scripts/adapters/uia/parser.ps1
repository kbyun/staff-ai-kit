. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

# 실제 화면에서 확인한 첨부 표시만 인정한다. 새 종류는 실측 뒤 여기에 더한다.
$script:KakaoUiaAttachmentLabels = @('사진')

function New-KakaoUiaUnreadable {
    param($Item, [string]$Reason, $Minute = $null)
    # 읽지 못한 본문과 이름을 추측하거나 결과 본문에 옮기지 않는다.
    [pscustomobject]@{
        kind = 'unreadable'; type = 'unreadable'; sender = '[확인 필요]'; text = '읽지 못한 글'
        date = $null; minute = $Minute; unreadable_reason = $Reason
        unreadable_id = Get-KakaoHash ([string]$Item.name) ([string]$Item.value) $Reason
    }
}

function ConvertFrom-KakaoUiaItem {
    param($Item, [switch]$IncludeFoldedSelf)
    $name = [string]$Item.name
    if ((Get-KakaoField $Item 'ungrouped' $false) -eq $true) {
        return New-KakaoUiaUnreadable $Item 'ungrouped_message'
    }
    if (-not $Item.is_message) {
        if ($name -cmatch '^(?<year>[0-9]{4})년\s*(?<month>[0-9]{1,2})월\s*(?<day>[0-9]{1,2})일\s+[월화수목금토일]요일$') {
            $date = [datetime]::new([int]$Matches.year, [int]$Matches.month, [int]$Matches.day)
            return [pscustomobject]@{ kind = 'date'; type = 'system'; sender = '[시스템]'; text = $name; date = $date; minute = $null }
        }
        if ($name -cmatch '^읽지 않음\s+[0-9]+$') {
            return [pscustomobject]@{ kind = 'unread'; type = 'system'; sender = '[시스템]'; text = $name; date = $null; minute = $null }
        }
        if ($name -cmatch '^.+님이\s+.+님을\s+초대했습니다\.?$|^.+님이\s+(?:들어왔습니다|나갔습니다|퇴장했습니다)\.?$|^.+님을\s+내보냈습니다\.?$') {
            return [pscustomobject]@{ kind = 'notice'; type = 'system'; sender = '[시스템]'; text = $name; date = $null; minute = $null }
        }
        return
    }
    $label = [regex]::Match($name, '(?s)^(?<label>.+), (?<period>오전|오후)\s+(?<hour>[0-9]{1,2}):(?<minute>[0-9]{2})$')
    if (-not $label.Success) { return New-KakaoUiaUnreadable $Item 'unrecognized_label' }
    $hour = [int]$label.Groups['hour'].Value
    $minute = [int]$label.Groups['minute'].Value
    if ($hour -lt 1 -or $hour -gt 12 -or $minute -gt 59) { return New-KakaoUiaUnreadable $Item 'unrecognized_time' }
    $hour = $hour % 12
    if ([string]::Equals($label.Groups['period'].Value, '오후', [StringComparison]::Ordinal)) { $hour += 12 }

    $summary = $label.Groups['label'].Value
    $body = $Item.value
    $type = 'user'
    if ([string]::IsNullOrWhiteSpace($body)) {
        # 첨부는 표시 문구만 저장하고 내용을 읽거나 자동 답장하지 않는다.
        $labels = @($script:KakaoUiaAttachmentLabels | Where-Object {
            $summary -ceq $_ -or $summary.EndsWith((', ' + $_), [StringComparison]::Ordinal)
        })
        if ($labels.Count -ne 1) { return New-KakaoUiaUnreadable $Item 'unknown_empty_body' ($hour * 60 + $minute) }
        $body = $labels[0]
        $type = 'attachment'
    }
    $sender = $null
    $summary = $summary.Replace("`r`n", "`n").Replace("`r", "`n")
    $body = $body.Replace("`r`n", "`n").Replace("`r", "`n")
    $offset = $summary.LastIndexOf($body, [StringComparison]::Ordinal)
    while ($offset -ge 0) {
        $prefix = $summary.Substring(0, $offset)
        $suffix = $summary.Substring($offset + $body.Length)
        if (($prefix.Length -eq 0 -or $prefix.EndsWith(', ', [StringComparison]::Ordinal)) -and
            ($suffix.Length -eq 0 -or $suffix.StartsWith(', ', [StringComparison]::Ordinal))) {
            $sender = ''
            if ($prefix.Length -gt 0) { $sender = $prefix.Substring(0, $prefix.Length - 2) }
            break
        }
        if ($offset -eq 0) { break }
        $offset = $summary.LastIndexOf($body, $offset - 1, [StringComparison]::Ordinal)
    }
    if ($null -eq $sender -and $IncludeFoldedSelf -and $type -ceq 'user' -and
        (Get-KakaoField $Item 'full_view' $false) -eq $true -and
        $summary.Length -gt 0 -and [string]::Equals($body, ($summary + '...'), [StringComparison]::Ordinal)) {
        # 26.10 실측: 내 접힌 글의 접근성 이름에는 본문 앞부분과 시각이,
        # 읽기 전용 Edit에는 같은 앞부분 뒤에 '...'가 있다. 별도 요소 두 개와
        # 전체보기가 일치할 때만 이름에 있는 본문을 쓴다. 기대 글의 글자를 지우지 않는다.
        # 보낸 사람 표시가 있는 다른 사람의 접힌 글이나 수집용 본문은 이 경로로 읽지 않는다.
        $sender = ''
        $body = $summary
    }
    if ($null -eq $sender) { return New-KakaoUiaUnreadable $Item 'unrecognized_body_or_sender' ($hour * 60 + $minute) }
    if ($type -ceq 'user' -and $sender.Length -gt 0 -and (Get-KakaoField $Item 'full_view' $false) -eq $true) {
        return New-KakaoUiaUnreadable $Item 'folded_other_message' ($hour * 60 + $minute)
    }
    if ($sender.Length -eq 0) {
        $sender = '[나]'
        if ($type -ceq 'user') { $type = 'self' }
    }
    if ($sender -match '[\p{C}]') { return New-KakaoUiaUnreadable $Item 'unrecognized_sender' ($hour * 60 + $minute) }
    return [pscustomobject]@{ kind = 'message'; type = $type; sender = $sender; text = $body; date = $null; minute = ($hour * 60 + $minute); full_view = (Get-KakaoField $Item 'full_view' $false) -eq $true }
}

function ConvertFrom-KakaoUiaItems {
    param([string]$Room, [object[]]$Items, [DateTimeOffset]$Now = [DateTimeOffset]::Now, [switch]$IncludeFoldedSelf)
    $parsed = @($Items | ForEach-Object { ConvertFrom-KakaoUiaItem $_ -IncludeFoldedSelf:$IncludeFoldedSelf })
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
        }
    }
}
