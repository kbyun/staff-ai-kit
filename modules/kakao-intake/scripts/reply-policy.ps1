function Test-KakaoPrivateShape {
    param([string]$Text)
    # 연락처, 주민번호, 생일, 계좌처럼 생긴 값과 개인을 지칭하는 꼬리표를 거부한다.
    return ($Text.Length -gt 300 -or $Text -match '[\p{C}]|@|https?://|[\\/]|개인정보|이름|성명|담당자|연락|전화|휴대|생년|주민|계좌|참석|건강|상담|환불|입금|참가비|수강료|결제|변경|취소|미정|추후|불만|\d{6}[- ]?[1-8]\d{6}|(?:\+82|0)\d{1,2}[ .()-]*\d{3,4}[ .()-]*\d{4}|\d{4}[ .-]\d{4}[ .-]\d{4}|(?:\d[ -]*){9,}|\d{1,3}(?:\.\d{1,3}){3}|[0-9,]+\s*원|₩')
}

function Get-KakaoAnswerLine {
    param([string]$Type, $Answer, [DateTimeOffset]$Now)
    if ($null -eq $Answer) { return $null }
    $keys = @($Answer.PSObject.Properties | ForEach-Object { $_.Name })
    if ($keys.Count -ne 1) { return $null }
    if ($Type -ceq 'place' -and $keys[0] -ceq 'value') {
        $value = $Answer.value
        if ($value -isnot [string] -or -not [string]::Equals($value, $value.Trim(), [StringComparison]::Ordinal) -or $value.Length -gt 120 -or
            $value -cnotmatch '^[가-힣A-Za-z0-9○() .-]+$' -or (Test-KakaoPrivateShape $value)) { return $null }
        return "장소: $value"
    }
    if ($Type -ceq 'time' -and $keys[0] -ceq 'starts_at') {
        $at = ConvertTo-KakaoTime $Answer.starts_at
        if ($at -le $Now) { return $null }
        $period = '오전'
        if ($at.Hour -ge 12) { $period = '오후' }
        $hour = $at.Hour % 12
        if ($hour -eq 0) { $hour = 12 }
        $minute = ''
        if ($at.Minute -ne 0) { $minute = " $($at.Minute)분" }
        if ($at.Second -ne 0) { return $null }
        return ("시작 시간: {0}년 {1}월 {2}일 {3} {4}시{5}" -f $at.Year, $at.Month, $at.Day, $period, $hour, $minute)
    }
    if ($Type -ceq 'supplies' -and $keys[0] -ceq 'items') {
        $items = $Answer.items
        if ($items -isnot [array] -or $items.Count -lt 1 -or $items.Count -gt 12) { return $null }
        foreach ($item in $items) {
            if ($item -isnot [string] -or -not [string]::Equals($item, $item.Trim(), [StringComparison]::Ordinal) -or $item.Length -gt 40 -or
                $item -cnotmatch '^[가-힣A-Za-z0-9○() .-]+$' -or (Test-KakaoPrivateShape $item)) { return $null }
        }
        return ('준비물: ' + ($items -join ', '))
    }
    return $null
}

function ConvertTo-KakaoQuestion {
    param([string]$Text)
    $question = $Text.Trim()
    if ($question.EndsWith('?', [StringComparison]::Ordinal)) { $question = $question.Substring(0, $question.Length - 1).TrimEnd() }
    return $question
}

function Get-KakaoReply {
    param($Paths, $Message, [string]$RuleId, [DateTimeOffset]$Now)

    $draft = [pscustomobject]@{ reason = 'human_review'; text = $null; evidence = $null }
    if ((Get-KakaoField $Message 'message_type' 'user') -cne 'user' -or (Test-KakaoDraftOnly $Message)) { return $draft }
    $questions = @{
        place = @('장소가 어디인가요', '교육 장소가 어디인가요', '어디로 가면 되나요', '어디에서 하나요', '장소가 어디예요')
        time = @('몇 시에 시작하나요', '교육은 몇 시에 시작하나요', '시작 시간이 언제인가요', '몇 시에 시작해요')
        supplies = @('준비물이 무엇인가요', '무엇을 가져가면 되나요', '준비물이 뭐예요', '준비물이 뭔가요')
    }
    $question = ConvertTo-KakaoQuestion $Message.text
    $type = $null
    foreach ($key in $questions.Keys) {
        if ([Array]::IndexOf($questions[$key], $question) -ge 0) { $type = $key; break }
    }
    if ($null -eq $type) { return $draft }
    $draft.reason = 'no_matching_rule'
    if (-not [IO.File]::Exists($Paths.Rules)) {
        $draft.reason = 'rules_missing'
        return $draft
    }

    try {
        $policyFile = Resolve-KakaoFile $Paths.Root '기관설정/카톡/자동답장_기준.md' @('기관설정')
        $policyHash = Get-KakaoFileHash $policyFile
        $markdown = [IO.File]::ReadAllText($policyFile, $script:KakaoUtf8)
        $blocks = [regex]::Matches($markdown, '(?ms)^\x60{3}kakao-auto-reply-json[ \t]*\r?\n(?<json>.*?)^\x60{3}[ \t]*\r?$')
        if ($blocks.Count -ne 1) { throw '자동답장 기준의 규칙 상자를 확인해 주세요.' }
        $policy = ConvertFrom-KakaoJson $blocks[0].Groups['json'].Value
        $rules = Get-KakaoField $policy 'rules'
        if ($rules -isnot [array]) { throw '자동답장 기준의 rules에는 배열이 필요합니다.' }

        $received = ConvertTo-KakaoTime $Message.time
        $matchesForQuestion = foreach ($rule in $rules) {
            if (-not [string]::Equals((Get-KakaoField $rule 'room'), $Message.room, [StringComparison]::Ordinal) -or
                -not [string]::Equals((Get-KakaoField $rule 'type'), $type, [StringComparison]::Ordinal)) { continue }
            if (-not (Get-KakaoFlag $rule 'approved' $false)) { throw '승인하지 않은 답장 기준입니다.' }
            $phrases = Get-KakaoField $rule 'questions'
            if ($phrases -isnot [array]) { throw '자동답장 기준의 questions에는 배열이 필요합니다.' }
            $accepted = foreach ($phrase in $phrases) {
                if ($phrase -isnot [string] -or [Array]::IndexOf($questions[$type], (ConvertTo-KakaoQuestion $phrase)) -lt 0) {
                    throw '자동 답장할 수 없는 질문이 기준에 들어 있습니다.'
                }
                ConvertTo-KakaoQuestion $phrase
            }
            if ([Array]::IndexOf(@($accepted), $question) -lt 0) { continue }
            $from = ConvertTo-KakaoTime (Get-KakaoField $rule 'valid_from')
            $until = ConvertTo-KakaoTime (Get-KakaoField $rule 'valid_until')
            if ($until -le $from) { throw '자동 답장 기간을 확인해 주세요.' }
            if ($received -ge $from -and $received -le $Now -and $Now -ge $from -and $Now -lt $until) { $rule }
        }
        if (@($matchesForQuestion).Count -ne 1 -or $null -eq $matchesForQuestion -or
            -not [string]::Equals((Get-KakaoField $matchesForQuestion 'id'), $RuleId, [StringComparison]::Ordinal)) {
            return $draft
        }

        $draft.reason = 'evidence_invalid'
        $quote = Get-KakaoField $matchesForQuestion 'notice_line'
        $lineNumber = Get-KakaoField $matchesForQuestion 'notice_line_number'
        $source = Get-KakaoField $matchesForQuestion 'notice_file'
        $template = Get-KakaoField $matchesForQuestion 'reply_template'
        $templates = @('{공지원문}', '공지에 안내된 내용입니다. {공지원문}')
        if ($quote -isnot [string] -or ($lineNumber -isnot [int] -and $lineNumber -isnot [long]) -or $lineNumber -lt 1 -or
            $source -isnot [string] -or (Test-KakaoPrivateShape $quote) -or [Array]::IndexOf($templates, $template) -lt 0) {
            return $draft
        }
        $extension = [IO.Path]::GetExtension($source).ToLowerInvariant()
        if ([Array]::IndexOf(@('.md', '.txt'), $extension) -lt 0) { return $draft }
        $sourceFile = Resolve-KakaoFile $Paths.Root $source @('기관설정', '지식')
        $sourceHash = Get-KakaoFileHash $sourceFile
        $sourceLines = [IO.File]::ReadAllLines($sourceFile, $script:KakaoUtf8)
        if ($lineNumber -gt $sourceLines.Count -or -not [string]::Equals($sourceLines[$lineNumber - 1], $quote, [StringComparison]::Ordinal)) { return $draft }
        $notices = [regex]::Matches(($sourceLines -join "`n"), '(?ms)^\x60{3}kakao-notice-json[ \t]*\n(?<json>.*?)^\x60{3}[ \t]*$')
        if ($notices.Count -ne 1) { return $draft }
        $notice = ConvertFrom-KakaoJson $notices[0].Groups['json'].Value
        if (-not (Get-KakaoFlag $notice 'approved' $false) -or
            -not [string]::Equals((Get-KakaoField $notice 'id'), (Get-KakaoField $matchesForQuestion 'notice_id'), [StringComparison]::Ordinal) -or
            (Get-KakaoField $notice 'id') -cnotmatch '^[a-z0-9][a-z0-9-]{0,63}$') { return $draft }
        $noticeFrom = ConvertTo-KakaoTime (Get-KakaoField $notice 'valid_from')
        $noticeUntil = ConvertTo-KakaoTime (Get-KakaoField $notice 'valid_until')
        $ruleFrom = ConvertTo-KakaoTime $matchesForQuestion.valid_from
        $ruleUntil = ConvertTo-KakaoTime $matchesForQuestion.valid_until
        if ($noticeUntil -le $noticeFrom -or $Now -lt $noticeFrom -or $Now -ge $noticeUntil -or
            $ruleFrom -lt $noticeFrom -or $ruleUntil -gt $noticeUntil) { return $draft }

        # 유형마다 값을 따로 받고 정해진 문장으로 조립한다. 임의의 공지 문장을 그대로 승인하지 않는다.
        $answer = Get-KakaoField $matchesForQuestion 'answer'
        $expected = Get-KakaoAnswerLine $type $answer $Now
        if ($null -eq $expected -or -not [string]::Equals($expected, $quote, [StringComparison]::Ordinal)) { return $draft }
        if (-not [string]::Equals($sourceHash, (Get-KakaoFileHash $sourceFile), [StringComparison]::Ordinal) -or
            -not [string]::Equals($policyHash, (Get-KakaoFileHash $policyFile), [StringComparison]::Ordinal)) { return $draft }
        $draft.reason = 'eligible'
        $draft.text = $template.Replace('{공지원문}', $quote)
        $draft.evidence = [ordered]@{ rule_id = $RuleId; type = $type; notice_id = $notice.id; notice_file = $source; notice_line_number = $lineNumber; notice_line = $quote; notice_sha256 = $sourceHash; policy_sha256 = $policyHash; valid_until = $noticeUntil.ToString('o', $script:KakaoCulture) }
        return $draft
    } catch {
        if ($draft.reason -ne 'evidence_invalid') { $draft.reason = 'rules_invalid' }
        return $draft
    }
}
