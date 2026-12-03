param(
    [string]$Action = 'prep',
    [string]$WorkDir,
    [string]$Session,
    [string]$From,
    [string]$Kind,
    [string]$DropColumns,
    [string]$KeepColumns,
    [string]$OnSameName = 'ask',
    [string]$Manual,
    [string]$Tab,
    [string]$Cell,
    [string]$HeaderHas,
    [string]$Allow,
    [switch]$ReviewedOnly
)

$ErrorActionPreference = 'Stop'
$script:Utf8 = [Text.UTF8Encoding]::new($false, $true)
[Console]::OutputEncoding = $script:Utf8
$script:Ordinal = [StringComparison]::Ordinal
$script:PathComparison = $script:Ordinal
if ([IO.Path]::DirectorySeparatorChar -eq [char]92) {
    $script:PathComparison = [StringComparison]::OrdinalIgnoreCase
}
$script:Invariant = [Globalization.CultureInfo]::InvariantCulture
$script:Kinds = [string[]]@('기타', '설문', '소감문', '진행팀', '회의록')
$script:CoreColumns = [string[]]@(
    '이름', '성명', '성함', '실명', '연락처', '전화', '전화번호', '휴대전화', '휴대폰', '휴대전화번호',
    '핸드폰', '이메일', '이메일주소', '메일', '주소', '생년월일', '주민등록번호', '카톡아이디',
    '카카오톡아이디', '응답자', '담당자', '참석자', '작성자', '대표자', '신청자', '보호자',
    'name', 'email', 'emailaddress', 'phone'
)
$script:ColumnKeywords = @(
    '이름', '성명', '성함', '실명', '닉네임', '연락', '전화', '휴대', '핸드폰', '폰번호', '메일',
    '생년', '생일', '출생', '주민', '주소', '카톡', '카카오', '아이디', '계좌', '서명', '사번',
    '학번', '회원번호', '응답자', '담당자', '참석자', '작성자', '대표자', '신청자', '보호자'
)
$script:ExactRowLabels = $script:CoreColumns + $script:ColumnKeywords + @(
    ('미팅' + '참석자'), '회의참석자', '참석', '참석명단', '참석자명단', '참가자', '참가자명단',
    '휴대폰번호', '핸드폰번호', '연락처번호', '카카오톡', '카톡', '카톡id', '카카오톡id',
    'fullname', 'firstname', 'lastname', 'address', 'id', 'kakao'
)
# 이름 목록은 줄 전체가 이름 두 개와 선택적인 방 번호로 된 때만 센다.
# 공백만으로 이은 이름 두 개는 끝에 숫자와 '호'가 있어야 목록 줄이다.
$script:NamePair = [regex]'^\s*(\d+[.)]\s*)?[가-힣]{2,4}\s*[-–—/·,]\s*[가-힣]{2,4}(\s*[-–—/·,]?\s*\(?\d{1,4}\s*호?\)?)?\s*$'
$script:SpacedNamePair = [regex]'^\s*(\d+[.)]\s*)?[가-힣]{2,4}\s+[가-힣]{2,4}\s+\(?\d{1,4}\s*호\)?\s*$'
$script:NameHonorific = [regex]'(?<![가-힣])(?<name>[가-힣]{2,4})님'
$script:NameRoles = @('도움', '조장', '강사', '선생', '참가자', '팀장', '원장', '회원', '진행자', '명상전문가', '상담사', '부모', '보호자')
$script:NameListMask = '[이름 목록으로 보여 가림]'
$script:WatchKeywords = @('성별', '나이', '연령', '소속', '직업', '직장', '지역', '거주', '학년', '기수', '과정')
$script:MaskRules = @(
    @{ key = 'email'; label = '메일'; pattern = [regex]'[^\s@]+@[^\s@]+\.[^\s@]+'; text = '[메일 지움]' },
    @{ key = 'rrn'; label = '주민번호'; pattern = [regex]'\d{6}[- ]?[1-8]\d{6}'; text = '[주민번호 지움]' },
    @{ key = 'phone'; label = '연락처'; pattern = [regex]'(?:\+82|0)\d{1,2}[ .)-]*\d{3,4}[ .-]*\d{4}'; text = '[연락처 지움]' }
)
$script:SkipMessages = @{
    xlsx_not_supported = '엑셀 파일은 읽지 않습니다. 구글 시트는 탭마다 CSV로 내려받고, 엑셀에서는 「다른 이름으로 저장 → CSV UTF-8」을 골라 주세요.'
    unsupported_type = '이 파일은 읽지 못합니다. 글은 TXT, 표는 CSV로 저장해 주세요.'
    link_refused = '바로 가기나 연결된 폴더는 읽지 않습니다. 실제 파일을 주세요.'
    too_large = '파일이 10 MB를 넘습니다. 나눠서 저장해 주세요.'
    encoding_unknown = '글자를 읽지 못했습니다. UTF-8로 저장해 주세요.'
    csv_broken = '표의 따옴표가 맞지 않습니다. CSV로 다시 저장해 주세요.'
    no_header = '표에서 머리글을 찾지 못했습니다. 머리글을 확인해 주세요.'
    empty = '파일이 비어 있습니다. 내용이 있는 파일을 주세요.'
    reviewed_input_changed = '확인해 둔 파일이 없거나 내용이 달라졌습니다. 담당자가 확인한 사본을 다시 받아 주세요.'
}
$script:Failure = $null
$script:Conflicts = [Collections.Generic.List[object]]::new()
$script:Skipped = [Collections.Generic.List[object]]::new()
$script:Left = [Collections.Generic.List[object]]::new()
$script:StaffSkipped = [Collections.Generic.List[object]]::new()
$script:Supplied = $PSBoundParameters
$script:JsonDateKind = (Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')

function Stop-Feedback([string]$Code, [string]$Message) {
    $script:Failure = @{ code = $Code; message = $Message }
    throw [InvalidOperationException]::new($Code)
}

function Get-SortedStrings([string[]]$Values) {
    [Array]::Sort($Values, [StringComparer]::Ordinal)
    return ,$Values
}

function Get-FullFilePath([string]$Path) {
    $full = [IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path))
    if ($full.Length -gt [IO.Path]::GetPathRoot($full).Length) {
        return $full.TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
    }
    return $full
}

function Get-RelativeFilePath([string]$Path) {
    $prefix = $script:Root.TrimEnd([IO.Path]::DirectorySeparatorChar) + [IO.Path]::DirectorySeparatorChar
    if ($Path.StartsWith($prefix, $script:PathComparison)) {
        return $Path.Substring($prefix.Length).Replace([IO.Path]::DirectorySeparatorChar, [char]47)
    }
    return $null
}

function Test-LinkedPath([string]$Path) {
    # 검사 대상 자신과 모든 부모를 확인해 연결 폴더 아래의 파일도 건너뛴다.
    while ($Path) {
        try {
            if ([IO.File]::GetAttributes($Path) -band [IO.FileAttributes]::ReparsePoint) { return $true }
        } catch [IO.FileNotFoundException] {
        } catch [IO.DirectoryNotFoundException] {
        }
        $Path = [IO.Path]::GetDirectoryName($Path)
    }
    return $false
}

function Assert-LocalPath([string]$Path) {
    if (Test-LinkedPath $Path) { throw [IO.IOException]::new('linked_path') }
}

function Test-SafeName([string]$Value) {
    return (-not [string]::IsNullOrWhiteSpace($Value) -and
        $Value -cnotmatch '[\\/:*?"<>|\p{Cc}]|\A\.{1,2}\z|[. ]\z' -and
        $Value.ToUpperInvariant() -cnotmatch '\A(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|\z)')
}

function Test-IgnoredFile([string]$Name) {
    return ($Name.StartsWith('.', $script:Ordinal) -or $Name.StartsWith('~$', $script:Ordinal) -or
        $Name.Equals('desktop.ini', [StringComparison]::OrdinalIgnoreCase) -or
        $Name.Equals('Thumbs.db', [StringComparison]::OrdinalIgnoreCase))
}

function Get-Utf8Json($Data) {
    return ConvertTo-Json -InputObject $Data -Depth 16 -Compress
}

function Read-FeedbackJson([string]$Path) {
    Assert-LocalPath $Path
    if (-not [IO.File]::Exists($Path)) { return $null }
    $json = [IO.File]::ReadAllText($Path, $script:Utf8)
    if ($script:JsonDateKind) { return ConvertFrom-Json -InputObject $json -DateKind String }
    return ConvertFrom-Json -InputObject $json
}

function Read-FeedbackRegistry([string]$OriginalRoot) {
    $registry = Read-FeedbackJson ([IO.Path]::Combine($OriginalRoot, '_기록.json'))
    if ($ReviewedOnly -and $null -ne $registry -and
        -not [string]::Equals($registry.reviewed_scope, (Get-RelativeFilePath $OriginalRoot), $script:PathComparison)) {
        Stop-Feedback 'reviewed_record_invalid' '이 작업의 확인 기록과 맞지 않습니다. 담당자가 확인한 사본의 보관 위치를 확인해 주세요.'
    }
    return $registry
}

function Write-FeedbackFile([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text, $script:Utf8)
}

function Get-BytesHash([byte[]]$Bytes) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

function Get-FeedbackText([byte[]]$Bytes) {
    $encoding = 'utf-8'
    $decoder = $script:Utf8
    $offset = 0
    if ($Bytes.Length -ge 4 -and
        (($Bytes[0] -eq 255 -and $Bytes[1] -eq 254 -and $Bytes[2] -eq 0 -and $Bytes[3] -eq 0) -or
         ($Bytes[0] -eq 0 -and $Bytes[1] -eq 0 -and $Bytes[2] -eq 254 -and $Bytes[3] -eq 255))) {
        return @{ reason = 'encoding_unknown' }
    }
    if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 239 -and $Bytes[1] -eq 187 -and $Bytes[2] -eq 191) {
        $encoding = 'utf-8-bom'
        $offset = 3
    } elseif ($Bytes.Length -ge 2 -and (($Bytes[0] -eq 255 -and $Bytes[1] -eq 254) -or
                                       ($Bytes[0] -eq 254 -and $Bytes[1] -eq 255))) {
        $bigEndian = $Bytes[0] -eq 254
        $encoding = if ($bigEndian) { 'utf-16be' } else { 'utf-16le' }
        $decoder = [Text.UnicodeEncoding]::new($bigEndian, $false, $true)
        $offset = 2
    } elseif ($Bytes.Length -ge 4) {
        $evenZeros = 0
        $oddZeros = 0
        for ($index = 0; $index -lt [Math]::Min($Bytes.Length - 1, 4095); $index += 2) {
            if ($Bytes[$index] -eq 0) { $evenZeros++ }
            if ($Bytes[$index + 1] -eq 0) { $oddZeros++ }
        }
        if ([Math]::Max($evenZeros, $oddZeros) -ge 2 -and
            [Math]::Max($evenZeros, $oddZeros) -gt 2 * [Math]::Min($evenZeros, $oddZeros)) {
            $bigEndian = $evenZeros -gt $oddZeros
            $encoding = if ($bigEndian) { 'utf-16be' } else { 'utf-16le' }
            $decoder = [Text.UnicodeEncoding]::new($bigEndian, $false, $true)
        }
    }
    try {
        $text = $decoder.GetString($Bytes, $offset, $Bytes.Length - $offset)
    } catch [Text.DecoderFallbackException] {
        if ($encoding -ne 'utf-8') { return @{ reason = 'encoding_unknown' } }
        if ('System.Text.CodePagesEncodingProvider' -as [type]) {
            [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
        }
        $decoder = [Text.Encoding]::GetEncoding(949, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
        try { $text = $decoder.GetString($Bytes) }
        catch [Text.DecoderFallbackException] { return @{ reason = 'encoding_unknown' } }
        $encoding = 'cp949'
    }
    if ($text.IndexOf([char]0xFFFD) -ge 0) { return @{ reason = 'encoding_unknown' } }
    $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
    # 짝이 맞는 서로게이트는 한 글자로 검사한다. 이모지의 연결 문자와 태그는 남긴다.
    $text = [regex]::Replace($text, '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\p{Co}]|[\p{Cf}-[\u200C\u200D]]', '')
    $text = [regex]::Replace($text, '[\uD800-\uDBFF][\uDC00-\uDFFF]', {
        param($match)
        $codePoint = [char]::ConvertToUtf32($match.Value, 0)
        if ($codePoint -ge 0xE0020 -and $codePoint -le 0xE007F) { return $match.Value }
        $category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($match.Value, 0)
        if ($category -eq [Globalization.UnicodeCategory]::Format -or
            $category -eq [Globalization.UnicodeCategory]::PrivateUse) { return '' }
        return $match.Value
    })
    return @{ encoding = $encoding; text = $text.Normalize([Text.NormalizationForm]::FormC) }
}

function Get-FilledCells([string[]]$Cells) {
    $filled = 0
    foreach ($cell in $Cells) { if (-not [string]::IsNullOrWhiteSpace($cell)) { $filled++ } }
    return $filled
}

function Read-FeedbackTable([string]$Text, [char]$Delimiter, $FindHeader) {
    $separator = [regex]::Escape([string]$Delimiter)
    # \G는 이전 칸이 끝난 자리에서 시작한다. 인용 칸 안의 줄바꿈은 나눔표가 아니다.
    $token = [regex]::new(('\G(?:"(?<quoted>(?>(?:[^"]+|"")*))"|(?<plain>[^"\n{0}]*))(?<end>[\n{0}]|\z)' -f $separator))
    $rows = [Collections.Generic.List[object]]::new()
    $cells = [Collections.Generic.List[string]]::new()
    $position = 0
    $width = 0
    $header = -1
    $needle = if ($null -ne $FindHeader) { $FindHeader.Trim().Normalize([Text.NormalizationForm]::FormC) }
    $vertical = [string]::Equals($needle, '(세로)', $script:Ordinal)
    while ($true) {
        $match = $token.Match($Text, $position)
        if (-not $match.Success) { return @{ reason = 'csv_broken' } }
        if ($match.Groups['quoted'].Success) { $cells.Add($match.Groups['quoted'].Value.Replace('""', '"')) }
        else { $cells.Add($match.Groups['plain'].Value) }
        $position += $match.Length
        $end = $match.Groups['end'].Value
        if ($end.Equals([string]$Delimiter, $script:Ordinal)) { continue }

        $values = $cells.ToArray()
        $width = [Math]::Max($width, $values.Length)
        $filled = Get-FilledCells $values
        if (-not $vertical -and $header -lt 0) {
            if ($null -eq $FindHeader) {
                if ($filled -ge 2) { $header = $rows.Count }
            } else {
                foreach ($cell in $values) {
                    if ($cell.Trim().Equals($needle, $script:Ordinal)) { $header = $rows.Count; break }
                }
            }
        }
        $rows.Add(@{ cells = $values; filled = $filled })
        if ($position -ge $Text.Length) { break }
        $cells.Clear()
    }
    if (-not $vertical -and $header -lt 0 -and $null -eq $FindHeader -and $width -eq 1) { $header = 0 }
    if (-not $vertical -and $header -lt 0) { return @{ reason = 'no_header' } }
    return @{ rows = $rows; width = $width; header = $header; needle = $needle; vertical = $vertical }
}

function Read-FeedbackInput([string]$Path, $FindHeader, [switch]$ManualOnly, [string]$ExpectedHash) {
    if (Test-LinkedPath $Path) { return @{ reason = 'link_refused' } }
    $extension = [IO.Path]::GetExtension($Path).ToLowerInvariant()
    $isTable = [Array]::IndexOf(@('.csv', '.tsv'), $extension) -ge 0
    if ([Array]::IndexOf(@('.xlsx', '.xls', '.xlsm'), $extension) -ge 0) { return @{ reason = 'xlsx_not_supported' } }
    if ($ManualOnly -and -not $extension.Equals('.csv', $script:Ordinal)) { return @{ reason = 'unsupported_type' } }
    if (-not $isTable -and [Array]::IndexOf(@('.txt', '.md'), $extension) -lt 0) { return @{ reason = 'unsupported_type' } }

    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        if ($stream.Length -gt 10MB) { return @{ reason = 'too_large' } }
        $reader = [IO.BinaryReader]::new($stream)
        $bytes = $reader.ReadBytes([int]$stream.Length)
    } finally { $stream.Dispose() }

    $hash = Get-BytesHash $bytes
    if ($ExpectedHash -and -not $ExpectedHash.Equals($hash, $script:Ordinal)) {
        return @{ reason = 'reviewed_input_changed' }
    }
    $decoded = Get-FeedbackText $bytes
    if ($decoded.reason) { return $decoded }
    if ([string]::IsNullOrWhiteSpace($decoded.text)) { return @{ reason = 'empty' } }
    $data = @{
        bytes = $bytes; hash = $hash; encoding = $decoded.encoding; length = 0
    }
    if ($isTable) {
        $delimiter = if ($extension.Equals('.csv', $script:Ordinal)) { [char]44 } else { [char]9 }
        $data.table = Read-FeedbackTable $decoded.text $delimiter $FindHeader
        if ($data.table.reason) { return $data.table }
        $data.length = $data.table.rows.Count
    } else {
        $data.text = $decoded.text
        $data.lines = $decoded.text.Split([char]10)
        $data.length = $data.lines.Length
        if ($decoded.text.EndsWith("`n", $script:Ordinal)) { $data.length-- }
    }
    return $data
}

function ConvertTo-MatchedColumn([string]$Name) {
    return [regex]::Replace($Name.Normalize([Text.NormalizationForm]::FormC).ToLowerInvariant(), '[\s_()\.·:/-]', '')
}

function ConvertTo-ColumnName([string]$Name) {
    return [regex]::Replace($Name.Normalize([Text.NormalizationForm]::FormC), '[\r\n]+', ' ')
}

function Get-ColumnSettings($Previous) {
    $drop = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $keep = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($column in @($Previous.drop_columns) + @($DropColumns.Split('|'))) {
        if ($column) { [void]$drop.Add((ConvertTo-ColumnName $column)) }
    }
    $keepValues = $Previous.keep_columns
    if ($script:Supplied.ContainsKey('KeepColumns')) { $keepValues = $KeepColumns.Split('|') }
    foreach ($column in $keepValues) {
        if (-not $column) { continue }
        if ([Array]::IndexOf($script:CoreColumns, (ConvertTo-MatchedColumn $column)) -ge 0) {
            Stop-Feedback 'keep_refused' '이름이나 연락처처럼 개인정보가 담긴 열은 남길 수 없습니다.'
        }
        [void]$keep.Add((ConvertTo-ColumnName $column))
    }
    return [ordered]@{ drop_columns = Get-SortedStrings ([string[]]@($drop)); keep_columns = Get-SortedStrings ([string[]]@($keep)) }
}

function Get-DropReason([string]$Name, [string]$Label, [string]$Matched, $Settings) {
    if ([Array]::IndexOf($script:CoreColumns, $Matched) -ge 0) { return 'core' }
    if ([Array]::IndexOf($Settings.keep_columns, $Label) -ge 0) { return $null }
    if (-not $Name) { return 'no_header' }
    if ([Array]::IndexOf($Settings.drop_columns, $Name) -ge 0) { return 'org' }
    foreach ($word in $script:ColumnKeywords) {
        if ($Matched.IndexOf($word, $script:Ordinal) -ge 0) { return "keyword:$word" }
    }
    $words = [regex]::Replace($Name, '(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])|[_\-.]', ' ')
    $wordMatch = [regex]::Match($words.ToLowerInvariant(), '\b(name|phone|mail|email|address|id|kakao)\b')
    if ($wordMatch.Success) { return "word:$($wordMatch.Value)" }
    return $null
}

function Test-WatchColumn([string]$Name) {
    if ([Array]::IndexOf(@('조', '반', '소속조', '조번호'), $Name) -ge 0) { return $true }
    foreach ($word in $script:WatchKeywords) {
        if ($Name.IndexOf($word, $script:Ordinal) -ge 0) { return $true }
    }
    return $false
}

function Get-PrivateRowLabel([string[]]$Cells, [bool]$Broad) {
    for ($index = 0; $index -lt $Cells.Length; $index++) {
        $value = $Cells[$index].Trim()
        if (-not $value -or $value -cmatch '\A\d+\z') { continue }
        $inline = [regex]::Match($Cells[$index], '\A([^:：/／]+[:：/／])\s*\S')
        $label = if ($inline.Success) { $inline.Groups[1].Value } else { $value }
        $matched = ConvertTo-MatchedColumn $label.TrimEnd(':', '：', '/', '／')
        if ($matched -cin $script:ExactRowLabels -or
            ($Broad -and ($matched.Contains('참석') -or
                ($null -ne (Get-DropReason $label $label $matched @{ keep_columns = @(); drop_columns = @() }))))) {
            return @{ index = $index; prefix = $inline.Groups[1].Value }
        }
        # 머리글 있는 표의 본문에서 의견에 들어 있는 낱말은 이름표가 아니다.
        break
    }
}

function Test-NamePairLine([string]$Line) {
    return ($script:NamePair.IsMatch($Line) -or $script:SpacedNamePair.IsMatch($Line))
}

function Test-NameList([string]$Text) {
    $pairLines = 0
    foreach ($line in $Text.Split([char]10)) {
        if ((Test-NamePairLine $line)) { $pairLines++ }
        if ($pairLines -ge 2) { return $true }
    }
    return ((Get-NameHonorificCount $Text) -ge 3)
}

function Get-NameHonorificCount([string]$Text) {
    $names = 0
    foreach ($match in $script:NameHonorific.Matches($Text)) {
        if ($match.Groups['name'].Value -cin $script:NameRoles) { continue }
        $names++
    }
    return $names
}

function Get-ColumnLetter([int]$Index) {
    $name = ''
    for ($position = $Index + 1; $position -gt 0; $position = [int][Math]::Floor(($position - 1) / 26)) {
        $name = [string][char](65 + ($position - 1) % 26) + $name
    }
    return $name
}

function Hide-ContactText([string]$Text, $Counts) {
    foreach ($rule in $script:MaskRules) {
        $matchesFound = $rule.pattern.Matches($Text)
        if ($matchesFound.Count -eq 0) { continue }
        if ($null -ne $Counts) { $Counts[$rule.key] += $matchesFound.Count }
        $Text = $rule.pattern.Replace($Text, $rule.text)
    }
    return $Text
}

function Get-MaskSummary($Counts) {
    return "연락처 꼴 $($Counts.phone)곳, 메일 $($Counts.email)곳, 주민번호 $($Counts.rrn)곳, 이름표 $($Counts.label)줄, 서명 $($Counts.signature)줄, 세로 머리글 $($Counts.row_label)행, 이름 목록 $($Counts.name_list)곳"
}

function Format-FeedbackText($InputData, [bool]$IsEssay, $Counts) {
    $lines = $InputData.lines
    $nonempty = [Collections.Generic.List[int]]::new()
    if ($IsEssay) {
        for ($index = 0; $index -lt $lines.Length; $index++) {
            if (-not [string]::IsNullOrWhiteSpace($lines[$index])) { $nonempty.Add($index) }
        }
        for ($index = 0; $index -lt $nonempty.Count; $index++) {
            if ($index -ge 2 -and $index -lt $nonempty.Count - 2) { continue }
            $lineNumber = $nonempty[$index]
            $candidate = [regex]::Replace($lines[$lineNumber], '\A[\s\-–—()\[\]]+|[\s\p{P}–—]+\z', '')
            if ($candidate -cmatch '\A(?:\d+\s*조\s*)?[가-힣]{2,4}(?:\s*(?:드림|올림|씀))?\z') {
                $lines[$lineNumber] = '[이름 줄 지움]'
                $Counts.signature++
            }
        }
    }
    # 글 사본은 줄 수를 보존한다. 이름 목록 꼴인 줄의 값만 통째로 가린다.
    $pairLines = @($lines | Where-Object { Test-NamePairLine $_ }).Count
    $honorifics = Get-NameHonorificCount ($lines -join "`n")
    for ($index = 0; $index -lt $lines.Length; $index++) {
        if (($honorifics -ge 3 -and (Get-NameHonorificCount $lines[$index]) -gt 0) -or
            ($pairLines -ge 2 -and (Test-NamePairLine $lines[$index]))) {
            $lines[$index] = $script:NameListMask
            $Counts.name_list++
            continue
        }
        $label = [regex]::Match($lines[$index], '\A(\s*(?:이름|성명|성함|작성자|연락처|전화|휴대폰|이메일|메일|주소|카톡)\s*[:：])\s*\S')
        if ($label.Success) {
            $line = $label.Groups[1].Value + ' [지움]'
            $Counts.label++
        } else { $line = Hide-ContactText $lines[$index] $Counts }
        $lines[$index] = $line
    }
    return ($lines -join "`n")
}

function Get-ColumnStatistics($Metadata, [Collections.Generic.List[string]]$Values, [bool]$IsTime) {
    $Metadata.filled = $Values.Count
    if ($IsTime) {
        $Metadata.type = 'time'
        $Metadata.first = $null
        $Metadata.last = $null
        if ($Values.Count) {
            $Metadata.first = $Values[0]
            $Metadata.last = $Values[$Values.Count - 1]
        }
        return
    }

    $histogram = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)
    $choice = $Values.Count -gt 0
    $numeric = $choice
    $chars = 0L
    $min = [double]::PositiveInfinity
    $max = [double]::NegativeInfinity
    $mean = 0.0
    foreach ($value in $Values) {
        $chars += $value.Length
        if ($choice) {
            if ($histogram.ContainsKey($value)) { $histogram[$value]++ }
            else { $histogram.Add($value, 1) }
            $choice = $histogram.Count -le 12 -and $value.Length -le 40
        }
        if ($numeric) {
            $number = 0.0
            $numeric = [double]::TryParse($value, [Globalization.NumberStyles]::Float, $script:Invariant, [ref]$number) -and
                -not [double]::IsInfinity($number) -and -not [double]::IsNaN($number)
            if ($numeric) {
                $min = [Math]::Min($min, $number)
                $max = [Math]::Max($max, $number)
                $mean += $number / $Values.Count
            }
        }
    }
    if ($choice -and $Values.Count -ge 2 * $histogram.Count) {
        $Metadata.type = 'choice'
        $orderedValues = Get-SortedStrings ([string[]]@($histogram.Keys))
        $frequencies = [int[]]@($histogram.Values | Select-Object -Unique)
        [Array]::Sort($frequencies)
        [Array]::Reverse($frequencies)
        $Metadata.counts = @(foreach ($frequency in $frequencies) {
            foreach ($value in $orderedValues) {
                if ($histogram[$value] -eq $frequency) { [ordered]@{ value = $value; n = $frequency } }
            }
        })
    } elseif ($numeric) {
        $Metadata.type = 'number'
        $Metadata.min = $min
        $Metadata.max = $max
        $Metadata.mean = [Math]::Round([Math]::Max($min, [Math]::Min($mean, $max)), 2)
    } else {
        $Metadata.type = 'text'
        $Metadata.chars = $chars
    }
}

function Get-FeedbackColumns([string[]]$Header, [int]$Width, $Settings, $Drops, $StaffDrops, $NameLists, [int]$RowNumber) {
    $usedLabels = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    for ($index = 0; $index -lt $Width; $index++) {
        $letter = Get-ColumnLetter $index
        $rawName = if ($index -lt $Header.Length) { $Header[$index] } else { '' }
        $name = if ([string]::IsNullOrWhiteSpace($rawName)) { '' } else { ConvertTo-ColumnName $rawName }
        $key = if ($name) { $name } else { "열 $letter" }
        $matched = ConvertTo-MatchedColumn $name
        $why = Get-DropReason $name $key $matched $Settings
        if ($why) {
            $Drops["$letter/${why}"] = [ordered]@{ letter = $letter; why = $why }
            $StaffDrops["$letter/${rawName}"] = [ordered]@{ letter = $letter; name = $rawName }
            @{ letter = $letter; why = $why }
            continue
        }
        $safeName = if (Test-NameList $rawName) {
            $NameLists["$letter$RowNumber"] = $true
            $script:NameListMask
        } else { Hide-ContactText $key.Trim() $null }
        $label = $safeName
        $suffix = 2
        while (-not $usedLabels.Add($label)) { $label = "$safeName ($suffix)"; $suffix++ }
        $stats = [ordered]@{ letter = $letter; name = $label; type = $null }
        if ([Array]::IndexOf($Settings.keep_columns, $key) -ge 0) { $stats.kept_by_org = $true }
        @{
            letter = $letter; name = $name; label = $label; raw_name = $key.Trim()
            name_list = $safeName -ceq $script:NameListMask
            watch = Test-WatchColumn $matched
            time = $matched -cmatch '타임스탬프|timestamp|일시|제출시각'
            stats = $stats; values = [Collections.Generic.List[string]]::new(); filled = 0
        }
    }
}

function Test-SectionHeader($Header, $Row, [string]$Needle) {
    if ($Needle -and $Row.cells[0].Trim().Equals($Needle, $script:Ordinal)) { return $true }
    $matching = 0
    for ($index = 0; $index -lt [Math]::Min($Header.cells.Length, $Row.cells.Length); $index++) {
        $value = $Header.cells[$index].Trim()
        if ($value -and $value.Equals($Row.cells[$index].Trim(), $script:Ordinal)) { $matching++ }
    }
    # 빈 열을 분모에 넣지 않는다.
    return ($matching -gt 0 -and 2 * $matching -ge $Header.filled)
}

function Add-CopyCell($Body, [string]$Caption, [string]$Value, [string]$Address, $Spans) {
    [void]$Body.Append($Caption)
    $rendered = $Value.Replace("`n", "`n  ")
    if ($null -ne $Spans) { $Spans[$Address] = @($Body.Length, $rendered.Length) }
    [void]$Body.Append($rendered)
}

function Format-FeedbackTable($Table, $Metadata, $Settings, $StaffDrops, $CellIndex) {
    $vertical = $Table.vertical
    $header = if (-not $vertical) { $Table.rows[$Table.header] }
    $dropped = [ordered]@{}
    $watch = [ordered]@{}
    $nameLists = [ordered]@{}
    $sectionRows = [Collections.Generic.List[int]]::new()
    $counts = $Metadata.masked
    $firstColumns = @()
    if (-not $vertical) {
        $firstColumns = @(Get-FeedbackColumns $header.cells $Table.width $Settings $dropped $StaffDrops $nameLists ($Table.header + 1))
    }
    $columns = $firstColumns
    foreach ($column in $firstColumns) {
        if ($column.why) { continue }
        if ($column.watch) { $watch["$($column.letter)/$($column.label)"] = [ordered]@{ letter = $column.letter; name = $column.label } }
    }

    $body = [Text.StringBuilder]::new()
    $spans = if ($null -ne $CellIndex) { $CellIndex.spans }
    $records = 0
    $empty = 0
    for ($row = 0; $row -lt $Table.rows.Count; $row++) {
        if ($row -eq $Table.header) { continue }
        $data = $Table.rows[$row]
        if ($data.filled -eq 0) { $empty++; continue }
        $aboveHeader = -not $vertical -and $row -lt $Table.header
        $isSection = -not $vertical -and -not $aboveHeader -and (Test-SectionHeader $header $data $Table.needle)
        $rowNumber = $row + 1
        $suffix = ''
        if ($aboveHeader) {
            $suffix = if ($row -eq $Table.header - 1 -and $data.filled -eq 1) { ' (머리글 위, 구역 제목 후보)' } else { ' (머리글 위)' }
        } elseif ($isSection) {
            $sectionRows.Add($rowNumber)
            $suffix = ' (구역 머리글)'
            $header = $data
            $columns = @(Get-FeedbackColumns $header.cells $Table.width $Settings $dropped $StaffDrops $nameLists $rowNumber)
            foreach ($column in $columns) {
                if ($column.watch) { $watch["$($column.letter)/$($column.label)"] = [ordered]@{ letter = $column.letter; name = $column.label } }
            }
        } elseif (-not $vertical -and $data.filled -eq 1) { $suffix = ' (칸 하나)' }
        if (-not $aboveHeader -and -not $isSection) { $records++ }
        $rowLabel = if (-not $isSection) { Get-PrivateRowLabel $data.cells ($vertical -or $aboveHeader) }
        $maskedRow = $false
        [void]$body.Append("`n## ${rowNumber}행$suffix`n")
        $joined = $false
        for ($index = 0; $index -lt $data.cells.Length; $index++) {
            $cell = $data.cells[$index]
            if ([string]::IsNullOrWhiteSpace($cell)) { continue }
            $letter = Get-ColumnLetter $index
            $address = "$letter$rowNumber"
            $caption = "- [$letter] "
            $column = $null
            $firstColumn = $null
            if (-not $vertical) {
                $column = $columns[$index]
                $firstColumn = $firstColumns[$index]
            }
            if ($column.why) {
                if (-not $aboveHeader -and -not $isSection -and $firstColumn.why -eq 'no_header' -and $column.why -eq 'no_header') {
                    $firstColumn.filled++
                }
                if ($aboveHeader -or $isSection -or $null -ne $CellIndex) {
                    Add-CopyCell $body $caption '[지움]' $address $spans
                    [void]$body.Append("`n")
                }
                continue
            }
            if (Test-NameList $cell) {
                $value = $script:NameListMask
                $nameLists[$address] = $true
            } elseif ($rowLabel -and $index -gt $rowLabel.index) {
                $value = '[지움]'
                $maskedRow = $true
            } elseif ($rowLabel -and $index -eq $rowLabel.index -and $rowLabel.prefix) {
                $value = (Hide-ContactText $rowLabel.prefix $counts) + ' [지움]'
                $maskedRow = $true
            } else { $value = Hide-ContactText $cell $counts }
            if (-not $vertical -and -not $aboveHeader -and -not $isSection) {
                if (-not $firstColumn.why -and $column.name.Equals($firstColumn.name, $script:Ordinal)) {
                    $firstColumn.values.Add($value)
                }
                $caption += "$($column.label): "
            }
            if ($vertical -and $index -eq 0 -and $data.cells.Length -gt 1 -and
                -not [string]::IsNullOrWhiteSpace($data.cells[1])) {
                Add-CopyCell $body $caption $value $address $spans
                $joined = $true
                continue
            }
            if ($joined -and $index -eq 1) { $caption = ': '; $joined = $false }
            Add-CopyCell $body $caption $value $address $spans
            [void]$body.Append("`n")
        }
        if ($maskedRow) { $counts.row_label++ }
    }
    $Metadata.rows = $Table.rows.Count
    $Metadata.records = $records
    $Metadata.empty_rows = $empty
    $Metadata.header_row = if (-not $vertical) { $Table.header + 1 }
    $Metadata.section_rows = $sectionRows.ToArray()
    $Metadata.columns = @(foreach ($column in $firstColumns) {
        if ($column.why -eq 'no_header') { [ordered]@{ letter = $column.letter; filled = $column.filled } }
        elseif (-not $column.why) {
            if (($column.values.Count -or $column.watch) -and -not $column.name_list) {
                [void](Hide-ContactText $column.raw_name $counts)
            }
            Get-ColumnStatistics $column.stats $column.values $column.time
            $column.stats
        }
    })
    $Metadata.dropped = @($dropped.Values)
    $Metadata.watch = @($watch.Values)
    $Metadata.name_list_cells = @($nameLists.Keys)
    $counts.name_list = $nameLists.Count

    $dropLabels = @($dropped.Values | ForEach-Object { "[$($_.letter)] $($_.why)" }) -join ' · '
    if (-not $dropLabels) { $dropLabels = '없음' }
    $headerNote = if ($vertical) { '세로 표(머리글 없음)' } else { "머리글이 $($Metadata.header_row)행" }
    $lines = @(
        "# $($Metadata.name) — 정리용 사본"
        "- 종류: $($Metadata.kind)"
        "- 행 번호는 원래 파일·시트의 행 번호입니다($headerNote). 빈 칸은 적지 않았습니다."
        "- 지운 열: $dropLabels · 칸 안에서 가린 것: $(Get-MaskSummary $counts)"
    )
    if ($watch.Count) {
        $watchLabels = @($watch.Values | ForEach-Object { "[$($_.letter)] $($_.name)" }) -join ' · '
        $lines += "- 짐작될 수 있는 열(인용과 함께 쓰지 않음): $watchLabels"
    }
    $prefix = ($lines -join "`n") + "`n"
    if ($null -ne $CellIndex) { $CellIndex.body_offset = $prefix.Length }
    return ($prefix + $body.ToString())
}

function New-FeedbackCopy($Entry, $InputData, $Settings, [string]$CopyPath) {
    $type = if ($InputData.table) { 'table' } else { 'text' }
    $isEssay = $Entry.kind.Equals('소감문', $script:Ordinal)
    $metadata = [ordered]@{
        name = $Entry.name; kind = $Entry.kind; type = $type
        copy = Get-RelativeFilePath $CopyPath
        sha256 = $InputData.hash; encoding = $InputData.encoding
        masked = [ordered]@{ phone = 0; email = 0; rrn = 0; label = 0; signature = 0; row_label = 0; name_list = 0 }
        name_list_cells = @()
    }
    $staffDrops = [ordered]@{}
    $cellIndex = if ($Entry.kind -ceq '매뉴얼') { @{ spans = [ordered]@{}; body_offset = 0 } }
    if ($InputData.table) {
        $body = Format-FeedbackTable $InputData.table $metadata $Settings $staffDrops $cellIndex
    } else {
        $body = Format-FeedbackText $InputData $isEssay $metadata.masked
        $metadata.lines = $InputData.length
    }
    $metadata.copy_chars = $body.Length
    $metadata.copy_sha256 = Get-BytesHash ($script:Utf8.GetBytes($body))
    return @{ metadata = $metadata; text = $body; staff_drops = @($staffDrops.Values); cell_index = $cellIndex }
}

function Add-Skipped([string]$Source, [string]$Reason) {
    $message = $script:SkipMessages[$Reason]
    $label = "파일 $($script:Skipped.Count + 1)"
    $script:StaffSkipped.Add(@{ source = $Source; label = $label; message = $message })
    $script:Skipped.Add([ordered]@{ source = $label; reason = $Reason; message = $message })
}

function Assert-ReviewedSource([string]$Path) {
    # 다른 업무 폴더를 가리킬 때도 프로그램의 보관 자리에서 직접 받지 않는다.
    $normalized = $Path.Replace([IO.Path]::DirectorySeparatorChar, [char]47).Normalize([Text.NormalizationForm]::FormC)
    $stored = '/지식/(?:행사/[^/]+/피드백|매뉴얼/[^/]+)/(?:원본|정리용|확인자료)(?:/|\z)'
    $index = '/지식/(?:행사/[^/]+/피드백|매뉴얼/[^/]+)/(?:자료목록\.(?:md|json)|읽은때\.json)\z'
    if ($normalized -match $stored -or $normalized -match $index) {
        Stop-Feedback 'reviewed_source_required' '보관된 원본이나 정리용 파일은 다시 받지 않습니다. 담당자가 확인한 별도 사본을 알려 주세요.'
    }
    if ([IO.Directory]::Exists($Path)) {
        Stop-Feedback 'reviewed_file_required' '담당자가 확인한 파일의 경로를 하나씩 알려 주세요.'
    }
}

function Assert-IncomingFolders {
    if (-not $From) { return }
    $profile = [Environment]::GetFolderPath('UserProfile')
    $broadPaths = @($profile, [Environment]::GetFolderPath('MyDocuments'), [Environment]::GetFolderPath('DesktopDirectory'))
    if ($profile) {
        $broadPaths += @('Downloads', 'Desktop', 'Documents' | ForEach-Object { [IO.Path]::Combine($profile, $_) })
    }
    if ([IO.Path]::DirectorySeparatorChar -eq [char]92) {
        $shellFolders = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
        $downloads = (Get-ItemProperty -LiteralPath $shellFolders -ErrorAction SilentlyContinue).'{374DE290-123F-4565-9164-39C4925E467B}'
        if ($downloads) { $broadPaths += [Environment]::ExpandEnvironmentVariables($downloads) }
    }
    foreach ($location in $From.Split('|')) {
        if (-not $location) { continue }
        $full = Get-FullFilePath $location
        if (-not [IO.Directory]::Exists($full) -or $script:Root.Equals($full, $script:PathComparison) -or
            $null -ne (Get-RelativeFilePath $full)) { continue }
        foreach ($broad in $broadPaths) {
            if ($broad -and $full.Equals((Get-FullFilePath $broad), [StringComparison]::OrdinalIgnoreCase)) {
                Stop-Feedback 'folder_too_broad' '이 폴더에는 다른 파일도 있어 통째로 받지 않습니다. 파일을 하나씩 알려 주시거나 이번 자료만 든 폴더를 만들어 주세요.'
            }
        }
    }
}

function Get-IncomingPaths([string]$DefaultFolder) {
    $items = [Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::Ordinal)
    $locations = @()
    if ($From) { $locations = @($From.Split('|') | Where-Object { $_ }) }
    elseif ($DefaultFolder -and -not $ReviewedOnly) { $locations = @($DefaultFolder) }
    foreach ($location in $locations) {
        $full = Get-FullFilePath $location
        if ($ReviewedOnly) { Assert-ReviewedSource $full }
        if (Test-LinkedPath $full) { $paths = @($full) }
        elseif ([IO.Directory]::Exists($full)) { $paths = [IO.Directory]::GetFileSystemEntries($full) }
        elseif ([IO.File]::Exists($full)) { $paths = @($full) }
        elseif (-not $From) { continue }
        else { Stop-Feedback 'from_missing' '알려 주신 파일이나 폴더가 없습니다. 받은 파일의 위치를 확인해 주세요.' }
        foreach ($path in $paths) {
            $leaf = [IO.Path]::GetFileName($path)
            if (Test-IgnoredFile $leaf) { continue }
            if ([IO.Directory]::Exists($path) -and -not (Test-LinkedPath $path)) { continue }
            if ($DefaultFolder -and $DefaultFolder.Equals([IO.Path]::GetDirectoryName($path), $script:PathComparison) -and
                [Array]::IndexOf(@('자료목록.md', '자료목록.json'), $leaf) -ge 0) { continue }
            $key = $leaf + [char]0 + $path
            $items[$key] = @{ path = $path; source = $leaf }
            if ($items.Count -gt 300) { Stop-Feedback 'too_many_files' '파일은 한 번에 300개까지 정리할 수 있습니다. 나누어 주세요.' }
        }
    }
    return ,@($items.Values)
}

function Get-OriginalInventory([string]$OriginalRoot) {
    $paths = [Collections.Generic.List[string]]::new()
    $unexpected = $false
    Assert-LocalPath $OriginalRoot
    if ([IO.Directory]::Exists($OriginalRoot)) {
        foreach ($path in [IO.Directory]::GetFileSystemEntries($OriginalRoot)) {
            $leaf = [IO.Path]::GetFileName($path)
            if ((Test-IgnoredFile $leaf) -or [Array]::IndexOf(@('_기록.json', '_이전', '_작업중.lock', '_작업중.json'), $leaf) -ge 0) { continue }
            if ([Array]::IndexOf($script:Kinds, $leaf) -lt 0 -or (Test-LinkedPath $path) -or -not [IO.Directory]::Exists($path)) {
                $unexpected = $true
                continue
            }
            foreach ($file in [IO.Directory]::GetFileSystemEntries($path)) {
                if (Test-IgnoredFile ([IO.Path]::GetFileName($file))) { continue }
                $paths.Add($file)
            }
        }
    }
    return @{ paths = Get-SortedStrings ($paths.ToArray()); unexpected = $unexpected }
}

function Get-OriginalEntries($Inventory, $Registry, $NextNumbers) {
    $entries = [Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::Ordinal)
    $headers = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($item in $Registry.files) { $headers[$item.name] = $item.header_has }
    foreach ($path in $Inventory.paths) {
        $kindName = [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($path))
        $leaf = [IO.Path]::GetFileName($path)
        $parts = [regex]::Match($leaf, '\A(?<name>.+?)__(?<source>.+)\z', [Text.RegularExpressions.RegexOptions]::Singleline)
        $name = $parts.Groups['name'].Value
        $pattern = '\A' + [regex]::Escape($kindName)
        if ($kindName.Equals('소감문', $script:Ordinal)) { $pattern += '-(?<number>[0-9]{2,})\z' }
        else { $pattern += '(?:-(?<number>[0-9]+))?\z' }
        $numberPart = [regex]::Match($name, $pattern)
        if (-not $parts.Success -or -not $numberPart.Success) {
            # 종류 폴더에 직접 넣은 파일도 다음 prep의 새 자료로 받아들인다.
            continue
        }
        $number = 1
        if ($numberPart.Groups['number'].Success) { $number = [int]$numberPart.Groups['number'].Value }
        $NextNumbers[$kindName] = [Math]::Max($NextNumbers[$kindName], $number + 1)
        $entry = @{
            name = $name; kind = $kindName; source = $parts.Groups['source'].Value
            path = $path; header_has = $headers[$name]; number = $number; hash = $null; managed = $true
        }
        if ((Test-AllowedKind $kindName) -and -not (Test-LinkedPath $path) -and
            [IO.File]::Exists($path) -and [IO.FileInfo]::new($path).Length -le 10MB) {
            $entry.hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
        }
        $entries.Add($name, $entry)
    }
    return ,$entries
}

function Test-ReviewedOriginal([string]$Path, [string]$ExpectedHash) {
    if ($ExpectedHash -cnotmatch '\A[0-9a-f]{64}\z' -or (Test-LinkedPath $Path) -or
        -not [IO.File]::Exists($Path) -or [IO.FileInfo]::new($Path).Length -gt 10MB) { return $false }
    $hash = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    return $ExpectedHash.Equals($hash, [StringComparison]::OrdinalIgnoreCase)
}

function Get-ReviewedFeedbackEntries($Registry, [string]$OriginalRoot) {
    $entries = [Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($item in $Registry.files) {
        if ($item.reviewed_sha256 -cnotmatch '\A[0-9a-f]{64}\z' -or
            [Array]::IndexOf($script:Kinds, $item.kind) -lt 0 -or
            -not (Test-SafeName $item.name) -or -not (Test-SafeName $item.source)) { continue }
        $leaf = $item.name + '__' + $item.source
        $path = [IO.Path]::Combine($OriginalRoot, $item.kind, $leaf)
        $hash = $null
        if ((Test-AllowedKind $item.kind) -and (Test-ReviewedOriginal $path $item.reviewed_sha256)) {
            $hash = $item.reviewed_sha256
        }
        $entries.Add($item.name, @{
            name = $item.name; kind = $item.kind; source = $item.source; number = $item.number
            path = $path; header_has = $item.header_has; hash = $hash; managed = $true
            reviewed_sha256 = $item.reviewed_sha256
        })
    }
    return ,$entries
}

function Get-PrepPlan($Incoming, $Entries, $NextNumbers, [string]$OriginalRoot) {
    $changes = [Collections.Generic.List[object]]::new()
    $added = [Collections.Generic.List[object]]::new()
    $activeHashes = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $sameNames = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($entry in $Entries.Values) {
        if ($entry.hash -and -not $activeHashes.ContainsKey($entry.hash)) { $activeHashes.Add($entry.hash, $entry) }
        $key = $entry.kind + [char]0 + $entry.source
        if (-not $sameNames.ContainsKey($key) -or $sameNames[$key].number -lt $entry.number) { $sameNames[$key] = $entry }
    }
    foreach ($file in $Incoming) {
        $data = Read-FeedbackInput $file.path $file.header_has
        if ($data.reason) { Add-Skipped $file.source $data.reason; continue }
        if ($activeHashes.ContainsKey($data.hash)) {
            $duplicate = $activeHashes[$data.hash]
            $result = 'duplicate'
            if ($data.table -and $script:Supplied.ContainsKey('HeaderHas') -and
                -not [string]::Equals($duplicate.header_has, $file.header_has, $script:Ordinal)) {
                $duplicate.header_has = $file.header_has
                $result = 'header_updated'
            }
            $added.Add([ordered]@{ name = $duplicate.name; kind = $duplicate.kind; result = $result })
            continue
        }
        $key = $file.kind + [char]0 + $file.source
        $old = $sameNames[$key]
        if ($old -and $OnSameName.Equals('ask', $script:Ordinal)) {
            $oldLength = $old.length
            if ($old.managed) {
                if ($ReviewedOnly) { $oldLength = (Get-VerifiedInput $old).length }
                else { $oldLength = (Read-FeedbackInput $old.path $old.header_has).length }
            }
            $script:Conflicts.Add([ordered]@{
                name = $old.name; old_rows = $oldLength; new_rows = $data.length
            })
            continue
        }
        $result = if ($file.move) { 'moved' } else { 'copied' }
        $archive = $null
        if ($old -and $OnSameName.Equals('replace', $script:Ordinal)) {
            $name = $old.name
            $number = $old.number
            $archive = $old.destination
            if ($old.managed -and (-not $ReviewedOnly -or (Test-FeedbackItem $old.path))) { $archive = $old.path }
            if ($old.hash) { [void]$activeHashes.Remove($old.hash) }
            $result = 'replaced'
        } else {
            $number = $NextNumbers[$file.kind]
            $NextNumbers[$file.kind]++
            $name = $file.kind
            if ($file.kind.Equals('소감문', $script:Ordinal)) { $name += '-' + $number.ToString('00', $script:Invariant) }
            elseif ($number -gt 1) { $name += '-' + $number.ToString($script:Invariant) }
            if ($old) { $result = 'kept_both' }
        }
        $leaf = $name + '__' + $file.source
        if (-not (Test-SafeName $leaf)) { Add-Skipped $file.source 'unsupported_type'; continue }
        $destination = [IO.Path]::Combine($OriginalRoot, $file.kind, $leaf)
        $file.name = $name
        $file.number = $number
        $file.hash = $data.hash
        $file.length = $data.length
        $file.destination = $destination
        $file.archive = $archive
        $Entries[$name] = $file
        $activeHashes[$file.hash] = $file
        $sameNames[$key] = $file
        $changes.Add($file)
        $added.Add([ordered]@{ name = $name; kind = $file.kind; result = $result })
    }
    if ($script:Conflicts.Count) {
        Stop-Feedback 'same_name_changed' '같은 이름의 다른 파일이 있습니다. 새 파일로 바꿀지 따로 둘지 정해 주세요.'
    }
    return @{ changes = $changes; added = $added.ToArray() }
}

function Add-FeedbackDirectory([string]$Path) {
    if ([IO.Directory]::Exists($Path)) { return }
    $parent = [IO.Path]::GetDirectoryName($Path)
    Add-FeedbackDirectory $parent
    $script:NewDirectories.Add($Path)
    if ($script:JournalActive) { Save-FeedbackJournal }
    [void][IO.Directory]::CreateDirectory($Path)
}

function Open-FeedbackLock([string]$Path) {
    Assert-LocalPath $Path
    try {
        if (-not [IO.File]::Exists($Path)) {
            try {
                return [IO.FileStream]::new($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite,
                    [IO.FileShare]::None, 4096, [IO.FileOptions]::DeleteOnClose)
            } catch [IO.IOException] {
                # 다른 실행이 방금 잠금 파일을 만들었으면 아래에서 독점 열기를 시도한다.
                if (-not [IO.File]::Exists($Path)) { throw }
            }
        }
        return [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    } catch [IO.IOException] {
        if (($_.Exception.GetBaseException().HResult -band 0xFFFF) -in @(11, 32, 33, 35)) {
            Stop-Feedback 'busy' '다른 정리가 진행 중입니다. 잠시 뒤 다시 해 주세요.'
        }
        throw
    }
}

function Test-FeedbackItem([string]$Path) {
    return ([IO.File]::Exists($Path) -or [IO.Directory]::Exists($Path))
}

function Save-FeedbackJournal {
    $temporary = [IO.Path]::Combine($script:Stage, 'undo-next.json')
    $record = @{ stage = $script:Stage; undo = $script:Undo.ToArray(); directories = $script:NewDirectories.ToArray() }
    $bytes = $script:Utf8.GetBytes((Get-Utf8Json $record))
    $stream = [IO.File]::Open($temporary, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush($true)
    } finally { $stream.Dispose() }
    if ([IO.File]::Exists($script:JournalPath)) { [IO.File]::Replace($temporary, $script:JournalPath, [NullString]::Value) }
    else { [IO.File]::Move($temporary, $script:JournalPath) }
}

function Complete-FeedbackJournal {
    [IO.File]::Delete($script:JournalPath)
    $script:JournalActive = $false
    $script:Undo.Clear()
}

function Move-FeedbackItem([string]$Old, [string]$New, [switch]$Directory) {
    Assert-LocalPath $Old
    Assert-LocalPath $New
    if (-not (Test-FeedbackItem $Old) -or (Test-FeedbackItem $New)) { throw [IO.IOException]::new('move_unavailable') }
    $script:Undo.Add(@{ old = $Old; new = $New; directory = [bool]$Directory })
    Save-FeedbackJournal
    if ($Directory) { [IO.Directory]::Move($Old, $New) }
    else { [IO.File]::Move($Old, $New) }
}

function Remove-EmptyFeedbackDirectories($Directories) {
    for ($index = $Directories.Count - 1; $index -ge 0; $index--) {
        try {
            if (-not (Test-LinkedPath $Directories[$index])) { [IO.Directory]::Delete($Directories[$index], $false) }
        } catch [IO.IOException] { } # 저장된 결과가 있는 폴더는 그대로 둔다.
        catch [UnauthorizedAccessException] { }
    }
}

function Restore-FeedbackItems {
    while ($script:Undo.Count) {
        $index = $script:Undo.Count - 1
        $step = $script:Undo[$index]
        Assert-LocalPath $step.new
        Assert-LocalPath $step.old
        $atOld = Test-FeedbackItem $step.old
        $atNew = Test-FeedbackItem $step.new
        if ($atOld -eq $atNew) { throw [IO.IOException]::new('rollback_unavailable') }
        if ($atNew) {
            if ($step.directory) { [IO.Directory]::Move($step.new, $step.old) }
            else { [IO.File]::Move($step.new, $step.old) }
        }
        $script:Undo.RemoveAt($index)
        Save-FeedbackJournal
    }
    Complete-FeedbackJournal
}

function Restore-InterruptedFeedback([string]$Target, [string]$OriginalRoot) {
    $record = Read-FeedbackJson $script:JournalPath
    $targetPrefix = $Target + [IO.Path]::DirectorySeparatorChar
    if ($null -ne $record) {
        if ([IO.Path]::GetFileName($record.stage) -cnotmatch '\A\.feedback-[0-9a-f]{32}\z' -or
            -not $OriginalRoot.Equals([IO.Path]::GetDirectoryName($record.stage), $script:PathComparison)) {
            throw [IO.IOException]::new('invalid_stage')
        }
        Assert-LocalPath $record.stage
        foreach ($step in $record.undo) {
            foreach ($path in @($step.old, $step.new)) {
                if (-not $path.StartsWith($targetPrefix, $script:PathComparison) -or
                    -not $path.Equals((Get-FullFilePath $path), $script:PathComparison)) {
                    throw [IO.IOException]::new('invalid_move')
                }
            }
        }
        $script:Stage = $record.stage
        foreach ($step in $record.undo) { $script:Undo.Add($step) }
        foreach ($path in $record.directories) {
            if ($path.StartsWith($targetPrefix, $script:PathComparison) -and
                $path.Equals((Get-FullFilePath $path), $script:PathComparison)) { $script:NewDirectories.Add($path) }
        }
        Restore-FeedbackItems
        Remove-EmptyFeedbackDirectories $script:NewDirectories
        $script:NewDirectories.Clear()
        $script:Stage = $null
    }
    # 기록 저장 전이나 작업 확정 직후에 멈춰도 남은 임시 폴더를 정리한다.
    foreach ($path in [IO.Directory]::GetDirectories($OriginalRoot, '.feedback-*')) {
        if ([IO.Path]::GetFileName($path) -cmatch '\A\.feedback-[0-9a-f]{32}\z' -and -not (Test-LinkedPath $path)) {
            [IO.Directory]::Delete($path, $true)
        }
    }
}

function Publish-FeedbackItem([string]$Staged, [string]$Destination, [switch]$Directory) {
    Assert-LocalPath $Destination
    $backup = [IO.Path]::Combine($script:Stage, 'backup-' + $script:Undo.Count)
    if ($Directory -and [IO.Directory]::Exists($Destination)) { Move-FeedbackItem $Destination $backup -Directory }
    elseif (-not $Directory -and [IO.File]::Exists($Destination)) { Move-FeedbackItem $Destination $backup }
    Move-FeedbackItem $Staged $Destination -Directory:$Directory
}

function Test-SameFeedbackFile([string]$Staged, [string]$Published) {
    Assert-LocalPath $Published
    if (-not [IO.File]::Exists($Published)) { return $false }
    $oldHash = (Get-FileHash -LiteralPath $Published -Algorithm SHA256).Hash
    $newHash = (Get-FileHash -LiteralPath $Staged -Algorithm SHA256).Hash
    return $oldHash.Equals($newHash, $script:Ordinal)
}

function Get-UnchangedListTime([string]$FeedbackRoot, [string]$RegistryPath, [string]$CopyStage) {
    $jsonPath = [IO.Path]::Combine($FeedbackRoot, '자료목록.json')
    Assert-LocalPath $jsonPath
    if (-not [IO.File]::Exists($jsonPath)) { return $null }
    $oldJson = [IO.File]::ReadAllText($jsonPath, $script:Utf8)
    $newJson = [IO.File]::ReadAllText([IO.Path]::Combine($script:Stage, '자료목록.json'), $script:Utf8)
    $timestamp = [regex]'"made_at":"([^"]+)"'
    $oldTime = $timestamp.Match($oldJson)
    if (-not $oldTime.Success -or -not $timestamp.Replace($oldJson, '', 1).Equals($timestamp.Replace($newJson, '', 1), $script:Ordinal)) {
        return $null
    }
    if (-not (Test-SameFeedbackFile ([IO.Path]::Combine($script:Stage, '_기록.json')) $RegistryPath) -or
        -not (Test-SameFeedbackFile ([IO.Path]::Combine($script:Stage, '자료목록.md')) ([IO.Path]::Combine($FeedbackRoot, '자료목록.md')))) {
        return $null
    }
    $copyRoot = [IO.Path]::Combine($FeedbackRoot, '정리용')
    Assert-LocalPath $copyRoot
    if (-not [IO.Directory]::Exists($copyRoot)) { return $null }
    $staged = [IO.Directory]::GetFiles($CopyStage)
    if ([IO.Directory]::GetFileSystemEntries($copyRoot).Length -ne $staged.Length) { return $null }
    foreach ($file in $staged) {
        if (-not (Test-SameFeedbackFile $file ([IO.Path]::Combine($copyRoot, [IO.Path]::GetFileName($file))))) { return $null }
    }
    return $oldTime.Groups[1].Value
}

function Get-VerifiedInput($Entry, [switch]$ManualOnly) {
    $expectedHash = $null
    if ($ReviewedOnly -and ($Entry.managed -or $Entry.old)) {
        if (-not [IO.File]::Exists($Entry.path)) { return @{ reason = 'reviewed_input_changed' } }
        return Read-FeedbackInput $Entry.path $Entry.header_has -ManualOnly:$ManualOnly -ExpectedHash $Entry.reviewed_sha256
    }
    if ($ReviewedOnly) { $expectedHash = $Entry.hash }
    $inputData = Read-FeedbackInput $Entry.path $Entry.header_has -ManualOnly:$ManualOnly -ExpectedHash $expectedHash
    if ($Entry.hash -and ($inputData.reason -or -not $Entry.hash.Equals($inputData.hash, $script:Ordinal))) {
        throw [IO.IOException]::new('changed_input')
    }
    return $inputData
}

function Save-PendingOriginals($Changes, [string]$OriginalRoot, [switch]$ManualOnly) {
    $pending = [Collections.Generic.List[object]]::new()
    foreach ($change in $Changes) {
        $filePath = $change.path
        if (-not $change.move) {
            $data = Get-VerifiedInput $change -ManualOnly:$ManualOnly
            $filePath = [IO.Path]::Combine($script:Stage, 'input-' + $pending.Count)
            [IO.File]::WriteAllBytes($filePath, $data.bytes)
        }
        $pending.Add(@{ file = $filePath; change = $change })
    }

    # 원본 변경과 사본 교체는 같은 되돌리기 기록에 남긴다.
    $archiveTime = [DateTime]::Now
    foreach ($item in $pending) {
        $change = $item.change
        if ($change.archive) {
            $archiveRoot = [IO.Path]::Combine($OriginalRoot, '_이전')
            do {
                $archiveDir = [IO.Path]::Combine($archiveRoot, $archiveTime.ToString('yyyyMMdd-HHmmss', $script:Invariant))
                $archiveTime = $archiveTime.AddSeconds(1)
            } while ([IO.Directory]::Exists($archiveDir))
            if (-not $ManualOnly) { $archiveDir = [IO.Path]::Combine($archiveDir, $change.kind) }
            Assert-LocalPath $archiveDir
            Add-FeedbackDirectory $archiveDir
            Move-FeedbackItem $change.archive ([IO.Path]::Combine($archiveDir, [IO.Path]::GetFileName($change.archive)))
        }
        if ($change.move) {
            Assert-LocalPath $item.file
            $hash = (Get-FileHash -LiteralPath $item.file -Algorithm SHA256).Hash.ToLowerInvariant()
            if (-not $change.hash.Equals($hash, $script:Ordinal)) { throw [IO.IOException]::new('changed_input') }
        }
        $targetParent = [IO.Path]::GetDirectoryName($change.destination)
        Assert-LocalPath $targetParent
        Add-FeedbackDirectory $targetParent
        Move-FeedbackItem $item.file $change.destination
    }
}

function Get-MdTableCell([string]$Value) {
    return $Value.Replace('|', '\|').Replace("`n", ' ').Replace("`r", ' ')
}

function Format-FeedbackList($Files, $StaffFiles, $Skipped) {
    $lines = [Collections.Generic.List[string]]::new()
    $lines.AddRange([string[]]@(
        '# 피드백 자료 목록', '', '| 자료 이름 | 종류 | 원래 파일 | 읽은 양 | 지운 열 | 가린 것 | 상태 |',
        '|---|---|---|---|---|---|---|'
    ))
    foreach ($file in $Files) {
        $staff = $StaffFiles[$file.name]
        $source = $staff.source
        $size = if ($file.type.Equals('table', $script:Ordinal)) { "$($file.rows)행, 의견 기록 $($file.records)개" } else { "$($file.lines)줄" }
        $drops = @($staff.dropped | ForEach-Object { "[$($_.letter)] $($_.name)" }) -join ' · '
        if (-not $drops) { $drops = '없음' }
        $lines.Add("| $($file.name) | $($file.kind) | $(Get-MdTableCell $source) | $size | $(Get-MdTableCell $drops) | $(Get-MaskSummary $file.masked) | 정리함 |")
    }
    $lines.AddRange([string[]]@('', '## 못 읽은 것과 할 일'))
    if (-not $Skipped.Count) { $lines.Add('- 없음') }
    foreach ($skip in $Skipped) { $lines.Add("- $($skip.label) ($(Get-MdTableCell $skip.source)) — $($skip.message)") }
    $lines.AddRange([string[]]@('', '## 짐작될 수 있는 열'))
    $hasWatch = $false
    foreach ($file in $Files) {
        if (-not $file.watch.Count) { continue }
        $hasWatch = $true
        $names = @($file.watch | ForEach-Object { "[$($_.letter)] $($_.name)" }) -join ' · '
        $lines.Add("- $($file.name) — $(Get-MdTableCell $names)")
    }
    if (-not $hasWatch) { $lines.Add('- 없음') }
    $lines.AddRange([string[]]@('', '## 이름 목록으로 보여 가린 칸'))
    $hasNameLists = $false
    foreach ($file in $Files) {
        if (-not $file.name_list_cells.Count) { continue }
        $hasNameLists = $true
        $lines.Add("- $($file.name) — $($file.name_list_cells -join ', ')")
    }
    if (-not $hasNameLists) { $lines.Add('- 없음') }
    return (($lines -join "`n") + "`n")
}

function New-FeedbackList([object[]]$Files) {
    $total = 0L
    foreach ($file in $Files) { $total += $file.copy_chars }
    return [ordered]@{
        format = 'staff-feedback-list/1'; session = $Session
        made_at = [DateTimeOffset]::Now.ToString('o', $script:Invariant)
        total_copy_chars = $total; files = $Files
    }
}

function Get-AllowedKinds($Registry) {
    $values = $Registry.allowed_kinds
    if ($script:Supplied.ContainsKey('Allow')) { $values = $Allow.Split('|') }
    elseif ($null -eq $values) { $values = $script:Kinds }
    foreach ($value in $values) {
        if ($value -and [Array]::IndexOf($script:Kinds, $value) -lt 0) {
            Stop-Feedback 'kind_invalid' '허용된 자료 종류는 설문, 소감문, 진행팀, 회의록, 기타 중에서 골라 주세요.'
        }
    }
    return ,@($script:Kinds | Where-Object { [Array]::IndexOf($values, $_) -ge 0 })
}

function Test-AllowedKind([string]$Name) {
    return [Array]::IndexOf($script:AllowedKinds, $Name) -ge 0
}

function Test-FeedbackCopy($File, [string]$CopyRoot) {
    if (-not (Test-SafeName $File.name) -or $File.copy_sha256 -cnotmatch '\A[0-9a-f]{64}\z') { return $false }
    $extension = if ($File.type -eq 'table') { '.md' } else { '.txt' }
    $path = [IO.Path]::Combine($CopyRoot, $File.name + $extension)
    if (-not [string]::Equals($File.copy, (Get-RelativeFilePath $path), $script:Ordinal) -or
        (Test-LinkedPath $path) -or -not [IO.File]::Exists($path) -or [IO.FileInfo]::new($path).Length -eq 0) { return $false }
    try {
        $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
        return [string]::Equals($hash, $File.copy_sha256, [StringComparison]::OrdinalIgnoreCase)
    } catch [IO.IOException] { return $false }
    catch [UnauthorizedAccessException] { return $false }
}

function Get-FeedbackList([string]$FeedbackRoot, [string]$OriginalRoot) {
    $registry = Read-FeedbackRegistry $OriginalRoot
    $allowedKinds = Get-AllowedKinds $registry
    # 허용 종류가 달라진 경우에만 기존 원본으로 다시 준비한다. 받은 자리의 새 파일은 건드리지 않는다.
    if ($script:Supplied.ContainsKey('Allow') -and [IO.Directory]::Exists($OriginalRoot)) {
        $saved = $registry.allowed_kinds
        if ($null -eq $saved) { $saved = $script:Kinds }
        if (-not [string]::Equals(($saved -join '|'), ($allowedKinds -join '|'), $script:Ordinal)) {
            [void](Invoke-FeedbackPrep $FeedbackRoot $OriginalRoot $false -RefreshList)
            if ($ReviewedOnly) { $registry = Read-FeedbackRegistry $OriginalRoot }
        }
    }
    $script:AllowedKinds = $allowedKinds
    $manifest = Read-FeedbackJson ([IO.Path]::Combine($FeedbackRoot, '자료목록.json'))
    $copyRoot = [IO.Path]::Combine($FeedbackRoot, '정리용')
    $inventory = $null
    $reviewedEntries = $null
    if ($ReviewedOnly) { $reviewedEntries = Get-ReviewedFeedbackEntries $registry $OriginalRoot }
    else { $inventory = Get-OriginalInventory $OriginalRoot }
    $expected = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $stale = $inventory.unexpected
    $files = @(foreach ($file in $manifest.files) {
        if (-not (Test-AllowedKind $file.kind) -or -not (Test-SafeName $file.name)) { $stale = $true; continue }
        if ($ReviewedOnly) {
            $entry = $reviewedEntries[$file.name]
            if (-not $entry.hash -or $entry.kind -cne $file.kind -or $entry.hash -cne $file.sha256) {
                $stale = $true
                continue
            }
        }
        if (-not (Test-FeedbackCopy $file $copyRoot)) { $stale = $true; continue }
        if ($ReviewedOnly) { [void]$reviewedEntries.Remove($file.name) }
        else { $expected.Add($file.name, $file) }
        $file
    })
    foreach ($entry in $reviewedEntries.Values) {
        if (Test-AllowedKind $entry.kind) { $stale = $true }
    }
    foreach ($path in $inventory.paths) {
        $kindName = [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($path))
        if (-not (Test-AllowedKind $kindName)) { continue }
        $leaf = [IO.Path]::GetFileName($path)
        $separator = $leaf.IndexOf('__', $script:Ordinal)
        if ($separator -le 0 -or (Test-LinkedPath $path) -or -not [IO.File]::Exists($path)) { $stale = $true; continue }
        $name = $leaf.Substring(0, $separator)
        if (-not $expected.ContainsKey($name)) { $stale = $true; continue }
        $file = $expected[$name]
        [void]$expected.Remove($name)
        if (-not [string]::Equals($kindName, $file.kind, $script:Ordinal) -or
            -not [string]::Equals((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash, $file.sha256,
                [StringComparison]::OrdinalIgnoreCase)) { $stale = $true }
    }
    $result = New-FeedbackList $files
    $result.made_at = $manifest.made_at
    $result.stale = $stale -or $expected.Count -gt 0
    $result.large = $result.total_copy_chars -gt 120000
    return $result
}

function Start-FeedbackStage([string]$OriginalRoot) {
    $script:Stage = [IO.Path]::Combine($OriginalRoot, '.feedback-' + [Guid]::NewGuid().ToString('N'))
    Add-FeedbackDirectory ([IO.Path]::Combine($script:Stage, '정리용'))
}

function Invoke-FeedbackPrep([string]$FeedbackRoot, [string]$OriginalRoot, [bool]$CreatedSession, [switch]$RefreshList) {
    if ($Kind -and [Array]::IndexOf($script:Kinds, $Kind) -lt 0) {
        Stop-Feedback 'kind_invalid' '자료 종류는 설문, 소감문, 진행팀, 회의록, 기타 중에서 골라 주세요.'
    }
    if ([Array]::IndexOf(@('ask', 'replace', 'keep-both'), $OnSameName) -lt 0) {
        Stop-Feedback 'prep_error' '같은 이름의 파일을 어떻게 처리할지 확인해 주세요.'
    }
    $incoming = @()
    if (-not $RefreshList) { $incoming = Get-IncomingPaths $FeedbackRoot }
    $registryPath = [IO.Path]::Combine($OriginalRoot, '_기록.json')
    $registry = Read-FeedbackRegistry $OriginalRoot
    $script:AllowedKinds = Get-AllowedKinds $registry
    $settings = Get-ColumnSettings $registry

    $next = [ordered]@{}
    foreach ($kindName in $script:Kinds) {
        $saved = if ($registry.next_numbers) { $registry.next_numbers.$kindName } else { 1 }
        $next[$kindName] = [Math]::Max(1, [int]$saved)
    }
    $inventory = $null
    if ($ReviewedOnly) { $entries = Get-ReviewedFeedbackEntries $registry $OriginalRoot }
    else {
        $inventory = Get-OriginalInventory $OriginalRoot
        $entries = Get-OriginalEntries $inventory $registry $next
    }
    $pathComparer = if ([IO.Path]::DirectorySeparatorChar -eq [char]92) { [StringComparer]::OrdinalIgnoreCase } else { [StringComparer]::Ordinal }
    $knownPaths = [Collections.Generic.HashSet[string]]::new($pathComparer)
    foreach ($entry in $entries.Values) { [void]$knownPaths.Add($entry.path) }
    $allIncoming = @(foreach ($file in $incoming) {
        $parent = [IO.Path]::GetDirectoryName($file.path)
        $actualKind = [IO.Path]::GetFileName($parent)
        $inOriginal = -not $ReviewedOnly -and
            $OriginalRoot.Equals([IO.Path]::GetDirectoryName($parent), $script:PathComparison) -and
            [Array]::IndexOf($script:Kinds, $actualKind) -ge 0
        $file.kind = if ($inOriginal) { $actualKind } else { $Kind }
        if (-not $file.kind) { Stop-Feedback 'kind_needed' '자료가 설문, 소감문, 진행팀, 회의록, 기타 중 무엇인지 정해 주세요.' }
        [void]$knownPaths.Add($file.path)
        if (-not (Test-AllowedKind $file.kind)) { continue }
        $file.move = -not $ReviewedOnly -and ($inOriginal -or $FeedbackRoot.Equals($parent, $script:PathComparison))
        $file.header_has = $script:RequestedHeader
        $file
    })
    if (-not $RefreshList -and -not $ReviewedOnly) {
        $allIncoming += @(foreach ($path in $inventory.paths) {
            $kindName = [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($path))
            if ($knownPaths.Contains($path) -or -not (Test-AllowedKind $kindName)) { continue }
            @{
                path = $path; source = [IO.Path]::GetFileName($path); move = $true
                kind = $kindName; header_has = $script:RequestedHeader
            }
        })
    }
    if ($allIncoming.Count -gt 300) { Stop-Feedback 'too_many_files' '파일은 한 번에 300개까지 정리할 수 있습니다. 나누어 주세요.' }
    if ($allIncoming.Count -eq 0 -and $entries.Count -eq 0 -and -not $inventory.paths.Count -and
        -not $RefreshList -and -not $script:Supplied.ContainsKey('Allow') -and
        -not [IO.File]::Exists([IO.Path]::Combine($FeedbackRoot, '자료목록.json'))) {
        Stop-Feedback 'no_files' '정리할 새 파일이 없습니다. 받은 파일의 위치를 확인해 주세요.'
    }

    $plan = Get-PrepPlan $allIncoming $entries $next $OriginalRoot
    Start-FeedbackStage $OriginalRoot
    $copyRoot = [IO.Path]::Combine($FeedbackRoot, '정리용')
    $copyStage = [IO.Path]::Combine($script:Stage, '정리용')
    $staffFiles = @{}
    $files = @(foreach ($entry in $entries.Values) {
        if (-not (Test-AllowedKind $entry.kind)) { continue }
        if ($entry.managed -and -not $ReviewedOnly) { $data = Read-FeedbackInput $entry.path $entry.header_has }
        else { $data = Get-VerifiedInput $entry }
        if ($data.reason) { Add-Skipped $entry.source $data.reason; continue }
        $extension = if ($data.table) { '.md' } else { '.txt' }
        $leaf = $entry.name + $extension
        $copy = New-FeedbackCopy $entry $data $settings ([IO.Path]::Combine($copyRoot, $leaf))
        Write-FeedbackFile ([IO.Path]::Combine($copyStage, $leaf)) $copy.text
        $staffFiles[$entry.name] = @{ source = $entry.source; dropped = $copy.staff_drops }
        $copy.metadata
    })
    $list = New-FeedbackList $files
    $registry = [ordered]@{
        drop_columns = $settings.drop_columns; keep_columns = $settings.keep_columns; next_numbers = $next
        allowed_kinds = $script:AllowedKinds
        files = @(foreach ($entry in $entries.Values) {
            $record = [ordered]@{ name = $entry.name; header_has = $entry.header_has }
            if ($ReviewedOnly) {
                $record.kind = $entry.kind
                $record.source = $entry.source
                $record.number = $entry.number
                $record.reviewed_sha256 = if ($entry.managed) { $entry.reviewed_sha256 } else { $entry.hash }
            }
            $record
        })
    }
    if ($ReviewedOnly) { $registry.reviewed_scope = Get-RelativeFilePath $OriginalRoot }
    $stageRegistry = [IO.Path]::Combine($script:Stage, '_기록.json')
    $stageJson = [IO.Path]::Combine($script:Stage, '자료목록.json')
    $stageMd = [IO.Path]::Combine($script:Stage, '자료목록.md')
    Write-FeedbackFile $stageRegistry ((Get-Utf8Json $registry) + "`n")
    Write-FeedbackFile $stageJson ((Get-Utf8Json $list) + "`n")
    Write-FeedbackFile $stageMd (Format-FeedbackList $files $staffFiles $script:StaffSkipped)

    # 중복이나 변경 없는 재실행은 보관 중인 사본과 목록을 그대로 쓴다.
    $unchangedTime = $null
    if (-not $plan.changes.Count) { $unchangedTime = Get-UnchangedListTime $FeedbackRoot $registryPath $copyStage }
    if ($unchangedTime) { $list.made_at = $unchangedTime }
    else {
        Save-FeedbackJournal
        $script:JournalActive = $true
        Save-PendingOriginals $plan.changes $OriginalRoot
        Publish-FeedbackItem $copyStage $copyRoot -Directory
        Publish-FeedbackItem $stageRegistry $registryPath
        Publish-FeedbackItem $stageMd ([IO.Path]::Combine($FeedbackRoot, '자료목록.md'))
        Publish-FeedbackItem $stageJson ([IO.Path]::Combine($FeedbackRoot, '자료목록.json'))
        Complete-FeedbackJournal
    }
    $list.added = $plan.added
    $list.created_session = $CreatedSession
    $list.large = $list.total_copy_chars -gt 120000
    return $list
}

function Get-ManualTabName([string]$OriginalName) {
    if ($script:Supplied.ContainsKey('Tab')) { return $Tab }
    $stem = [IO.Path]::GetFileNameWithoutExtension($OriginalName)
    $position = $stem.LastIndexOf(' - ', $script:Ordinal)
    if ($position -ge 0) { return $stem.Substring($position + 3) }
    return $stem
}

function Invoke-FeedbackManual([string]$ManualRoot, [string]$OriginalRoot) {
    $incoming = Get-IncomingPaths
    if (-not $incoming.Count) { Stop-Feedback 'no_files' '받은 매뉴얼 탭의 CSV 파일을 알려 주세요.' }
    if ($script:Supplied.ContainsKey('Tab') -and ($incoming.Count -ne 1 -or -not (Test-SafeName $Tab))) {
        Stop-Feedback 'prep_error' '탭 이름은 CSV 파일 한 개를 받을 때 폴더에 쓸 수 있는 이름으로 적어 주세요.'
    }
    $registryPath = [IO.Path]::Combine($OriginalRoot, '_기록.json')
    $timestampsPath = [IO.Path]::Combine($ManualRoot, '읽은때.json')
    $registry = Read-FeedbackRegistry $OriginalRoot
    $settings = Get-ColumnSettings $registry
    $headers = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($item in $registry.files) { $headers[$item.name] = $item.header_has }
    $tabs = [Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    $copyRoot = [IO.Path]::Combine($ManualRoot, '정리용')
    $previousTabs = if ($ReviewedOnly) { $registry.files }
    else { (Read-FeedbackJson $timestampsPath).tabs }
    foreach ($tabInfo in $previousTabs) {
        if ($ReviewedOnly -and $tabInfo.reviewed_sha256 -cnotmatch '\A[0-9a-f]{64}\z') { continue }
        $name = if ($ReviewedOnly) { $tabInfo.name } else { $tabInfo.tab }
        if (-not (Test-SafeName $name)) { throw [IO.IOException]::new('invalid_tab') }
        if ($tabs.ContainsKey($name) -and $tabs[$name].copied_at -ge $tabInfo.copied_at) { continue }
        $tabs[$name] = @{
            name = $name; kind = '매뉴얼'; source = $name + '.csv'; header_has = $headers[$name]
            path = [IO.Path]::Combine($OriginalRoot, $name + '.csv'); old = $true
            copied_at = $tabInfo.copied_at; source_modified = $tabInfo.source_modified
            reviewed_sha256 = $tabInfo.reviewed_sha256
        }
    }
    $changes = [Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($file in $incoming) {
        $data = Read-FeedbackInput $file.path $script:RequestedHeader -ManualOnly
        if ($data.reason) { Add-Skipped $file.source $data.reason; continue }
        $name = Get-ManualTabName $file.source
        if (-not (Test-SafeName $name)) { Stop-Feedback 'prep_error' '파일 이름에서 탭 이름을 정할 수 없습니다. 탭 이름을 직접 알려 주세요.' }
        if ($tabs.ContainsKey($name)) { $name = $tabs[$name].name }
        $destination = [IO.Path]::Combine($OriginalRoot, $name + '.csv')
        $file.name = $name
        $file.kind = '매뉴얼'
        $file.hash = $data.hash
        $file.header_has = $script:RequestedHeader
        $file.destination = $destination
        $file.copied_at = [DateTimeOffset]::Now.ToString('o', $script:Invariant)
        $file.source_modified = [IO.File]::GetLastWriteTimeUtc($file.path).ToString('o', $script:Invariant)
        if ([IO.File]::Exists($destination)) { $file.archive = $destination }
        $tabs[$name] = $file
        $changes[$name] = $file
    }
    $result = [ordered]@{ manual = $Manual; tabs = @() }
    if (-not $changes.Count) { return $result }

    Start-FeedbackStage $OriginalRoot
    $copyStage = [IO.Path]::Combine($script:Stage, '정리용')
    $tabTimes = [Collections.Generic.List[object]]::new()
    $tabResults = @(foreach ($entry in $tabs.Values) {
        $data = Get-VerifiedInput $entry -ManualOnly
        if ($data.reason) { Add-Skipped $entry.source $data.reason; continue }
        $leaf = $entry.name + '.md'
        $copy = New-FeedbackCopy $entry $data $settings ([IO.Path]::Combine($copyRoot, $leaf))
        $metadata = $copy.metadata
        Write-FeedbackFile ([IO.Path]::Combine($copyStage, $leaf)) $copy.text
        $tabTimes.Add([ordered]@{
            tab = $entry.name; copied_at = $entry.copied_at; source_modified = $entry.source_modified
            sha256 = $metadata.sha256; rows = $metadata.rows
            copy_sha256 = $metadata.copy_sha256; cell_index = $copy.cell_index
            masked = $metadata.masked; name_list_cells = $metadata.name_list_cells
        })
        if (-not $entry.old) {
            [ordered]@{
                tab = $entry.name; copy = $metadata.copy; rows = $metadata.rows; dropped = $metadata.dropped
                copied_at = $entry.copied_at; masked = $metadata.masked; name_list_cells = $metadata.name_list_cells
            }
        }
    })
    $registry = [ordered]@{
        drop_columns = $settings.drop_columns; keep_columns = $settings.keep_columns
        files = @(foreach ($entry in $tabs.Values) {
            $record = [ordered]@{ name = $entry.name; header_has = $entry.header_has }
            if ($ReviewedOnly) {
                $record.copied_at = $entry.copied_at
                $record.source_modified = $entry.source_modified
                $record.reviewed_sha256 = if ($entry.old) { $entry.reviewed_sha256 } else { $entry.hash }
            }
            $record
        })
    }
    if ($ReviewedOnly) { $registry.reviewed_scope = Get-RelativeFilePath $OriginalRoot }
    $stageRegistry = [IO.Path]::Combine($script:Stage, '_기록.json')
    $stageTimes = [IO.Path]::Combine($script:Stage, '읽은때.json')
    Write-FeedbackFile $stageRegistry ((Get-Utf8Json $registry) + "`n")
    Write-FeedbackFile $stageTimes ((Get-Utf8Json ([ordered]@{ tabs = $tabTimes.ToArray() })) + "`n")
    Save-FeedbackJournal
    $script:JournalActive = $true
    Save-PendingOriginals $changes.Values $OriginalRoot -ManualOnly
    Publish-FeedbackItem $copyStage $copyRoot -Directory
    Publish-FeedbackItem $stageRegistry $registryPath
    Publish-FeedbackItem $stageTimes $timestampsPath
    Complete-FeedbackJournal
    $result.tabs = $tabResults
    return $result
}

function Get-ManualCell([string]$ManualRoot, [string]$OriginalRoot) {
    if (-not (Test-SafeName $Tab) -or $Cell -cnotmatch '\A[A-Za-z]+[1-9][0-9]*\z') {
        Stop-Feedback 'cell_invalid' '탭 이름과 칸 주소를 D6처럼 적어 주세요.'
    }
    $address = $Cell.ToUpperInvariant()
    $receipt = Read-FeedbackJson ([IO.Path]::Combine($ManualRoot, '읽은때.json'))
    $info = $receipt.tabs | Where-Object { [string]::Equals($_.tab, $Tab, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
    if (-not $info -or -not (Test-SafeName $info.tab) -or -not $info.cell_index -or
        $info.copy_sha256 -cnotmatch '\A[0-9a-f]{64}\z') {
        Stop-Feedback 'manual_copy_missing' '확인할 매뉴얼 사본이 없습니다. 탭 CSV를 다시 받아 정리해 주세요.'
    }
    if ($ReviewedOnly) {
        $registry = Read-FeedbackRegistry $OriginalRoot
        $approval = $registry.files | Where-Object { $_.name -ceq $info.tab } | Select-Object -First 1
        if (-not $approval -or $approval.reviewed_sha256 -cne $info.sha256 -or
            -not (Test-ReviewedOriginal ([IO.Path]::Combine($OriginalRoot, $info.tab + '.csv')) $approval.reviewed_sha256)) {
            Stop-Feedback 'reviewed_input_changed' $script:SkipMessages.reviewed_input_changed
        }
    }
    $path = [IO.Path]::Combine($ManualRoot, '정리용', $info.tab + '.md')
    if ((Test-LinkedPath $path) -or -not [IO.File]::Exists($path)) {
        Stop-Feedback 'manual_copy_missing' '확인할 매뉴얼 사본이 없습니다. 탭 CSV를 다시 받아 정리해 주세요.'
    }
    $bytes = [IO.File]::ReadAllBytes($path)
    if (-not (Get-BytesHash $bytes).Equals($info.copy_sha256, $script:Ordinal)) {
        Stop-Feedback 'manual_copy_changed' '정리용 사본이 달라졌습니다. 탭 CSV를 다시 받아 정리해 주세요.'
    }
    $text = $script:Utf8.GetString($bytes)
    $spanProperty = $info.cell_index.spans.PSObject.Properties[$address]
    if ($null -eq $spanProperty) { Stop-Feedback 'cell_missing' '정리용 사본에 그 칸의 글이 없습니다.' }
    $span = $spanProperty.Value
    $start = [long]$info.cell_index.body_offset + [long]$span[0]
    $length = [long]$span[1]
    if ($span.Count -ne 2 -or [long]$info.cell_index.body_offset -lt 0 -or [long]$span[0] -lt 0 -or
        $start -lt 0 -or $length -lt 0 -or $start + $length -gt $text.Length) {
        Stop-Feedback 'manual_copy_changed' '정리용 사본의 칸 기록이 맞지 않습니다. 탭 CSV를 다시 받아 정리해 주세요.'
    }
    return [ordered]@{ manual = $Manual; tab = $info.tab; cell = $address; value = $text.Substring([int]$start, [int]$length).Replace("`n  ", "`n") }
}

$script:NewDirectories = [Collections.Generic.List[string]]::new()
$script:Undo = [Collections.Generic.List[object]]::new()
$script:Stage = $null
$script:JournalActive = $false
$script:RequestedHeader = if ($HeaderHas) { $HeaderHas }
$lock = $null
$payload = $null
$exitCode = 2
try {
    if ($args.Count -or [Array]::IndexOf(@('prep', 'list', 'manual', 'cell'), $Action) -lt 0) {
        Stop-Feedback 'prep_error' '정리, 자료 목록 보기, 매뉴얼, 칸 보기 중 어떤 작업인지 확인해 주세요.'
    }
    if (-not $WorkDir) { Stop-Feedback 'workdir_missing' '업무 폴더를 찾지 못했습니다.' }
    $script:Root = Get-FullFilePath $WorkDir
    if (-not [IO.Directory]::Exists($script:Root)) { Stop-Feedback 'workdir_missing' '업무 폴더를 찾지 못했습니다.' }
    if ($Action -cin @('manual', 'cell')) {
        if (-not (Test-SafeName $Manual)) { Stop-Feedback 'manual_name_invalid' '매뉴얼 이름을 확인해 주세요.' }
        $target = [IO.Path]::Combine($script:Root, '지식', '매뉴얼', $Manual)
    } else {
        if (-not (Test-SafeName $Session) -or $Session -cnotmatch '\A[0-9]{4}-[0-9]{2}_.+_.+\z') {
            Stop-Feedback 'session_name_invalid' '회차 폴더 이름은 「2027-01_○○캠프_15차」처럼 적어 주세요.'
        }
        $sessionRoot = [IO.Path]::Combine($script:Root, '지식', '행사', $Session)
        $createdSession = -not [IO.Directory]::Exists($sessionRoot)
        if ($Action.Equals('list', $script:Ordinal) -and $createdSession) {
            Stop-Feedback 'session_missing' '이 회차 폴더를 찾지 못했습니다.'
        }
        $target = [IO.Path]::Combine($sessionRoot, '피드백')
    }
    if ($ReviewedOnly) { $target = [IO.Path]::Combine($target, '확인자료') }
    $originalRoot = [IO.Path]::Combine($target, '원본')
    Assert-LocalPath $originalRoot
    if ($Action -cin @('prep', 'manual')) {
        if (-not $ReviewedOnly) { Assert-IncomingFolders }
        Add-FeedbackDirectory $originalRoot
    }
    if ([IO.Directory]::Exists($originalRoot)) {
        $lock = Open-FeedbackLock ([IO.Path]::Combine($originalRoot, '_작업중.lock'))
        $script:JournalPath = [IO.Path]::Combine($originalRoot, '_작업중.json')
        if ($Action -eq 'cell') {
            if ([IO.File]::Exists($script:JournalPath)) {
                Stop-Feedback 'manual_copy_changed' '매뉴얼 정리가 중단되었습니다. 탭 CSV를 다시 받아 정리해 주세요.'
            }
        } else { Restore-InterruptedFeedback $target $originalRoot }
    }
    if ($Action -eq 'list') { $payload = Get-FeedbackList $target $originalRoot }
    elseif ($Action -eq 'prep') { $payload = Invoke-FeedbackPrep $target $originalRoot $createdSession }
    elseif ($Action -eq 'manual') { $payload = Invoke-FeedbackManual $target $originalRoot }
    else { $payload = Get-ManualCell $target $originalRoot }
    $exitCode = if ($script:Skipped.Count) { 1 } else { 0 }
} catch {
    if ($script:JournalActive) {
        try { Restore-FeedbackItems }
        catch { $script:Left.Add([ordered]@{ source = "파일 $($script:Undo.Count)" }) }
    } elseif ($lock -and [IO.File]::Exists($script:JournalPath)) {
        $script:Left.Add([ordered]@{ source = '되돌리기 기록' })
    }
    if (-not $script:Failure) {
        $script:Failure = @{
            code = 'prep_error'; message = '파일을 정리하다 멈췄습니다. 파일이 열려 있거나 저장할 수 없는 위치인지 확인해 주세요.'
        }
    }
} finally {
    if ($script:Stage -and -not $script:Left.Count) {
        try { if ([IO.Directory]::Exists($script:Stage)) { [IO.Directory]::Delete($script:Stage, $true) } }
        catch { $script:Left.Add([ordered]@{ source = '임시 폴더' }) }
    }
    if ($lock) { $lock.Dispose() }
    if (-not $script:Left.Count) { Remove-EmptyFeedbackDirectories $script:NewDirectories }
}

if ($script:Left.Count) {
    if ($exitCode -eq 2) {
        $script:Failure = @{ code = 'prep_error'; message = '정리하다 멈췄습니다. 열린 파일을 닫고 다시 실행하면 원본 폴더의 작업 기록으로 복구합니다.' }
    }
}
$message = '자료를 정리했습니다.'
if ($exitCode -eq 1) { $message = '읽을 수 있는 자료를 정리했습니다. 못 읽은 파일과 할 일을 확인해 주세요.' }
elseif ($exitCode -eq 2) { $message = $script:Failure.message }
$result = [ordered]@{ ok = $exitCode -lt 2; action = $Action; error = $script:Failure.code; message = $message }
if ($ReviewedOnly) {
    $result.reviewed_only = $true
    if ($target) { $result.reviewed_root = Get-RelativeFilePath $target }
}
if ($exitCode -lt 2) {
    foreach ($key in $payload.Keys) { $result[$key] = $payload[$key] }
}
if (-not $Action.Equals('list', $script:Ordinal) -or $exitCode -eq 2) {
    $result.skipped = $script:Skipped.ToArray()
}
if ($exitCode -eq 2 -and $Action.Equals('prep', $script:Ordinal)) {
    $result.added = @()
    $result.created_session = $false
    $result.large = $false
}
if ($exitCode -eq 2 -and $Action.Equals('manual', $script:Ordinal)) {
    $result.manual = $Manual
    $result.tabs = @()
}
if ($Action.Equals('prep', $script:Ordinal) -or $exitCode -eq 2) {
    $result.conflicts = $script:Conflicts.ToArray()
    $result.left = $script:Left.ToArray()
}
[Console]::Write((Get-Utf8Json $result) + "`n")
exit $exitCode
