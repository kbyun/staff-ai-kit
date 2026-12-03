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
    [string]$HeaderHas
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
    '카카오톡아이디', 'name', 'email', 'emailaddress', 'phone'
)
$script:ColumnKeywords = @(
    '이름', '성명', '성함', '실명', '닉네임', '연락', '전화', '휴대', '핸드폰', '폰번호', '메일',
    '생년', '생일', '출생', '주민', '주소', '카톡', '카카오', '아이디', '계좌', '서명', '사번',
    '학번', '회원번호', '작성자'
)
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
}
$script:Failure = $null
$script:Conflicts = [Collections.Generic.List[object]]::new()
$script:Skipped = [Collections.Generic.List[object]]::new()
$script:Left = [Collections.Generic.List[object]]::new()
$script:SkipEssayCount = 0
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
    if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 239 -and $Bytes[1] -eq 187 -and $Bytes[2] -eq 191) {
        $encoding = 'utf-8-bom'
        $offset = 3
    } elseif ($Bytes.Length -ge 2 -and (($Bytes[0] -eq 255 -and $Bytes[1] -eq 254) -or
                                       ($Bytes[0] -eq 254 -and $Bytes[1] -eq 255))) {
        $bigEndian = $Bytes[0] -eq 254
        $encoding = if ($bigEndian) { 'utf-16be' } else { 'utf-16le' }
        $decoder = [Text.UnicodeEncoding]::new($bigEndian, $false, $true)
        $offset = 2
    }
    try {
        $text = $decoder.GetString($Bytes, $offset, $Bytes.Length - $offset)
    } catch [Text.DecoderFallbackException] {
        if ($offset -gt 0) { return @{ reason = 'encoding_unknown' } }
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
        if ($header -lt 0) {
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
    if ($header -lt 0 -and $null -eq $FindHeader -and $width -eq 1) { $header = 0 }
    if ($header -lt 0) { return @{ reason = 'no_header' } }
    return @{ rows = $rows; width = $width; header = $header }
}

function Read-FeedbackInput([string]$Path, $FindHeader, [switch]$ManualOnly) {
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

    $decoded = Get-FeedbackText $bytes
    if ($decoded.reason) { return $decoded }
    if ([string]::IsNullOrWhiteSpace($decoded.text)) { return @{ reason = 'empty' } }
    $data = @{
        bytes = $bytes; hash = Get-BytesHash $bytes; encoding = $decoded.encoding; length = 0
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

function Get-ColumnSettings($Previous) {
    $drop = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $keep = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($column in @($Previous.drop_columns) + @($DropColumns.Split('|'))) {
        if ($column) { [void]$drop.Add($column.Normalize([Text.NormalizationForm]::FormC)) }
    }
    $keepValues = $Previous.keep_columns
    if ($script:Supplied.ContainsKey('KeepColumns')) { $keepValues = $KeepColumns.Split('|') }
    foreach ($column in $keepValues) {
        if (-not $column) { continue }
        if ([Array]::IndexOf($script:CoreColumns, (ConvertTo-MatchedColumn $column)) -ge 0) {
            Stop-Feedback 'keep_refused' '이름이나 연락처처럼 개인정보가 담긴 열은 남길 수 없습니다.'
        }
        [void]$keep.Add($column.Normalize([Text.NormalizationForm]::FormC))
    }
    return [ordered]@{ drop_columns = Get-SortedStrings ([string[]]@($drop)); keep_columns = Get-SortedStrings ([string[]]@($keep)) }
}

function Get-DropReason([string]$Name, [string]$Matched, $Settings) {
    if ([Array]::IndexOf($script:CoreColumns, $Matched) -ge 0) { return 'core' }
    if ([Array]::IndexOf($Settings.keep_columns, $Name) -ge 0) { return $null }
    if ([Array]::IndexOf($Settings.drop_columns, $Name) -ge 0) { return 'org' }
    foreach ($word in $script:ColumnKeywords) {
        if ($Matched.IndexOf($word, $script:Ordinal) -ge 0) { return "keyword:$word" }
    }
    $wordMatch = [regex]::Match($Name.ToLowerInvariant(), '\b(name|phone|mail|email|e-mail|address|id|kakao)\b')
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

function Test-PrivateRowLabel([string]$Value) {
    $matched = ConvertTo-MatchedColumn $Value
    if ([Array]::IndexOf($script:CoreColumns, $matched) -ge 0) { return $true }
    foreach ($word in ($script:ColumnKeywords + @('참석자', '참석', '담당자', '작성자'))) {
        if ($matched.IndexOf($word, $script:Ordinal) -ge 0) { return $true }
    }
    return $false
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
    return "연락처 꼴 $($Counts.phone)곳, 메일 $($Counts.email)곳, 주민번호 $($Counts.rrn)곳, 이름표 $($Counts.label)줄, 서명 $($Counts.signature)줄, 세로 머리글 $($Counts.row_label)행"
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
    for ($index = 0; $index -lt $lines.Length; $index++) {
        $label = [regex]::Match($lines[$index], '\A(\s*(?:이름|성명|성함|작성자|연락처|전화|휴대폰|이메일|메일|주소|카톡)\s*[:：])\s*\S')
        $line = Hide-ContactText $lines[$index] $Counts
        if ($label.Success) {
            $line = $label.Groups[1].Value + ' [지움]'
            $Counts.label++
        }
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

function Format-FeedbackTable($Table, $Metadata, $Settings, [bool]$IsEssay) {
    $headerCells = $Table.rows[$Table.header].cells
    $columns = [Collections.Generic.List[object]]::new()
    $dropped = [Collections.Generic.List[object]]::new()
    $watch = [Collections.Generic.List[object]]::new()
    $sectionRows = [Collections.Generic.List[int]]::new()
    $usedLabels = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $counts = $Metadata.masked
    for ($index = 0; $index -lt $Table.width; $index++) {
        $letter = Get-ColumnLetter $index
        $name = ''
        if ($index -lt $headerCells.Length -and -not [string]::IsNullOrWhiteSpace($headerCells[$index])) {
            $name = $headerCells[$index].Replace("`n", ' ')
        }
        $matched = ConvertTo-MatchedColumn $name
        $why = Get-DropReason $name $matched $Settings
        $safeName = Hide-ContactText ($name.Trim()) $counts
        if (-not $safeName) { $safeName = "열 $letter" }
        $label = $safeName
        $suffix = 2
        while (-not $usedLabels.Add($label)) { $label = "$safeName ($suffix)"; $suffix++ }
        $column = @{
            label = $label; letter = $letter; dropped = [bool]$why
            time = $matched -cmatch '타임스탬프|timestamp|일시|제출시각'
            values = [Collections.Generic.List[string]]::new()
        }
        $columns.Add($column)
        if ($why) { $dropped.Add([ordered]@{ letter = $letter; name = $label; why = $why }); continue }
        $column.metadata = [ordered]@{ letter = $letter; name = $label; type = $null }
        if ([Array]::IndexOf($Settings.keep_columns, $name) -ge 0) { $column.metadata.kept_by_org = $true }
        if (Test-WatchColumn $matched) { $watch.Add([ordered]@{ letter = $letter; name = $label }) }
    }

    $body = [Text.StringBuilder]::new()
    $records = 0
    $empty = 0
    for ($row = 0; $row -lt $Table.rows.Count; $row++) {
        if ($row -eq $Table.header) { continue }
        $data = $Table.rows[$row]
        if ($data.filled -eq 0) { $empty++; continue }
        $aboveHeader = $row -lt $Table.header
        $isSection = $false
        $rowNumber = $row + 1
        $suffix = ''
        if ($aboveHeader) { $suffix = ' (머리글 위)' }
        elseif ($data.filled -eq 1) { $suffix = ' (칸 하나)' }
        else {
            $matching = 0
            for ($index = 0; $index -lt [Math]::Min($headerCells.Length, $data.cells.Length); $index++) {
                $headerValue = $headerCells[$index].Trim()
                if ($headerValue -and $headerValue.Equals($data.cells[$index].Trim(), $script:Ordinal)) { $matching++ }
            }
            $isSection = 2 * $matching -ge $headerCells.Length
            if ($isSection) { $sectionRows.Add($rowNumber); $suffix = ' (구역 머리글)' }
        }
        if (-not $aboveHeader -and -not $isSection) { $records++ }
        # 열 판정으로 잡히지 않는 세로 머리글은 첫 빈칸 아닌 칸으로 판정한다.
        # 머리글 위 기록도 가리고, 가린 값만 열 통계에 넣는다.
        $rowLabelIndex = -1
        if ($data.filled -gt 1) {
            for ($index = 0; $index -lt $data.cells.Length; $index++) {
                if ([string]::IsNullOrWhiteSpace($data.cells[$index])) { continue }
                if (Test-PrivateRowLabel $data.cells[$index]) {
                    $rowLabelIndex = $index
                    $counts.row_label++
                }
                break
            }
        }
        [void]$body.Append("`n## ${rowNumber}행$suffix`n")
        for ($index = 0; $index -lt $data.cells.Length; $index++) {
            $cell = $data.cells[$index]
            if ([string]::IsNullOrWhiteSpace($cell)) { continue }
            $value = Hide-ContactText $cell $counts
            if ($rowLabelIndex -ge 0 -and $index -gt $rowLabelIndex) { $value = '[지움]' }
            $column = $columns[$index]
            if (-not $aboveHeader -and $column.dropped) { continue }
            $caption = "[$($column.letter)]"
            if (-not $aboveHeader -and -not $isSection) {
                $column.values.Add($value)
                $caption += ' ' + $column.label + ':'
            }
            [void]$body.Append("- $caption $($value.Replace("`n", "`n  "))`n")
        }
    }
    $Metadata.rows = $Table.rows.Count
    $Metadata.records = $records
    $Metadata.empty_rows = $empty
    $Metadata.header_row = $Table.header + 1
    $Metadata.section_rows = $sectionRows.ToArray()
    $Metadata.columns = @(foreach ($column in $columns) {
        if ($column.dropped) { continue }
        Get-ColumnStatistics $column.metadata $column.values $column.time
        $column.metadata
    })
    $Metadata.dropped = $dropped.ToArray()
    $Metadata.watch = $watch.ToArray()

    $source = if ($IsEssay) { '이름 숨김' } else { $Metadata.source }
    $dropLabels = @($dropped | ForEach-Object { "[$($_.letter)] $($_.name)" }) -join ' · '
    if (-not $dropLabels) { $dropLabels = '없음' }
    $lines = @(
        "# $($Metadata.name) — 정리용 사본"
        "- 종류: $($Metadata.kind) · 원래 파일: $source"
        "- 행 번호는 원래 파일·시트의 행 번호입니다(머리글이 $($Metadata.header_row)행). 빈 칸은 적지 않았습니다."
        "- 지운 열: $dropLabels · 칸 안에서 가린 것: $(Get-MaskSummary $counts)"
    )
    if ($watch.Count) {
        $watchLabels = @($watch | ForEach-Object { "[$($_.letter)] $($_.name)" }) -join ' · '
        $lines += "- 짐작될 수 있는 열(인용과 함께 쓰지 않음): $watchLabels"
    }
    return (($lines -join "`n") + "`n" + $body.ToString())
}

function New-FeedbackCopy($Entry, $InputData, $Settings, [string]$CopyPath) {
    $type = if ($InputData.table) { 'table' } else { 'text' }
    $isEssay = $Entry.kind.Equals('소감문', $script:Ordinal)
    $metadata = [ordered]@{
        name = $Entry.name; kind = $Entry.kind; type = $type
        copy = Get-RelativeFilePath $CopyPath; source = Get-PublicSource $Entry
        sha256 = $InputData.hash; encoding = $InputData.encoding
        masked = [ordered]@{ phone = 0; email = 0; rrn = 0; label = 0; signature = 0; row_label = 0 }
    }
    if ($InputData.table) {
        $metadata.header_has = $Entry.header_has
        $body = Format-FeedbackTable $InputData.table $metadata $Settings $isEssay
    } else {
        $body = Format-FeedbackText $InputData $isEssay $metadata.masked
        $metadata.lines = $InputData.length
    }
    $metadata.copy_chars = $body.Length
    return @{ metadata = $metadata; text = $body }
}

function Get-PublicSource($Entry) {
    if ($Entry.kind.Equals('소감문', $script:Ordinal)) { return $null }
    return $Entry.source
}

function Add-Skipped([string]$Source, [string]$SourceKind, [string]$Reason) {
    if ($SourceKind.Equals('소감문', $script:Ordinal)) {
        $script:SkipEssayCount++
        $Source = "소감문 파일 $script:SkipEssayCount"
    }
    $script:Skipped.Add([ordered]@{ source = $Source; reason = $Reason; message = $script:SkipMessages[$Reason] })
}

function Get-IncomingPaths([string]$DefaultFolder) {
    $items = [Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::Ordinal)
    $locations = @()
    if ($From) { $locations = @($From.Split('|') | Where-Object { $_ }) }
    elseif ($DefaultFolder) { $locations = @($DefaultFolder) }
    foreach ($location in $locations) {
        $full = Get-FullFilePath $location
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
            if ((Test-IgnoredFile $leaf) -or [Array]::IndexOf(@('_기록.json', '_이전', '_작업중.lock'), $leaf) -ge 0) { continue }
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
    foreach ($item in $Registry.files) { $headers.Add($item.name, $item.header_has) }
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
        if (-not (Test-LinkedPath $path) -and [IO.File]::Exists($path) -and [IO.FileInfo]::new($path).Length -le 10MB) {
            $entry.hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
        }
        $entries.Add($name, $entry)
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
        if ($data.reason) { Add-Skipped $file.source $file.kind $data.reason; continue }
        if ($activeHashes.ContainsKey($data.hash)) {
            $duplicate = $activeHashes[$data.hash]
            $source = Get-PublicSource $file
            if ($duplicate.kind.Equals('소감문', $script:Ordinal)) { $source = $null }
            $added.Add([ordered]@{ source = $source; name = $duplicate.name; kind = $duplicate.kind; result = 'duplicate' })
            continue
        }
        $key = $file.kind + [char]0 + $file.source
        $old = $sameNames[$key]
        if ($old -and $OnSameName.Equals('ask', $script:Ordinal)) {
            $oldLength = $old.length
            if ($old.managed) { $oldLength = (Read-FeedbackInput $old.path $old.header_has).length }
            $script:Conflicts.Add([ordered]@{
                source = Get-PublicSource $file; name = $old.name; old_rows = $oldLength; new_rows = $data.length
            })
            continue
        }
        $result = if ($file.move) { 'moved' } else { 'copied' }
        $archive = $null
        if ($old -and $OnSameName.Equals('replace', $script:Ordinal)) {
            $name = $old.name
            $number = $old.number
            $archive = $old.destination
            if ($old.managed) { $archive = $old.path }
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
        if (-not (Test-SafeName $leaf)) { Add-Skipped $file.source $file.kind 'unsupported_type'; continue }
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
        $added.Add([ordered]@{ source = Get-PublicSource $file; name = $name; kind = $file.kind; result = $result })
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
    [void][IO.Directory]::CreateDirectory($Path)
    $script:NewDirectories.Add($Path)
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

function Move-FeedbackItem([string]$Old, [string]$New, [switch]$Directory, [switch]$Essay) {
    Assert-LocalPath $Old
    Assert-LocalPath $New
    if ($Directory) { [IO.Directory]::Move($Old, $New) }
    else { [IO.File]::Move($Old, $New) }
    $script:Undo.Add(@{ old = $Old; new = $New; directory = [bool]$Directory; essay = [bool]$Essay })
}

function Get-LeftPath([string]$Path, [bool]$IsEssay) {
    if ($IsEssay) {
        $name = [IO.Path]::GetFileName($Path)
        if ($name -cmatch '\A소감문-\d+__') { $name = $name.Substring(0, $name.IndexOf('__', $script:Ordinal)) + '__이름 숨김' }
        else { $name = '이름 숨김' }
        $Path = [IO.Path]::Combine([IO.Path]::GetDirectoryName($Path), $name)
    }
    return Get-RelativeFilePath $Path
}

function Restore-FeedbackItems {
    for ($index = $script:Undo.Count - 1; $index -ge 0; $index--) {
        $step = $script:Undo[$index]
        try {
            Assert-LocalPath $step.new
            Assert-LocalPath $step.old
            if ($step.directory) { [IO.Directory]::Move($step.new, $step.old) }
            else { [IO.File]::Move($step.new, $step.old) }
        } catch {
            $script:Left.Add([ordered]@{
                source = Get-LeftPath $step.old $step.essay; current = Get-LeftPath $step.new $step.essay
            })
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
    $inputData = Read-FeedbackInput $Entry.path $Entry.header_has -ManualOnly:$ManualOnly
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
        $essay = $change.kind.Equals('소감문', $script:Ordinal)
        if ($change.archive) {
            $archiveRoot = [IO.Path]::Combine($OriginalRoot, '_이전')
            do {
                $archiveDir = [IO.Path]::Combine($archiveRoot, $archiveTime.ToString('yyyyMMdd-HHmmss', $script:Invariant))
                $archiveTime = $archiveTime.AddSeconds(1)
            } while ([IO.Directory]::Exists($archiveDir))
            if (-not $ManualOnly) { $archiveDir = [IO.Path]::Combine($archiveDir, $change.kind) }
            Assert-LocalPath $archiveDir
            Add-FeedbackDirectory $archiveDir
            Move-FeedbackItem $change.archive ([IO.Path]::Combine($archiveDir, [IO.Path]::GetFileName($change.archive))) -Essay:$essay
        }
        if ($change.move) {
            Assert-LocalPath $item.file
            $hash = (Get-FileHash -LiteralPath $item.file -Algorithm SHA256).Hash.ToLowerInvariant()
            if (-not $change.hash.Equals($hash, $script:Ordinal)) { throw [IO.IOException]::new('changed_input') }
        }
        $targetParent = [IO.Path]::GetDirectoryName($change.destination)
        Assert-LocalPath $targetParent
        Add-FeedbackDirectory $targetParent
        Move-FeedbackItem $item.file $change.destination -Essay:$essay
    }
}

function Get-MdTableCell([string]$Value) {
    return $Value.Replace('|', '\|').Replace("`n", ' ').Replace("`r", ' ')
}

function Format-FeedbackList($Files, $Skipped) {
    $lines = [Collections.Generic.List[string]]::new()
    $lines.AddRange([string[]]@(
        '# 피드백 자료 목록', '', '| 자료 이름 | 종류 | 원래 파일 | 읽은 양 | 지운 열 | 가린 것 | 상태 |',
        '|---|---|---|---|---|---|---|'
    ))
    foreach ($file in $Files) {
        $source = $file.source
        if ($null -eq $source) { $source = '원본 폴더에서 같은 앞 이름으로 찾으세요' }
        $size = if ($file.type.Equals('table', $script:Ordinal)) { "$($file.rows)행, 의견 기록 $($file.records)개" } else { "$($file.lines)줄" }
        $drops = @($file.dropped | ForEach-Object { "[$($_.letter)] $($_.name)" }) -join ' · '
        if (-not $drops) { $drops = '없음' }
        $lines.Add("| $($file.name) | $($file.kind) | $(Get-MdTableCell $source) | $size | $(Get-MdTableCell $drops) | $(Get-MaskSummary $file.masked) | 정리함 |")
    }
    $lines.AddRange([string[]]@('', '## 못 읽은 것과 할 일'))
    if (-not $Skipped.Count) { $lines.Add('- 없음') }
    foreach ($skip in $Skipped) { $lines.Add("- $(Get-MdTableCell $skip.source) — $($skip.message)") }
    $lines.AddRange([string[]]@('', '## 짐작될 수 있는 열'))
    $hasWatch = $false
    foreach ($file in $Files) {
        if (-not $file.watch.Count) { continue }
        $hasWatch = $true
        $names = @($file.watch | ForEach-Object { "[$($_.letter)] $($_.name)" }) -join ' · '
        $lines.Add("- $($file.name) — $(Get-MdTableCell $names)")
    }
    if (-not $hasWatch) { $lines.Add('- 없음') }
    return (($lines -join "`n") + "`n")
}

function New-FeedbackList($Settings, [object[]]$Files) {
    $total = 0L
    foreach ($file in $Files) { $total += $file.copy_chars }
    return [ordered]@{
        format = 'staff-feedback-list/1'; session = $Session
        made_at = [DateTimeOffset]::Now.ToString('o', $script:Invariant)
        settings = $Settings; total_copy_chars = $total; files = $Files
    }
}

function Get-FeedbackList([string]$FeedbackRoot, [string]$OriginalRoot) {
    $manifest = Read-FeedbackJson ([IO.Path]::Combine($FeedbackRoot, '자료목록.json'))
    $inventory = Get-OriginalInventory $OriginalRoot
    $expected = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($file in $manifest.files) { $expected.Add($file.name, $file) }
    $stale = $inventory.unexpected -or $inventory.paths.Count -ne $expected.Count
    foreach ($path in $inventory.paths) {
        if ($stale) { break }
        $leaf = [IO.Path]::GetFileName($path)
        $separator = $leaf.IndexOf('__', $script:Ordinal)
        if ($separator -le 0 -or (Test-LinkedPath $path) -or -not [IO.File]::Exists($path)) { $stale = $true; break }
        $name = $leaf.Substring(0, $separator)
        if (-not $expected.ContainsKey($name)) { $stale = $true; break }
        $file = $expected[$name]
        $expected.Remove($name) | Out-Null
        $kindName = [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($path))
        $source = $leaf.Substring($separator + 2)
        $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
        $stale = -not $kindName.Equals($file.kind, $script:Ordinal) -or
            ($null -ne $file.source -and -not $source.Equals($file.source, $script:Ordinal)) -or
            -not $hash.Equals($file.sha256, $script:Ordinal)
    }
    if ($null -eq $manifest) {
        $manifest = New-FeedbackList ([ordered]@{ drop_columns = @(); keep_columns = @() }) @()
        $manifest.made_at = $null
    }
    $result = [ordered]@{}
    if ($manifest -is [Collections.IDictionary]) {
        foreach ($key in $manifest.Keys) { $result[$key] = $manifest[$key] }
    } else {
        foreach ($property in $manifest.PSObject.Properties) { $result[$property.Name] = $property.Value }
    }
    $result.stale = $stale
    $result.large = $result.total_copy_chars -gt 120000
    return $result
}

function Start-FeedbackStage([string]$OriginalRoot) {
    $script:Stage = [IO.Path]::Combine($OriginalRoot, '.feedback-' + [Guid]::NewGuid().ToString('N'))
    Add-FeedbackDirectory ([IO.Path]::Combine($script:Stage, '정리용'))
}

function Invoke-FeedbackPrep([string]$FeedbackRoot, [string]$OriginalRoot, [bool]$CreatedSession) {
    if ($Kind -and [Array]::IndexOf($script:Kinds, $Kind) -lt 0) {
        Stop-Feedback 'kind_invalid' '자료 종류는 설문, 소감문, 진행팀, 회의록, 기타 중에서 골라 주세요.'
    }
    if ([Array]::IndexOf(@('ask', 'replace', 'keep-both'), $OnSameName) -lt 0) {
        Stop-Feedback 'prep_error' '같은 이름의 파일을 어떻게 처리할지 확인해 주세요.'
    }
    $incoming = Get-IncomingPaths $FeedbackRoot
    if ($incoming.Count -gt 0 -and -not $Kind) {
        Stop-Feedback 'kind_needed' '자료가 설문, 소감문, 진행팀, 회의록, 기타 중 무엇인지 정해 주세요.'
    }

    $registryPath = [IO.Path]::Combine($OriginalRoot, '_기록.json')
    $registry = Read-FeedbackJson $registryPath
    $settings = Get-ColumnSettings $registry
    $next = [ordered]@{}
    foreach ($kindName in $script:Kinds) {
        $saved = if ($registry.next_numbers) { $registry.next_numbers.$kindName } else { 1 }
        $next[$kindName] = [Math]::Max(1, [int]$saved)
    }
    $inventory = Get-OriginalInventory $OriginalRoot
    $entries = Get-OriginalEntries $inventory $registry $next
    $knownPaths = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($entry in $entries.Values) { [void]$knownPaths.Add($entry.path) }
    foreach ($file in $incoming) {
        $file.kind = $Kind
        $file.move = $FeedbackRoot.Equals([IO.Path]::GetDirectoryName($file.path), $script:PathComparison)
        $file.header_has = $script:RequestedHeader
        [void]$knownPaths.Add($file.path)
    }
    $allIncoming = @($incoming) + @(foreach ($path in $inventory.paths) {
        if ($knownPaths.Contains($path)) { continue }
        @{
            path = $path; source = [IO.Path]::GetFileName($path); move = $true
            kind = [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($path)); header_has = $script:RequestedHeader
        }
    })
    if ($allIncoming.Count -gt 300) { Stop-Feedback 'too_many_files' '파일은 한 번에 300개까지 정리할 수 있습니다. 나누어 주세요.' }
    if ($allIncoming.Count -eq 0 -and $entries.Count -eq 0 -and -not [IO.File]::Exists([IO.Path]::Combine($FeedbackRoot, '자료목록.json'))) {
        Stop-Feedback 'no_files' '정리할 새 파일이 없습니다. 받은 파일의 위치를 확인해 주세요.'
    }

    $plan = Get-PrepPlan $allIncoming $entries $next $OriginalRoot
    Start-FeedbackStage $OriginalRoot
    $copyRoot = [IO.Path]::Combine($FeedbackRoot, '정리용')
    $copyStage = [IO.Path]::Combine($script:Stage, '정리용')
    $files = @(foreach ($entry in $entries.Values) {
        if ($entry.managed) { $data = Read-FeedbackInput $entry.path $entry.header_has }
        else { $data = Get-VerifiedInput $entry }
        if ($data.reason) { Add-Skipped $entry.source $entry.kind $data.reason; continue }
        $extension = if ($data.table) { '.md' } else { '.txt' }
        $leaf = $entry.name + $extension
        $copy = New-FeedbackCopy $entry $data $settings ([IO.Path]::Combine($copyRoot, $leaf))
        Write-FeedbackFile ([IO.Path]::Combine($copyStage, $leaf)) $copy.text
        $copy.metadata
    })
    $list = New-FeedbackList $settings $files
    $registry = [ordered]@{
        drop_columns = $settings.drop_columns; keep_columns = $settings.keep_columns; next_numbers = $next
        files = @(foreach ($entry in $entries.Values) { [ordered]@{ name = $entry.name; header_has = $entry.header_has } })
    }
    $stageRegistry = [IO.Path]::Combine($script:Stage, '_기록.json')
    $stageJson = [IO.Path]::Combine($script:Stage, '자료목록.json')
    $stageMd = [IO.Path]::Combine($script:Stage, '자료목록.md')
    Write-FeedbackFile $stageRegistry ((Get-Utf8Json $registry) + "`n")
    Write-FeedbackFile $stageJson ((Get-Utf8Json $list) + "`n")
    Write-FeedbackFile $stageMd (Format-FeedbackList $files $script:Skipped)

    # 중복이나 변경 없는 재실행은 보관 중인 사본과 목록을 그대로 쓴다.
    $unchangedTime = $null
    if (-not $plan.changes.Count) { $unchangedTime = Get-UnchangedListTime $FeedbackRoot $registryPath $copyStage }
    if ($unchangedTime) { $list.made_at = $unchangedTime }
    else {
        Save-PendingOriginals $plan.changes $OriginalRoot
        Publish-FeedbackItem $copyStage $copyRoot -Directory
        Publish-FeedbackItem $stageRegistry $registryPath
        Publish-FeedbackItem $stageMd ([IO.Path]::Combine($FeedbackRoot, '자료목록.md'))
        Publish-FeedbackItem $stageJson ([IO.Path]::Combine($FeedbackRoot, '자료목록.json'))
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
    $registry = Read-FeedbackJson $registryPath
    $settings = Get-ColumnSettings $registry
    $headers = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($item in $registry.files) { $headers.Add($item.name, $item.header_has) }
    $tabs = [Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::Ordinal)
    $copyRoot = [IO.Path]::Combine($ManualRoot, '정리용')
    $previous = Read-FeedbackJson $timestampsPath
    foreach ($tabInfo in $previous.tabs) {
        if (-not (Test-SafeName $tabInfo.tab)) { throw [IO.IOException]::new('invalid_tab') }
        $tabs.Add($tabInfo.tab, @{
            name = $tabInfo.tab; kind = '매뉴얼'; source = $tabInfo.tab + '.csv'; header_has = $headers[$tabInfo.tab]
            path = [IO.Path]::Combine($OriginalRoot, $tabInfo.tab + '.csv'); old = $true
            copied_at = $tabInfo.copied_at; source_modified = $tabInfo.source_modified
        })
    }
    $changes = [Collections.Generic.List[object]]::new()
    foreach ($file in $incoming) {
        $data = Read-FeedbackInput $file.path $script:RequestedHeader -ManualOnly
        if ($data.reason) { Add-Skipped $file.source '매뉴얼' $data.reason; continue }
        $name = Get-ManualTabName $file.source
        if (-not (Test-SafeName $name)) { Stop-Feedback 'prep_error' '파일 이름에서 탭 이름을 정할 수 없습니다. 탭 이름을 직접 알려 주세요.' }
        $destination = [IO.Path]::Combine($OriginalRoot, $name + '.csv')
        $file.name = $name
        $file.kind = '매뉴얼'
        $file.hash = $data.hash
        $file.header_has = $script:RequestedHeader
        $file.destination = $destination
        $file.copied_at = [DateTimeOffset]::Now.ToString('o', $script:Invariant)
        $file.source_modified = [IO.File]::GetLastWriteTimeUtc($file.path).ToString('o', $script:Invariant)
        if ([IO.File]::Exists($destination) -or $tabs.ContainsKey($name)) { $file.archive = $destination }
        $tabs[$name] = $file
        $changes.Add($file)
    }
    $result = [ordered]@{ manual = $Manual; tabs = @() }
    if (-not $changes.Count) { return $result }

    Start-FeedbackStage $OriginalRoot
    $copyStage = [IO.Path]::Combine($script:Stage, '정리용')
    $tabTimes = [Collections.Generic.List[object]]::new()
    $tabResults = @(foreach ($entry in $tabs.Values) {
        $data = Get-VerifiedInput $entry -ManualOnly
        if ($data.reason) { Add-Skipped $entry.source '매뉴얼' $data.reason; continue }
        $leaf = $entry.name + '.md'
        $copy = New-FeedbackCopy $entry $data $settings ([IO.Path]::Combine($copyRoot, $leaf))
        $metadata = $copy.metadata
        Write-FeedbackFile ([IO.Path]::Combine($copyStage, $leaf)) $copy.text
        $tabTimes.Add([ordered]@{
            tab = $entry.name; copied_at = $entry.copied_at; source_modified = $entry.source_modified
            sha256 = $metadata.sha256; rows = $metadata.rows
        })
        if (-not $entry.old) {
            [ordered]@{
                tab = $entry.name; copy = $metadata.copy; rows = $metadata.rows; dropped = $metadata.dropped
                copied_at = $entry.copied_at; masked = $metadata.masked
            }
        }
    })
    $registry = [ordered]@{
        drop_columns = $settings.drop_columns; keep_columns = $settings.keep_columns
        files = @(foreach ($entry in $tabs.Values) { [ordered]@{ name = $entry.name; header_has = $entry.header_has } })
    }
    $stageRegistry = [IO.Path]::Combine($script:Stage, '_기록.json')
    $stageTimes = [IO.Path]::Combine($script:Stage, '읽은때.json')
    Write-FeedbackFile $stageRegistry ((Get-Utf8Json $registry) + "`n")
    Write-FeedbackFile $stageTimes ((Get-Utf8Json ([ordered]@{ tabs = $tabTimes.ToArray() })) + "`n")
    Save-PendingOriginals $changes $OriginalRoot -ManualOnly
    Publish-FeedbackItem $copyStage $copyRoot -Directory
    Publish-FeedbackItem $stageRegistry $registryPath
    Publish-FeedbackItem $stageTimes $timestampsPath
    $result.tabs = $tabResults
    return $result
}

$script:NewDirectories = [Collections.Generic.List[string]]::new()
$script:Undo = [Collections.Generic.List[object]]::new()
$script:Stage = $null
$script:RequestedHeader = $null
if ($script:Supplied.ContainsKey('HeaderHas')) { $script:RequestedHeader = $HeaderHas }
$lock = $null
$payload = $null
$exitCode = 2
try {
    if ($args.Count -or [Array]::IndexOf(@('prep', 'list', 'manual'), $Action) -lt 0) {
        Stop-Feedback 'prep_error' '정리, 자료 목록 보기, 매뉴얼 중 어떤 작업인지 확인해 주세요.'
    }
    if (-not $WorkDir) { Stop-Feedback 'workdir_missing' '업무 폴더를 찾지 못했습니다.' }
    $script:Root = Get-FullFilePath $WorkDir
    if (-not [IO.Directory]::Exists($script:Root)) { Stop-Feedback 'workdir_missing' '업무 폴더를 찾지 못했습니다.' }
    if ($Action.Equals('manual', $script:Ordinal)) {
        if (-not (Test-SafeName $Manual)) { Stop-Feedback 'manual_name_invalid' '매뉴얼 이름을 확인해 주세요.' }
        $target = [IO.Path]::Combine($script:Root, '지식', '매뉴얼', $Manual)
        $originalRoot = [IO.Path]::Combine($target, '원본')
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
        $originalRoot = [IO.Path]::Combine($target, '원본')
    }
    Assert-LocalPath $originalRoot
    if ($Action.Equals('list', $script:Ordinal)) {
        $payload = Get-FeedbackList $target $originalRoot
    } else {
        Add-FeedbackDirectory $originalRoot
        $lock = Open-FeedbackLock ([IO.Path]::Combine($originalRoot, '_작업중.lock'))
        if ($Action.Equals('prep', $script:Ordinal)) { $payload = Invoke-FeedbackPrep $target $originalRoot $createdSession }
        else { $payload = Invoke-FeedbackManual $target $originalRoot }
    }
    $exitCode = if ($script:Skipped.Count) { 1 } else { 0 }
} catch {
    Restore-FeedbackItems
    if (-not $script:Failure) {
        $script:Failure = @{
            code = 'prep_error'; message = '파일을 정리하다 멈췄습니다. 파일이 열려 있거나 저장할 수 없는 위치인지 확인해 주세요.'
        }
    }
} finally {
    if ($script:Stage -and -not $script:Left.Count) {
        try { if ([IO.Directory]::Exists($script:Stage)) { [IO.Directory]::Delete($script:Stage, $true) } }
        catch {
            $script:Left.Add([ordered]@{ source = $null; current = Get-RelativeFilePath $script:Stage })
        }
    }
    if ($lock) { $lock.Dispose() }
    for ($index = $script:NewDirectories.Count - 1; $index -ge 0; $index--) {
        try { [IO.Directory]::Delete($script:NewDirectories[$index], $false) }
        catch [IO.IOException] { } # 저장된 결과가 있는 폴더는 그대로 둔다.
        catch [UnauthorizedAccessException] { }
    }
}

if ($script:Left.Count) {
    if ($exitCode -eq 2) {
        $script:Failure = @{ code = 'prep_error'; message = '정리하다 멈췄습니다. 제자리로 돌리지 못한 파일의 위치를 확인해 주세요.' }
    }
}
$message = '자료를 정리했습니다.'
if ($exitCode -eq 1) { $message = '읽을 수 있는 자료를 정리했습니다. 못 읽은 파일과 할 일을 확인해 주세요.' }
elseif ($exitCode -eq 2) { $message = $script:Failure.message }
$result = [ordered]@{ ok = $exitCode -lt 2; action = $Action; error = $script:Failure.code; message = $message }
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
