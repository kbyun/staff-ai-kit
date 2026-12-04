$script:NoticeUtf8 = New-Object Text.UTF8Encoding($false, $true)
$script:NoticeInvariant = [Globalization.CultureInfo]::InvariantCulture
$script:NoticeKorean = [Globalization.CultureInfo]::GetCultureInfo('ko-KR')
$script:NoticeStringDate = (Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')
$script:NoticeId = '^[0-9A-Za-z가-힣][0-9A-Za-z가-힣_-]{0,39}\z'
$script:NoticeBlank = '^[0-9A-Za-z가-힣_]{1,20}\z'
$script:NoticeWhen = '^(?<base>D|끝)(?<offset>0|[+-][0-9]+)(?: (?:[01][0-9]|2[0-3]):[0-5][0-9])?\z'
$script:NoticeDateTokens = [regex]'yyyy|yy|MM|dd|요일명|요일|M|d|[A-Za-z]'
$script:NoticePrivateShape = [regex]'(?:\+82|0)\d{1,2}[ .)-]*\d{3,4}[ .-]*\d{4}|[^\s@]+@[^\s@]+\.[^\s@]+|\d{6}[- ]?[1-8]\d{6}'

function Stop-Notice {
    param([string]$Code, [string]$Message)
    $failure = New-Object InvalidOperationException($Message)
    $failure.Data['notice_code'] = $Code
    throw $failure
}

function New-NoticeMap {
    return ,([Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal))
}

function Get-NoticeField {
    param($Object, [string]$Name, $Default = $null)
    if ($Object -is [Collections.Generic.IDictionary[string,object]]) {
        if ($Object.ContainsKey($Name)) { return ,$Object[$Name] }
    } elseif ($Object -is [Collections.IDictionary]) {
        foreach ($key in $Object.psbase.Keys) {
            if ($key -is [string] -and [string]::Equals($key, $Name, [StringComparison]::Ordinal)) {
                return ,$Object[$key]
            }
        }
    }
    if ($Object -is [pscustomobject]) {
        $field = $Object.PSObject.Properties[$Name]
        if ($null -ne $field -and [string]::Equals($field.Name, $Name, [StringComparison]::Ordinal)) { return ,$field.Value }
    }
    return ,$Default
}

function Test-NoticeObject {
    param($Value)
    return ($Value -is [pscustomobject] -or $Value -is [Collections.IDictionary])
}

function Test-NoticeInt {
    param($Value, $Min, $Max)
    return (($Value -is [int] -or $Value -is [long]) -and $Value -ge $Min -and $Value -le $Max)
}

function Test-NoticeString {
    param($Value, [int]$Min, [int]$Max)
    return ($Value -is [string] -and $Value.Length -ge $Min -and $Value.Length -le $Max)
}

function Test-NoticeTarget {
    param($Value)
    return ((Test-NoticeString $Value 1 30) -and [string]::Equals($Value, $Value.Trim(), [StringComparison]::Ordinal) -and $Value -cnotmatch '[\p{Cc}|,→{}]')
}

function Get-NoticeSorted {
    param([string[]]$Names)
    [Array]::Sort($Names, [StringComparer]::Ordinal)
    return $Names
}

function Get-NoticeFileNamePart {
    param([string]$Name)
    $safe = $Name -creplace '[^0-9A-Za-z가-힣_-]', '_'
    return $safe.Substring(0, [Math]::Min(30, $safe.Length))
}

function Test-NoticeCloudReparseTag {
    param([uint32]$Tag)
    # IO_REPARSE_TAG_CLOUD ... CLOUD_F와 이전 OneDrive 태그.
    return (($Tag -band 4294905855) -eq 2415919130 -or $Tag -eq 2147483681)
}

function Get-NoticeReparseTag {
    param([string]$Path)
    if ($null -eq ('StaffNoticeFileTag' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Runtime.InteropServices;

public static class StaffNoticeFileTag {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct FindData {
        public uint Attributes;
        public System.Runtime.InteropServices.ComTypes.FILETIME CreationTime, AccessTime, WriteTime;
        public uint SizeHigh, SizeLow, ReparseTag, Reserved;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string ShortName;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern IntPtr FindFirstFileW(string path, out FindData data);

    [DllImport("kernel32.dll")]
    private static extern bool FindClose(IntPtr handle);

    public static uint Read(string path) {
        FindData data;
        IntPtr handle = FindFirstFileW(path, out data);
        if (handle == new IntPtr(-1)) throw new IOException("Cannot read reparse tag.");
        try {
            return (data.Attributes & 0x400) != 0 ? data.ReparseTag : 0;
        } finally {
            FindClose(handle);
        }
    }
}
'@
    }
    return [StaffNoticeFileTag]::Read($Path)
}

function Assert-NoticePathAttributes {
    param([string]$Path, [IO.FileAttributes]$Attributes)
    if (-not ($Attributes -band [IO.FileAttributes]::ReparsePoint)) { return }
    if ($env:OS -eq 'Windows_NT' -and (Test-NoticeCloudReparseTag (Get-NoticeReparseTag $Path))) { return }
    Stop-Notice 'path_invalid' '바로가기 대신 업무 폴더 안에 있는 파일이나 폴더를 골라 주세요.'
}

function Resolve-NoticePath {
    param([string]$Relative, [string[]]$AllowedRoots = @('지식','기관설정','내설정','결과'))
    $parts = $Relative -split '[\\/]'
    if ([Array]::IndexOf($AllowedRoots, $parts[0]) -lt 0) {
        Stop-Notice 'path_invalid' '업무 폴더 안에서 지정된 파일이나 폴더를 골라 주세요.'
    }
    $path = $script:NoticeRoot
    Assert-NoticePathAttributes $path ([IO.File]::GetAttributes($path))
    foreach ($part in $parts) {
        if ($part -match '^\s*$|^\.{1,2}$|[:*?"<>|\p{Cc}]' -or -not [string]::Equals($part, $part.Trim(), [StringComparison]::Ordinal) -or
            $part.EndsWith('.', [StringComparison]::Ordinal) -or $part -match '^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|\z)') {
            Stop-Notice 'path_invalid' '파일이나 폴더 이름에 쓸 수 없는 글자가 있습니다.'
        }
        $path = Join-Path $path $part
        try { $attributes = [IO.File]::GetAttributes($path) }
        catch [IO.FileNotFoundException] { continue }
        catch [IO.DirectoryNotFoundException] { continue }
        Assert-NoticePathAttributes $path $attributes
    }
    return $path
}

function Read-NoticeText {
    param([string]$Path, [switch]$AllowCp949)
    ConvertFrom-NoticeBytes ([IO.File]::ReadAllBytes($Path)) -AllowCp949:$AllowCp949
}

function ConvertFrom-NoticeBytes {
    param([byte[]]$Bytes, [switch]$AllowCp949, [switch]$PreserveText)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        $value = $script:NoticeUtf8.GetString($bytes, 3, $bytes.Length - 3)
    } elseif ($bytes.Length -ge 2 -and (($bytes[0] -eq 255 -and $bytes[1] -eq 254) -or
                                       ($bytes[0] -eq 254 -and $bytes[1] -eq 255))) {
        $encoding = [Text.UnicodeEncoding]::new(($bytes[0] -eq 254), $false, $true)
        $value = $encoding.GetString($bytes, 2, $bytes.Length - 2)
    } else {
        try { $value = $script:NoticeUtf8.GetString($bytes) }
        catch [Text.DecoderFallbackException] {
            if (-not $AllowCp949) { throw }
            if ('System.Text.CodePagesEncodingProvider' -as [type]) {
                [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
            }
            $encoding = [Text.Encoding]::GetEncoding(949, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
            $value = $encoding.GetString($bytes)
        }
    }
    if ($PreserveText) { return $value }
    return (ConvertTo-NoticeNormalizedText $value)
}

function ConvertTo-NoticeNormalizedText {
    param([string]$Value)
    return (($Value -replace '\r\n?', "`n").Normalize([Text.NormalizationForm]::FormC))
}

function Update-NoticeValueText {
    param($Values)
    foreach ($field in $Values.PSObject.Properties) {
        if ($field.Value -is [string]) { $field.Value = ConvertTo-NoticeNormalizedText $field.Value }
    }
}

function Read-NoticeJson {
    param([string]$Path)
    ConvertFrom-NoticeJson (Read-NoticeText $Path)
}

function ConvertFrom-NoticeJson {
    param([string]$Value)
    if ($value -notmatch '^\s*\{') { throw 'JSON 파일의 첫 글자는 { 이어야 합니다.' }
    # JSON 변환기가 잘못된 서로게이트를 대체 문자로 바꾸기 전에 검사한다.
    $escapes = '(?i)\\(?:uD[89AB][0-9A-F]{2}\\uD[CDEF][0-9A-F]{2}|u(?<unpaired>D[89A-F][0-9A-F]{2})|u[0-9A-F]{4}|[^u])'
    foreach ($escape in [regex]::Matches($Value, $escapes)) {
        if ($escape.Groups['unpaired'].Success) { throw 'JSON 파일에 짝이 맞지 않는 유니코드 글자가 있습니다.' }
    }
    if ($script:NoticeStringDate) { return (ConvertFrom-Json -InputObject $value -DateKind String) }
    return (ConvertFrom-Json -InputObject $value)
}

function Write-NoticeFile {
    param([string]$Path, [string]$Text, [switch]$CreateOnly)
    $temp = "$Path.$([Guid]::NewGuid().ToString('N')).tmp"
    try {
        [IO.File]::WriteAllText($temp, $Text, $script:NoticeUtf8)
        if (-not $CreateOnly -and [IO.File]::Exists($Path)) {
            [IO.File]::Replace($temp, $Path, "$temp.bak")
        } else {
            [IO.File]::Move($temp, $Path)
        }
    } finally {
        [IO.File]::Delete($temp)
        [IO.File]::Delete("$temp.bak")
    }
}

function Write-NoticeFiles {
    param($Files, [string]$CreateOnly)
    $batch = [Collections.Generic.List[object]]::new()
    $completed = $false
    try {
        foreach ($file in $Files.Keys) {
            if ([IO.Directory]::Exists($file)) {
                Stop-Notice 'path_invalid' '결과 파일을 저장할 자리에 같은 이름의 폴더가 있습니다.'
            }
            $temp = "$file.$([Guid]::NewGuid().ToString('N')).tmp"
            $batch.Add(@{ path = $file; temp = $temp; backup = "$temp.bak"; committed = $false; replaced = $false })
            [IO.File]::WriteAllText($temp, $Files[$file], $script:NoticeUtf8)
        }
        foreach ($entry in $batch) {
            if (-not [string]::Equals($entry.path, $CreateOnly, [StringComparison]::Ordinal) -and [IO.File]::Exists($entry.path)) {
                [IO.File]::Replace($entry.temp, $entry.path, $entry.backup)
                $entry.replaced = $true
            } else {
                [IO.File]::Move($entry.temp, $entry.path)
            }
            $entry.committed = $true
        }
        $completed = $true
    } finally {
        for ($index = $batch.Count - 1; $index -ge 0; $index--) {
            $entry = $batch[$index]
            if (-not $completed -and $entry.committed) {
                if ($entry.replaced) { [IO.File]::Replace($entry.backup, $entry.path, $entry.temp) }
                else { [IO.File]::Delete($entry.path) }
            }
            [IO.File]::Delete($entry.temp)
            [IO.File]::Delete($entry.backup)
        }
    }
}

function Write-NoticeJson {
    param([string]$Path, $Value, [switch]$CreateOnly)
    Write-NoticeFile $Path ((ConvertTo-Json -InputObject $Value -Depth 24) + "`n") -CreateOnly:$CreateOnly
}

function Get-NoticeHash {
    param([byte[]]$Bytes)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '').ToLowerInvariant()) }
    finally { $sha.Dispose() }
}

function Get-NoticeTextHash {
    param([string]$Text)
    Get-NoticeHash ($script:NoticeUtf8.GetBytes($Text))
}

function Get-NoticeSendText {
    param([string]$Text)
    return ([regex]::Replace($Text, '\A(?:[\p{Zs}\t]*\n)+|[ \t\n]+\z', ''))
}

function Test-NoticeBadChar {
    param([string]$Text)
    for ($index = 0; $index -lt $Text.Length; $index++) {
        $code = [int]$Text[$index]
        if ([char]::IsSurrogate($Text[$index])) {
            if (-not [char]::IsSurrogatePair($Text, $index)) { return $true }
            $code = [char]::ConvertToUtf32($Text, $index)
        }
        $category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($Text, $index)
        if ($category -eq 'PrivateUse' -or
            ($category -eq 'Control' -and $code -notin @(9,10)) -or
            ($category -eq 'Format' -and $code -notin @(0x200C,0x200D) -and ($code -lt 0xE0020 -or $code -gt 0xE007F))) {
            return $true
        }
        if ($code -gt 0xFFFF) { $index++ }
    }
    return $false
}

function ConvertTo-NoticeDate {
    param($Value)
    $date = [datetime]::MinValue
    if ($Value -is [string] -and $Value -cmatch '^[0-9]{4}-[0-9]{2}-[0-9]{2}\z' -and
        [datetime]::TryParseExact($Value, 'yyyy-MM-dd', $script:NoticeInvariant, [Globalization.DateTimeStyles]::None, [ref]$date)) {
        return $date
    }
    return $null
}

function Format-NoticeDate {
    param([datetime]$Date, [string]$Pattern)
    return $script:NoticeDateTokens.Replace($Pattern, {
        param($match)
        switch -CaseSensitive ($match.Value) {
            '요일명' { $script:NoticeKorean.DateTimeFormat.GetDayName($Date.DayOfWeek) }
            '요일' { $script:NoticeKorean.DateTimeFormat.GetDayName($Date.DayOfWeek).Substring(0,1) }
            { $_ -cin @('M','d') } { $Date.ToString(('%' + $_), $script:NoticeInvariant) }
            { $_ -cin @('yyyy','yy','MM','dd') } { $Date.ToString($_, $script:NoticeInvariant) }
            default { Stop-Notice 'bundle_invalid' '빈칸의 날짜 형식에 쓸 수 없는 영문 글자가 있습니다.' }
        }
    })
}

function ConvertTo-NoticeDateNumber {
    param([string]$Text)
    if (-not $Text) { return 0 }
    $number = 0
    foreach ($digit in $Text.ToCharArray()) {
        $number = $number * 10 + [Globalization.CharUnicodeInfo]::GetDecimalDigitValue($digit)
    }
    return $number
}

function Get-NoticeDateMatches {
    param([string]$Text)
    $digits = '\d{1,2}'
    $yearPattern = '(?<y>\d{4}|\d{2})'
    $weekday = '\s*[(（]\s*(?<w>[일월화수목금토])(?:요일)?\s*[)）]'
    $korean = "(?:${yearPattern}\s*년\s*)?(?<m>$digits)\s*월\s*(?<d>$digits)\s*일"
    $numeric = "${yearPattern}\s*(?<sep>[./-])\s*(?<m>$digits)\s*\k<sep>\s*(?<d>$digits)"
    $shortDate = "(?<m>$digits)\s*[./-]\s*(?<d>$digits)\.?$weekday"
    $ending = [regex]"\G\s*[~∼～-]\s*(?<tail>(?<d>$digits)\s*일?$weekday)"
    foreach ($match in [regex]::Matches($Text, "(?<!\d)(?:$korean(?:$weekday)?|$numeric(?!\d)(?:\.?(?:$weekday)|\.)?|$shortDate)")) {
        $month = ConvertTo-NoticeDateNumber $match.Groups['m'].Value
        $day = ConvertTo-NoticeDateNumber $match.Groups['d'].Value
        $year = ConvertTo-NoticeDateNumber $match.Groups['y'].Value
        $date = [pscustomobject]@{
            text = $match.Value; index = $match.Index; year = $year; month = $month; day = $day
            explicit_year = $match.Groups['y'].Success
            short_year = $match.Groups['y'].Length -eq 2
            weekday = $match.Groups['w'].Value; start = $null
        }
        $date
        if ($date.weekday) {
            $tail = $ending.Match($Text, $match.Index + $match.Length)
            if ($tail.Success) {
                [pscustomobject]@{
                    text = $tail.Groups['tail'].Value; index = $tail.Groups['tail'].Index
                    year = $year; month = $month; day = ConvertTo-NoticeDateNumber $tail.Groups['d'].Value
                    explicit_year = $date.explicit_year; short_year = $false
                    weekday = $tail.Groups['w'].Value; start = $date
                }
            }
        }
    }
}

function Resolve-NoticeDateMatch {
    param($Match, [datetime]$Base)
    $month = $Match.month
    $year = $Match.year
    if ($null -ne $Match.start) {
        $begin = Resolve-NoticeDateMatch $Match.start $Base
        if ($null -eq $begin) { return $null }
        $year = $begin.Year
        $month = $begin.Month
        if ($Match.day -lt $begin.Day) {
            if ($month -eq 12) { $month = 1; $year++ } else { $month++ }
        }
    } elseif ($Match.short_year) {
        $year = $Base.Year - ($Base.Year % 100) + $year
    } elseif (-not $Match.explicit_year) {
        $year = $Base.Year
    }
    if (-not $Match.explicit_year -and $null -eq $Match.start) {
        $monthStart = ConvertTo-NoticeDate ('{0:0000}-{1:00}-01' -f $year, $month)
        if ($null -ne $monthStart -and $Match.day -in (1..31)) {
            $distance = ($monthStart.AddDays($Match.day - 1) - $Base).Days
            if ([Math]::Abs($distance) -gt 183) { $year -= [Math]::Sign($distance) }
        }
    }
    return (ConvertTo-NoticeDate ('{0:0000}-{1:00}-{2:00}' -f $year, $month, $Match.day))
}

function Get-NoticeFinding {
    param([string]$Code, [string]$Level, [string]$Message, [string]$Text = '', [int]$Line = 0)
    return [ordered]@{ code = $Code; level = $Level; message = $Message; text = $Text; line = $Line; kept = $false }
}

function Get-NoticeMatches {
    param([string]$Text, [string]$Value, [switch]$Bounded)
    if (-not $Value) { return }
    $start = 0
    while ($start -le ($Text.Length - $Value.Length)) {
        $index = $Text.IndexOf($Value, $start, [StringComparison]::Ordinal)
        if ($index -lt 0) { break }
        $end = $index + $Value.Length
        if (-not $Bounded -or
            (-not ($index -gt 0 -and [char]::IsDigit($Value[0]) -and [char]::IsDigit($Text[$index - 1])) -and
             -not ($end -lt $Text.Length -and [char]::IsDigit($Value[$Value.Length - 1]) -and [char]::IsDigit($Text[$end])))) {
            $index
        }
        $start = $index + $Value.Length
    }
}

function Assert-NoticeBundle {
    param([bool]$Valid, [string]$Field)
    if (-not $Valid) { Stop-Notice 'bundle_invalid' "묶음.json의 「$Field」 값을 확인해 주세요." }
}

function Add-NoticeUnknownFields {
    param($Object, [string[]]$Allowed, [string]$Field, $Findings)
    foreach ($name in (Get-NoticeSorted @($Object.PSObject.Properties.Name))) {
        if ([Array]::IndexOf($Allowed, $name) -lt 0) {
            $Findings.Add((Get-NoticeFinding 'unknown_field' 'alert' "묶음.json의 「$Field$name」 항목은 쓰지 않습니다." $name))
        }
    }
}

function Test-NoticeValue {
    param($Value, [string]$Type)
    if ($Value -isnot [string]) { return $false }
    if ([string]::Equals($Value, '', [StringComparison]::Ordinal)) { return $true }
    if ($Type -ceq 'date') { return ($null -ne (ConvertTo-NoticeDate $Value)) }
    return ($Value.Length -le 500 -and $Value -cnotmatch '\{\{|\}\}' -and -not (Test-NoticeBadChar $Value))
}

function Get-NoticeBundlePaths {
    param([string]$Id, [switch]$Org)
    if ($Id -cnotmatch $script:NoticeId) { Stop-Notice 'bundle_invalid' '공지 묶음 이름을 확인해 주세요.' }
    $local = "지식/공지/템플릿/$Id"
    $shared = "기관설정/공지/템플릿/$Id"
    $localFound = -not $Org -and [IO.Directory]::Exists((Resolve-NoticePath $local))
    $sharedFound = [IO.Directory]::Exists((Resolve-NoticePath $shared))
    if ($localFound) { return @{ id = $Id; rel = $local; place = '지식'; other = $sharedFound } }
    if ($sharedFound -or $Org) { return @{ id = $Id; rel = $shared; place = '기관설정'; other = $false } }
    return @{ id = $Id; rel = $local; place = '지식'; other = $false }
}

function Get-NoticeBundleLocations {
    foreach ($place in @('지식','기관설정')) {
        $relative = "$place/공지/템플릿"
        $dir = Resolve-NoticePath $relative
        if (-not [IO.Directory]::Exists($dir)) { continue }
        $ids = @(Get-ChildItem -LiteralPath $dir -Directory | Where-Object { $_.Name -cmatch $script:NoticeId } | ForEach-Object Name)
        foreach ($id in (Get-NoticeSorted $ids)) {
            @{ id = $id; rel = "$relative/$id"; place = $place; other = $false }
        }
    }
}

function Read-NoticeBundleDefinition {
    param($Location, $Findings)
    $path = Resolve-NoticePath "$($Location.rel)/묶음.json"
    try {
        $definitionBytes = [IO.File]::ReadAllBytes($path)
        $data = ConvertFrom-NoticeJson (ConvertFrom-NoticeBytes $definitionBytes)
    }
    catch { Stop-Notice 'bundle_invalid' '묶음.json을 읽지 못했습니다. 공지 묶음의 설명 파일을 확인해 주세요.' }

    foreach ($name in @('format','id','name','work','source','source_sha256','created','source_values','blanks','messages')) {
        Assert-NoticeBundle ($null -ne (Get-NoticeField $data $name)) $name
    }
    Assert-NoticeBundle ($data.format -is [string] -and $data.format -ceq 'staff-notice-bundle/1') 'format'
    Assert-NoticeBundle ($data.id -is [string] -and [string]::Equals($data.id, $Location.id, [StringComparison]::Ordinal)) 'id'
    Assert-NoticeBundle (Test-NoticeString $data.name 1 60) 'name'
    Assert-NoticeBundle ($data.work -is [string] -and -not [string]::IsNullOrWhiteSpace($data.work)) 'work'
    Assert-NoticeBundle (Test-NoticeTimestamp $data.created) 'created'
    Assert-NoticeBundle ($data.source -is [string] -and ($data.source -creplace '\\','/') -cmatch ('^원본/' + [regex]::Escape($Location.id) + '/[0-9]{8}-[0-9]{6}\.txt\z')) 'source'
    Assert-NoticeBundle ($data.source_sha256 -is [string] -and $data.source_sha256 -cmatch '^[0-9a-f]{64}\z') 'source_sha256'
    Assert-NoticeBundle (Test-NoticeObject $data.source_values) 'source_values'
    Update-NoticeValueText $data.source_values
    Assert-NoticeBundle ($data.blanks -is [array]) 'blanks'
    Assert-NoticeBundle ($data.messages -is [array] -and $data.messages.Count -in (1..30)) 'messages'
    Add-NoticeUnknownFields $data @('format','id','name','work','source','source_sha256','created','source_values','base_date','end_date','blanks','messages') '' $Findings

    $types = New-NoticeMap
    $blankNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($blank in $data.blanks) {
        $name = Get-NoticeField $blank 'name'
        $type = Get-NoticeField $blank 'type'
        Assert-NoticeBundle ($name -is [string] -and $name -cmatch $script:NoticeBlank -and $blankNames.Add($name)) 'blanks.name'
        Assert-NoticeBundle ($type -cin @('date','text')) 'blanks.type'
        $types.Add($name, $type)
        $value = Get-NoticeField $data.source_values $name
        Assert-NoticeBundle ((Test-NoticeValue $value $type) -and ($type -cne 'date' -or -not [string]::Equals($value, '', [StringComparison]::Ordinal))) "source_values.$name"
        Add-NoticeUnknownFields $blank @('name','type') 'blanks.' $Findings
    }
    Add-NoticeUnknownFields $data.source_values @($types.Keys) 'source_values.' $Findings
    foreach ($name in @('base_date','end_date')) {
        $value = Get-NoticeField $data $name
        if ($null -ne $value) {
            Assert-NoticeBundle ($value -is [string] -and $types.ContainsKey($value) -and $types[$value] -ceq 'date') $name
        }
    }

    $numbers = [Collections.Generic.HashSet[int]]::new()
    foreach ($entry in $data.messages) {
        $no = Get-NoticeField $entry 'no'
        Assert-NoticeBundle ((Test-NoticeInt $no 1 99) -and $numbers.Add($no)) 'messages.no'
        Assert-NoticeBundle (Test-NoticeString (Get-NoticeField $entry 'title') 1 40) "$no.title"
        Assert-NoticeBundle (Test-NoticeTarget (Get-NoticeField $entry 'target')) "$no.target"
        $when = Get-NoticeField $entry 'when'
        $change = Get-NoticeField $entry 'change'
        if ($null -ne $when) {
            Assert-NoticeBundle ($when -is [string] -and $when -cmatch $script:NoticeWhen -and $null -eq $change) "$no.when"
            $dateKey = if ($Matches.base -ceq 'D') { 'base_date' } else { 'end_date' }
            Assert-NoticeBundle ($null -ne (Get-NoticeField $data $dateKey)) $dateKey
            $offset = 0
            Assert-NoticeBundle ([int]::TryParse($Matches.offset, [ref]$offset)) "$no.when"
        }
        if ($null -ne $change) { Assert-NoticeBundle ($change -is [string] -and $change.Trim().Length -gt 0) "$no.change" }
        $lines = Get-NoticeField $entry 'lines'
        Assert-NoticeBundle ($lines -is [array] -and $lines.Count -eq 2 -and
            (Test-NoticeInt $lines[0] 1 ([int]::MaxValue)) -and (Test-NoticeInt $lines[1] $lines[0] ([int]::MaxValue))) "$no.lines"
        $fills = Get-NoticeField $entry 'fills'
        Assert-NoticeBundle ($fills -is [array]) "$no.fills"
        Add-NoticeUnknownFields $entry @('no','title','target','when','change','lines','fills') "$no." $Findings
        foreach ($fill in $fills) {
            $name = Get-NoticeField $fill 'blank'
            Assert-NoticeBundle ($name -is [string] -and $types.ContainsKey($name)) "$no.fills.blank"
            $original = Get-NoticeField $fill 'original'
            Assert-NoticeBundle ($original -is [string] -and $original.Length -gt 0) "$no.fills.original"
            $fill.original = ConvertTo-NoticeNormalizedText $original
            $pattern = Get-NoticeField $fill 'format'
            if ($types[$name] -ceq 'date') {
                Assert-NoticeBundle ($pattern -is [string] -and $pattern.Length -gt 0) "$no.fills.format"
                $fill.format = ConvertTo-NoticeNormalizedText $pattern
                $null = Format-NoticeDate (ConvertTo-NoticeDate (Get-NoticeField $data.source_values $name)) $fill.format
            } else {
                Assert-NoticeBundle ($null -eq $fill.PSObject.Properties['format']) "$no.fills.format"
            }
            $occurrence = Get-NoticeField $fill 'occurrence'
            if ($occurrence -is [array]) {
                Assert-NoticeBundle ($occurrence.Count -gt 0) "$no.fills.occurrence"
                foreach ($number in $occurrence) {
                    Assert-NoticeBundle (Test-NoticeInt $number 1 ([int]::MaxValue)) "$no.fills.occurrence"
                }
            } else {
                Assert-NoticeBundle ($occurrence -is [string] -and $occurrence -ceq 'all') "$no.fills.occurrence"
            }
            Add-NoticeUnknownFields $fill @('blank','format','original','occurrence') "$no.fills." $Findings
        }
    }
    return @{ data = $data; types = $types; sha256 = Get-NoticeHash $definitionBytes }
}

function Test-NoticeTimestamp {
    param($Value)
    if ($Value -is [datetimeoffset]) { return $true }
    if ($Value -is [datetime]) { return ($Value.Kind -ne [DateTimeKind]::Unspecified) }
    $time = [datetimeoffset]::MinValue
    return ($Value -is [string] -and $Value -cmatch '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,7})?(?:Z|[+-]\d{2}:\d{2})\z' -and
        [datetimeoffset]::TryParse($Value, $script:NoticeInvariant, [Globalization.DateTimeStyles]::None, [ref]$time))
}

function Get-NoticeTemplateSlot {
    param($Fill)
    $name = $Fill.blank
    if ($Fill.format) { $name += '|' + $Fill.format }
    return ('{{' + $name + '}}')
}

function Expand-NoticeTemplate {
    param([string]$Text, $Values, $Fills, [switch]$Preview, $Spans)
    if (-not $Fills) { return $Text }
    $slots = New-NoticeMap
    foreach ($fill in $Fills) { $slots[(Get-NoticeTemplateSlot $fill)] = $fill }
    $tokens = @($slots.Keys | Sort-Object -Property { $_.Length } -Descending | ForEach-Object { [regex]::Escape($_) })
    $offset = @{ delta = 0 }
    return [regex]::Replace($Text, ($tokens -join '|'), {
        param($match)
        $fill = $slots[$match.Value]
        $name = $fill.blank
        if ($Preview) { return "【$name】" }
        $value = Get-NoticeField $Values $name
        $date = $null
        if ($null -eq $value -or [string]::Equals($value, '', [StringComparison]::Ordinal)) { $rendered = '{{' + $name + '}}' }
        elseif ($fill.format) {
            $date = ConvertTo-NoticeDate $value
            $rendered = if ($null -eq $date) { '{{' + $name + '}}' } else { Format-NoticeDate $date $fill.format }
        } else { $rendered = $value }
        if ($null -ne $Spans) {
            $Spans.Add(@{ index = $match.Index + $offset.delta; text = $rendered; fill = $fill; date = $date })
            $offset.delta += $rendered.Length - $match.Length
        }
        return $rendered
    })
}

function New-NoticeTemplate {
    param($Entry, [string]$Original, $Values, $Findings)
    if ($Original.Contains('{{') -or $Original.Contains('}}')) {
        Stop-Notice 'brace_in_source' "원본의 $($Entry.no)번 글에 두 겹 중괄호가 있습니다."
    }
    $slots = [Collections.Generic.List[object]]::new()
    foreach ($fill in $Entry.fills) {
        $value = Get-NoticeField $Values $fill.blank
        if ($fill.format) {
            $value = Format-NoticeDate (ConvertTo-NoticeDate $value) $fill.format
        }
        if (-not [string]::Equals($value, $fill.original, [StringComparison]::Ordinal)) {
            Stop-Notice 'fill_value_mismatch' "$($Entry.no)번 글의 「$($fill.blank)」에 적은 원래 글자와 원본 회차 값이 다릅니다."
        }
        $indices = @(Get-NoticeMatches $Original $fill.original)
        $numbers = if ($fill.occurrence -ceq 'all') {
            for ($number = 1; $number -le $indices.Count; $number++) { $number }
        } else { $fill.occurrence }
        if ($indices.Count -eq 0) { Stop-Notice 'fill_not_found' "원본의 $($Entry.no)번 글에서 「$($fill.blank)」 자리를 찾지 못했습니다." }
        foreach ($number in $numbers) {
            if ($number -gt $indices.Count) { Stop-Notice 'fill_not_found' "$($Entry.no)번 글에서 「$($fill.blank)」의 $number 번째 자리가 없습니다." }
            $slots.Add(@{ index = $indices[$number - 1]; length = $fill.original.Length; token = Get-NoticeTemplateSlot $fill })
        }
    }

    $cursor = 0
    $builder = [Text.StringBuilder]::new()
    $outside = [Collections.Generic.List[string]]::new()
    foreach ($slot in ($slots | Sort-Object -Property { $_.index })) {
        if ($slot.index -lt $cursor) { Stop-Notice 'fill_overlap' "$($Entry.no)번 글에서 빈칸 자리가 서로 겹칩니다." }
        $literal = $Original.Substring($cursor, $slot.index - $cursor)
        $outside.Add($literal)
        $null = $builder.Append($literal).Append($slot.token)
        $cursor = $slot.index + $slot.length
    }
    $outside.Add($Original.Substring($cursor))
    $null = $builder.Append($outside[$outside.Count - 1])
    foreach ($match in $script:NoticePrivateShape.Matches($Original)) {
        if (-not ($slots | Where-Object { $_.index -le $match.Index -and ($_.index + $_.length) -ge ($match.Index + $match.Length) } | Select-Object -First 1)) {
            Stop-Notice 'source_private_shape' "$($Entry.no)번 원본에 연락처나 주민번호처럼 보이는 내용이 있습니다. 해당 글자 전체를 빈칸으로 지정하거나 원본에서 지워 주세요."
        }
    }
    $template = $builder.ToString()
    if (-not [string]::Equals((Expand-NoticeTemplate $template $Values $Entry.fills), $Original, [StringComparison]::Ordinal)) {
        Stop-Notice 'roundtrip_mismatch' "$($Entry.no)번 글의 빈칸을 원래 값으로 채운 결과가 원본과 다릅니다."
    }
    foreach ($part in $outside) {
        foreach ($date in (Get-NoticeDateMatches $part)) {
            $Findings.Add((Get-NoticeFinding 'unblanked_date' 'alert' "$($Entry.no)번 글의 「$($date.text)」도 회차마다 바뀌나요?" $date.text))
        }
    }
    foreach ($name in (Get-NoticeSorted @($Values.PSObject.Properties.Name))) {
        $value = Get-NoticeField $Values $name
        if ($value -is [string] -and $value.Length -ge 2) {
            foreach ($part in $outside) {
                if ($part.IndexOf($value, [StringComparison]::Ordinal) -ge 0) {
                    $Findings.Add((Get-NoticeFinding 'unblanked_value' 'alert' "$($Entry.no)번 글의 「$value」도 회차마다 바뀌나요?" $value))
                    break
                }
            }
        }
    }
    return $template
}

function Get-NoticeBundle {
    param($Location, [switch]$Build)
    $findings = [Collections.Generic.List[object]]::new()
    $messages = [Collections.Generic.List[object]]::new()
    $templates = @{}
    $definition = $null
    if ($Location.other) {
        $findings.Add((Get-NoticeFinding 'org_bundle_also_exists' 'alert' '기관에도 같은 이름의 공지 묶음이 있어 직원이 만든 묶음을 씁니다.'))
    }
    try {
        $definition = Read-NoticeBundleDefinition $Location $findings
        $data = $definition.data
        $source = Resolve-NoticePath "$($Location.place)/공지/$($data.source)"
        if (-not [IO.File]::Exists($source)) { Stop-Notice 'source_missing' '묶음의 공지 원본 파일을 찾지 못했습니다.' }
        $sourceBytes = [IO.File]::ReadAllBytes($source)
        if (-not [string]::Equals((Get-NoticeHash $sourceBytes), $data.source_sha256, [StringComparison]::Ordinal)) {
            Stop-Notice 'source_changed' '공지 원본이 등록할 때와 달라졌습니다. 새 원본으로 다시 등록해 주세요.'
        }
        $lines = (ConvertFrom-NoticeBytes $sourceBytes).Split([char]10)
        foreach ($entry in ($data.messages | Sort-Object -Property no)) {
            $no = [int]$entry.no
            try {
                Assert-NoticeBundle ($entry.lines[1] -le $lines.Length) "$no.lines"
                $first = [int]$entry.lines[0] - 1
                $length = [int]$entry.lines[1] - $first
                $original = Get-NoticeSendText ([string]::Join("`n", $lines, $first, $length))
                $text = New-NoticeTemplate $entry $original $data.source_values $findings
                $file = Resolve-NoticePath ('{0}/{1:00}.txt' -f $Location.rel, $no)
                $templates[$no] = @{ text = $text; path = $file; entry = $entry }
                $blankNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                $messages.Add([ordered]@{
                    no = $no; title = $entry.title; target = $entry.target; when = $entry.when; change = $entry.change
                    blanks = @($entry.fills | ForEach-Object { if ($blankNames.Add($_.blank)) { $_.blank } })
                    preview = Expand-NoticeTemplate $text $null $entry.fills -Preview
                })
                if (-not $Build) {
                    if (-not [IO.File]::Exists($file)) { Stop-Notice 'template_missing' "$no 번 템플릿 파일을 찾지 못했습니다." }
                    if (-not [string]::Equals((Get-NoticeHash ([IO.File]::ReadAllBytes($file))), (Get-NoticeTextHash $text), [StringComparison]::Ordinal)) {
                        Stop-Notice 'template_edited' "$no 번 템플릿 파일이 달라졌습니다. 원본으로 다시 만들어 주세요."
                    }
                }
            } catch {
                $code = $_.Exception.Data['notice_code']
                if (-not $code) { throw }
                $findings.Add((Get-NoticeFinding $code 'block' $_.Exception.Message))
            }
        }
        $dir = Resolve-NoticePath $Location.rel
        foreach ($name in (Get-NoticeSorted @((Get-ChildItem -LiteralPath $dir -File -Filter '*.txt').Name))) {
            if ($name -cmatch '^([0-9]{2})\.txt\z' -and [int]$Matches[1] -notin $data.messages.no) {
                $findings.Add((Get-NoticeFinding 'orphan_template' 'alert' "묶음 설명에 없는 템플릿 파일 「$name」이 있습니다." $name))
            }
        }
    } catch {
        $code = $_.Exception.Data['notice_code']
        if (-not $code) { throw }
        $findings.Add((Get-NoticeFinding $code 'block' $_.Exception.Message))
    }
    $blocked = 'block' -cin @($findings | ForEach-Object { $_.level })
    if ($Build -and -not $blocked) {
        $files = [ordered]@{}
        foreach ($message in $messages) {
            $template = $templates[$message.no]
            if (-not [IO.File]::Exists($template.path) -or
                -not [string]::Equals((Get-NoticeHash ([IO.File]::ReadAllBytes($template.path))), (Get-NoticeTextHash $template.text), [StringComparison]::Ordinal)) {
                $files.Add($template.path, $template.text)
            }
        }
        Write-NoticeFiles $files
        return (Get-NoticeBundle $Location)
    }
    $hash = if (-not $blocked) {
        $hashes = @($definition.sha256, $definition.data.source_sha256)
        foreach ($no in ($templates.Keys | Sort-Object)) {
            $hashes += Get-NoticeTextHash $templates[$no].text
        }
        Get-NoticeTextHash ($hashes -join "`n")
    }
    return @{ definition = $definition; templates = $templates; findings = $findings.ToArray(); messages = $messages.ToArray(); blocked = $blocked; location = $Location; sha256 = $hash }
}

function Get-NoticeWorkBundles {
    param([string]$WorkName)
    foreach ($location in (Get-NoticeBundleLocations)) {
        $path = Resolve-NoticePath "$($location.rel)/묶음.json"
        try { $data = Read-NoticeJson $path }
        catch { continue }
        if ([string]::Equals((Get-NoticeField $data 'work'), $WorkName, [StringComparison]::Ordinal)) { $location }
    }
}

function Get-NoticeWorkBlanks {
    param($Locations)
    $types = New-NoticeMap
    $spellings = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($location in $Locations) {
        $definition = Read-NoticeBundleDefinition $location ([Collections.Generic.List[object]]::new())
        foreach ($name in $definition.types.Keys) {
            if ($spellings.ContainsKey($name) -and -not [string]::Equals($spellings[$name], $name, [StringComparison]::Ordinal)) {
                Stop-Notice 'blank_name_conflict' "여러 묶음에서 「$name」의 영문 대소문자를 다르게 적었습니다. 같은 이름으로 맞춰 주세요."
            }
            $spellings[$name] = $name
            if ($types.ContainsKey($name) -and -not [string]::Equals($types[$name], $definition.types[$name], [StringComparison]::Ordinal)) {
                Stop-Notice 'blank_type_conflict' "「$name」을 한 공지에서는 날짜로, 다른 공지에서는 글로 등록했습니다. 빈칸 종류를 맞춰 주세요."
            }
            $types[$name] = $definition.types[$name]
        }
    }
    return ,$types
}

function Read-NoticeSession {
    param([string]$Id, $Types, [ref]$Sha256)
    if ($Id -cnotmatch $script:NoticeId) { Stop-Notice 'session_invalid' '회차 이름을 확인해 주세요.' }
    $path = Resolve-NoticePath "지식/공지/회차/$Id.json"
    if (-not [IO.File]::Exists($path)) { Stop-Notice 'session_missing' '회차 값 파일을 찾지 못했습니다.' }
    try {
        $bytes = [IO.File]::ReadAllBytes($path)
        $data = ConvertFrom-NoticeJson (ConvertFrom-NoticeBytes $bytes)
        if ($null -ne $Sha256) { $Sha256.Value = Get-NoticeHash $bytes }
    }
    catch { Stop-Notice 'session_invalid' '회차 값 파일을 읽을 수 없습니다.' }
    if ($data.format -cne 'staff-notice-session/1' -or $data.id -isnot [string] -or
        -not [string]::Equals($data.id, $Id, [StringComparison]::Ordinal) -or
        $data.work -isnot [string] -or -not $data.work.Trim() -or -not (Test-NoticeObject $data.values) -or
        -not (Test-NoticeTimestamp $data.updated)) {
        Stop-Notice 'session_invalid' '회차 값 파일의 이름, 업무와 형식을 확인해 주세요.'
    }
    Update-NoticeValueText $data.values
    foreach ($name in $data.values.PSObject.Properties.Name) {
        $type = 'text'
        if ($null -ne $Types -and $Types.ContainsKey($name)) { $type = $Types[$name] }
        if (-not (Test-NoticeValue (Get-NoticeField $data.values $name) $type)) {
            Stop-Notice 'session_invalid' "회차 값 파일의 「$name」을 확인해 주세요."
        }
    }
    return $data
}

function Find-NoticePrevious {
    param([string]$WorkName, [string]$DateKey, [datetime]$Before, [string]$ExcludeId)
    if (-not $DateKey) { return }
    $path = Resolve-NoticePath '지식/공지/회차'
    if (-not [IO.Directory]::Exists($path)) { return }
    $best = $null
    $bestDate = [datetime]::MinValue
    $ids = @((Get-ChildItem -LiteralPath $path -File -Filter '*.json').BaseName)
    foreach ($id in (Get-NoticeSorted $ids)) {
        if ($id -cnotmatch $script:NoticeId -or [string]::Equals($id, $ExcludeId, [StringComparison]::Ordinal)) { continue }
        try { $entry = Read-NoticeSession $id $null }
        catch {
            if ($_.Exception.Data['notice_code'] -cne 'session_invalid') { throw }
            continue
        }
        if (-not [string]::Equals($entry.work, $WorkName, [StringComparison]::Ordinal)) { continue }
        $date = ConvertTo-NoticeDate (Get-NoticeField $entry.values $DateKey)
        if ($null -ne $date -and $date -lt $Before -and ($null -eq $best -or $date -gt $bestDate)) {
            $bestDate = $date
            $best = @{ id = $entry.id; values = $entry.values; date = $date }
        }
    }
    return $best
}

function Get-NoticeRoomSettings {
    $path = Resolve-NoticePath '기관설정/카톡/방목록.json'
    $rooms = New-NoticeMap
    $settings = @{ enabled = $false; max_chars = 1500; max_rooms = 8; rooms = $rooms }
    if (-not [IO.File]::Exists($path)) { return $settings }

    try { $data = Read-NoticeJson $path }
    catch { Stop-Notice 'room_settings_invalid' '기관의 카톡 방 목록을 읽지 못했습니다. 관리자에게 문의해 주세요.' }
    $settings.enabled = Get-NoticeField $data 'notice_send_enabled' $false
    $settings.max_chars = Get-NoticeField $data 'notice_max_chars' 1500
    $settings.max_rooms = Get-NoticeField $data 'notice_max_rooms' 8
    if ($settings.enabled -isnot [bool] -or -not (Test-NoticeInt $settings.max_chars 100 2000) -or
        -not (Test-NoticeInt $settings.max_rooms 1 8) -or $data.rooms -isnot [array]) {
        Stop-Notice 'room_settings_invalid' '기관의 카톡 방 목록에서 공지 설정을 확인해 주세요.'
    }
    foreach ($room in $data.rooms) {
        $allowed = Get-NoticeField $room 'notice' $false
        $name = Get-NoticeField $room 'notice_name'
        if ($allowed -isnot [bool] -or ($allowed -and $null -eq $name)) {
            Stop-Notice 'room_settings_invalid' '기관의 카톡 방 목록에서 공지 허용과 알릴 곳을 확인해 주세요.'
        }
        if ($null -eq $name) { continue }
        if (-not (Test-NoticeTarget $name) -or $rooms.ContainsKey($name) -or
            $room.name -isnot [string] -or -not $room.name.Trim() -or
            -not (Test-NoticeInt $room.members 1 ([int]::MaxValue))) {
            Stop-Notice 'room_settings_invalid' '기관의 카톡 방 목록에서 알릴 곳, 방 이름과 등록 인원을 확인해 주세요.'
        }
        $rooms.Add($name, @{ name = $room.name; members = $room.members; allowed = $allowed })
    }
    return $settings
}

function Get-NoticeTargetState {
    param($TargetType, [string]$Name, $Settings)
    $room = $null
    $members = $null
    $status = 'person'
    if ($TargetType -cne 'room') {
        return @{ type = $TargetType; status = $status; room = $null; members = $null; conflict = $Settings.rooms.ContainsKey($Name) }
    }
    if ($Settings.rooms.ContainsKey($Name)) {
        $entry = $Settings.rooms[$Name]
        $room = $entry.name
        $members = $entry.members
        $status = if ($entry.allowed -and $Settings.enabled) { 'room_ready' } else { 'room_not_allowed' }
    } elseif ($TargetType -ceq 'room') { $status = 'room_unregistered' }
    return @{ type = $TargetType; status = $status; room = $room; members = $members }
}

function Get-NoticeMarkdownBody {
    param([string]$Text)
    $fenceEnd = $null
    $htmlEnd = $null
    $rawGuard = $null
    $ambiguous = [regex]'(?!)'
    $rawTag = '(?i:[a-z][a-z0-9-]*)'
    $htmlStart = '<(?<tag>' + $rawTag + ')(?=[\s/>]|\z)'
    $tokens = [regex]('(?<![\\`])(?<ticks>`+)(?!`)|<!--|<!\[CDATA\[|<\?|<![A-Z]|' + $htmlStart)
    $structure = '^(?:#{2,3} | {0,3}\|)'
    foreach ($line in $Text.Split([char]10)) {
        if ($fenceEnd) {
            if ($line -cmatch $fenceEnd) { $fenceEnd = $null }
            ''
            continue
        }
        $hidden = $null -ne $htmlEnd
        if (-not $hidden) {
            # 인용·들여쓴 코드의 표와 내부 표시는 본문에 영향을 주지 않는다.
            if ($line -cmatch '^(?: {0,3}>| {4}| {0,3}\t)') {
                ''
                continue
            }
            if ($line -cmatch '^ {0,3}(?<fence>`{3,}|~{3,})(?<info>.*)\z') {
                $fence = $Matches.fence
                if ($fence[0] -eq '~' -or -not $Matches.info.Contains('`')) {
                    $char = [regex]::Escape([string]$fence[0])
                    $fenceEnd = '^ {0,3}' + $char + '{' + $fence.Length + ',}[ \t]*\z'
                    ''
                    continue
                }
            }
        }

        $body = [Text.StringBuilder]::new()
        $index = 0
        while ($index -lt $line.Length) {
            if ($htmlEnd) {
                $end = $htmlEnd.Match($line, $index)
                if ($rawGuard) {
                    $nested = $rawGuard.Match($line, $index)
                    if ($nested.Success -and (-not $end.Success -or $nested.Index -lt $end.Index)) {
                        # 중첩·주석 안에서 보이는 닫는 태그는 예시를 끝냈다는 증거가 아니다.
                        $htmlEnd = $ambiguous
                        $rawGuard = $null
                        break
                    }
                }
                if (-not $end.Success) { break }
                $index = $end.Index + $end.Length
                $htmlEnd = $null
                $rawGuard = $null
                continue
            }

            $token = $tokens.Match($line, $index)
            if (-not $token.Success) {
                $null = $body.Append($line.Substring($index))
                break
            }
            $null = $body.Append($line, $index, $token.Index - $index)
            $index = $token.Index + $token.Length
            if ($token.Groups['ticks'].Success) {
                $closing = [regex]('(?<!`)' + $token.Value + '(?!`)')
                $end = $closing.Match($line, $index)
                if ($end.Success) { $index = $end.Index + $end.Length }
                $null = $body.Append($line, $token.Index, $index - $token.Index)
                continue
            }
            if ($token.Groups['tag'].Success) {
                $tagOffset = $token.Index
                # 인용된 속성 안의 > 또는 닫는 태그는 HTML 경계가 아니다.
                $opening = [regex]('\G(?:[^<>"'']|"[^"]*"|''[^'']*'')*>')
                $end = $opening.Match($line, $index)
                $tag = $token.Groups['tag'].Value
                if (-not $end.Success -or $tag -ieq 'plaintext') {
                    # 여러 줄 속성처럼 경계가 불명확하면 뒤의 표를 자동 근거로 읽지 않는다.
                    $htmlEnd = $ambiguous
                    break
                }
                $index = $end.Index + $end.Length
                if ($tag -in @('area','base','br','col','embed','hr','img','input','link','meta','param','source','track','wbr')) {
                    $null = $body.Append($line, $tagOffset, $index - $tagOffset)
                    continue
                }
                $htmlEnd = [regex]('(?i:</' + $tag + '\s*>)')
                if ($tag -in @('code','em','strong','span','samp') -and $line.Substring(0, $tagOffset) -cmatch '\S') {
                    $inlineEnd = $htmlEnd.Match($line, $index)
                    if ($inlineEnd.Success -and -not $line.Substring($index, $inlineEnd.Index - $index).Contains('<')) {
                        $index = $inlineEnd.Index + $inlineEnd.Length
                        $null = $body.Append($line, $tagOffset, $index - $tagOffset)
                        $htmlEnd = $null
                        continue
                    }
                }
                $hidden = $true
                $rawGuard = switch ($tag) {
                    'pre' { [regex]'(?i:<(?!code(?:[ \t]+class=(?:"[a-z0-9_ -]+"|''[a-z0-9_ -]+''))?[ \t]*>)[a-z!?])' }
                    { $_ -in @('code','listing','template','noscript') } { [regex]'(?i:<[a-z!?])' }
                    'script' { [regex]'(?i:<!--|<script(?=[\s/>]|\z))' }
                    { $_ -in @('style','textarea','xmp','iframe') } { }
                    default { [regex]'(?i:<[a-z!?])' }
                }
            } else {
                if ($line.Substring(0, $token.Index) -cmatch '^ {0,3}\z') { $hidden = $true }
                $htmlEnd = switch -CaseSensitive ($token.Value) {
                    '<!--' { [regex]'-->' }
                    '<![CDATA[' { [regex]'\]\]>' }
                    '<?' { [regex]'\?>' }
                    default { [regex]'>' }
                }
            }
        }
        # HTML 블록의 경계 줄과 숨겨진 글로 합성된 제목·표는 근거에서 뺀다.
        $visible = $body.ToString()
        if ($hidden -or $htmlEnd -or ($visible -cmatch $structure -and $line -cnotmatch $structure)) { '' }
        else { $visible }
    }
}

function Read-NoticeTable {
    param([string[]]$Lines, [string]$Title)
    $heading = '^#{2,3} ' + [regex]::Escape($Title) + '\z'
    $rows = [Collections.Generic.List[object]]::new()
    $index = 0
    while ($index -lt $Lines.Count -and $Lines[$index] -cnotmatch $heading) { $index++ }
    $index++
    while ($index -lt $Lines.Count -and $Lines[$index] -match '^\s*(?:>|$)') { $index++ }
    if ($index -ge $Lines.Count -or $Lines[$index] -notmatch '^\s*\|') {
        Stop-Notice 'table_missing' "연쇄순서에서 「$Title」 표를 찾지 못했습니다."
    }
    while ($index -lt $Lines.Count -and $Lines[$index] -match '^\s*\|') {
        $line = $Lines[$index].Trim()
        if ($line.Contains('\|')) { Stop-Notice 'table_invalid' "「$Title」 표의 칸에 세로줄을 넣을 수 없습니다." }
        $inner = $line.Substring(1)
        if ($inner.EndsWith('|', [StringComparison]::Ordinal)) { $inner = $inner.Substring(0, $inner.Length - 1) }
        $rows.Add(@($inner.Split('|') | ForEach-Object { $_.Trim() }))
        $index++
    }
    if ($rows.Count -lt 2 -or $rows[0].Count -ne $rows[1].Count -or
        @($rows[1] | Where-Object { $_ -cnotmatch '^:?-{3,}:?\z' }).Count -gt 0) {
        Stop-Notice 'table_invalid' "「$Title」 표의 제목과 구분 줄을 확인해 주세요."
    }
    $columns = New-NoticeMap
    for ($column = 0; $column -lt $rows[0].Count; $column++) {
        $name = $rows[0][$column]
        if ($columns.ContainsKey($name)) { Stop-Notice 'table_invalid' "「$Title」 표에 같은 칸 이름이 두 번 있습니다." }
        $columns.Add($name, $column)
    }
    $entries = [Collections.Generic.List[object]]::new()
    for ($row = 2; $row -lt $rows.Count; $row++) {
        if ($rows[$row].Count -ne $columns.Count) { Stop-Notice 'table_invalid' "「$Title」 표의 줄마다 칸 수를 맞춰 주세요." }
        $record = New-NoticeMap
        foreach ($name in $columns.Keys) { $record.Add($name, $rows[$row][$columns[$name]]) }
        $entries.Add($record)
    }
    return @{ columns = $columns; entries = $entries.ToArray() }
}

function Get-NoticeChain {
    param([string]$WorkName, [switch]$TargetsOnly)
    $relative = '기관설정/연쇄순서.md'
    $path = Resolve-NoticePath $relative
    if (-not [IO.File]::Exists($path)) {
        $relative = '내설정/연쇄순서.md'
        $path = Resolve-NoticePath $relative
    }
    if (-not [IO.File]::Exists($path)) { Stop-Notice 'chain_missing' '업무 폴더에서 연쇄순서 파일을 찾지 못했습니다.' }
    $bytes = [IO.File]::ReadAllBytes($path)
    $body = (Get-NoticeMarkdownBody (ConvertFrom-NoticeBytes $bytes)) -join "`n"
    $blocks = [regex]::Matches($body, '(?m)^## 업무:[ \t]*(?<name>[^\n]*)\n?(?<body>[\s\S]*?)(?=^## 업무:|\z)')
    $selected = @($blocks | Where-Object { [string]::Equals($_.Groups['name'].Value.Trim(), $WorkName, [StringComparison]::Ordinal) })
    if ($selected.Count -eq 0) { Stop-Notice 'work_missing' '연쇄순서 파일에서 이 업무를 찾지 못했습니다.' }
    if ($selected.Count -ne 1) { Stop-Notice 'work_duplicate' '연쇄순서 파일에 같은 업무 제목이 여러 번 있습니다.' }

    $lines = $selected[0].Groups['body'].Value.Split([char]10)
    $table = Read-NoticeTable $lines '알릴 곳'
    $targetKey = if ($table.columns.ContainsKey('알릴 곳')) { '알릴 곳' } else { '받는 곳' }
    if (-not $table.columns.ContainsKey($targetKey)) { Stop-Notice 'table_invalid' '알릴 곳 표의 첫 줄에 「알릴 곳」 칸을 넣어 주세요.' }
    $targets = New-NoticeMap
    $targetOrder = foreach ($entry in $table.entries) {
        $name = $entry[$targetKey]
        if (-not (Test-NoticeTarget $name) -or $targets.ContainsKey($name)) { Stop-Notice 'table_invalid' '알릴 곳의 이름을 확인해 주세요. 같은 이름은 한 번만 씁니다.' }
        $type = if ([string]::Equals($entry['종류'], '방', [StringComparison]::Ordinal)) { 'room' }
        elseif ([string]::Equals($entry['종류'], '사람', [StringComparison]::Ordinal)) { 'person' }
        else { 'unknown' }
        $targets.Add($name, @{ type = $type; when = $entry['언제']; include = $entry['넣을 내용']; exclude = $entry['넣지 않을 것'] })
        $name
    }
    $changeNames = @()
    $changes = New-NoticeMap
    if (-not $TargetsOnly) {
        $table = Read-NoticeTable $lines '변경 종류별 알릴 곳'
        $targetKey = if ($table.columns.ContainsKey('알릴 곳(차례대로)')) { '알릴 곳(차례대로)' } else { '알릴 곳' }
        if (-not $table.columns.ContainsKey($targetKey) -or -not $table.columns.ContainsKey('변경')) {
            Stop-Notice 'table_invalid' '변경 표에 「변경」과 「알릴 곳(차례대로)」 칸을 넣어 주세요.'
        }
        $changeNames = @(foreach ($entry in $table.entries) {
            $name = $entry['변경']
            if (-not $name -or $changes.ContainsKey($name)) { Stop-Notice 'table_invalid' '변경 이름을 확인해 주세요. 같은 이름은 한 번만 씁니다.' }
            $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            $orderedTargets = @(foreach ($target in ($entry[$targetKey] -split '[,→]')) {
                $target = $target.Trim()
                if (-not $targets.ContainsKey($target)) { Stop-Notice 'target_unknown' "알릴 곳 표에서 「$target」을 찾지 못했습니다." }
                if (-not $seen.Add($target)) { Stop-Notice 'table_invalid' "「$name」 변경에 같은 알릴 곳이 두 번 있습니다." }
                $target
            })
            $changes.Add($name, $orderedTargets)
            $name
        })
    }
    return @{ source = $relative; sha256 = Get-NoticeHash $bytes; names = @($targetOrder | Where-Object { $_ }); targets = $targets; changes = $changes; change_names = $changeNames }
}

function Get-NoticeTargets {
    param([string]$WorkName, [string]$ChangeName)
    $chain = Get-NoticeChain $WorkName
    $settings = Get-NoticeRoomSettings
    $names = $chain.names
    if ($ChangeName) {
        if (-not $chain.changes.ContainsKey($ChangeName)) { Stop-Notice 'change_missing' '변경 표에서 이 변경 이름을 찾지 못했습니다.' }
        $names = $chain.changes[$ChangeName]
    }
    $order = 0
    $targets = @(foreach ($name in $names) {
        $order++
        $target = $chain.targets[$name]
        $state = Get-NoticeTargetState $target.type $name $settings
        [ordered]@{
            order = $order; name = $name; type = $target.type; when = $target.when; include = $target.include; exclude = $target.exclude
            target_status = $state.status; room = $state.room; registered_members = $state.members
        }
    })
    return [ordered]@{ source = $chain.source; changes = $chain.change_names; change = $ChangeName; targets = $targets }
}
