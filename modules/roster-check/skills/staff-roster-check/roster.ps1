# 명단·표 대조 도구 (staff-roster-check)
# 파이썬이나 엑셀 없이 CSV, XLSX, PPTX, DOCX, HWPX, TXT 의 글자를 읽습니다.
# 원본 파일은 읽기만 합니다.
#
#   info    : 시트와 열 위치 확인                         -Path "파일"
#   find    : 한 사람이 어느 파일 어디에 있는지 찾기     -Name "홍길동" -Path "폴더 또는 파일1|파일2"
#   compare : 기준 명단과 다른 표 대조                  -Base "기준" -Target "대상" [-Mode table|scan]
#   backup  : 고치기 전 사본 보관                       -Path "파일1|파일2" -WorkDir "업무 폴더"
#
# 여러 파일은 | 로 이어 적습니다. -Out 을 쓸 때는 -WorkDir 도 지정합니다.
param(
    [ValidateSet('info', 'find', 'compare', 'backup')][string]$Action,
    [string]$Path,
    [string]$Name,
    [string]$Base,
    [string]$BaseSheet,
    [string]$BaseName,
    [string]$BasePhone,
    [string]$Target,
    [string]$TargetSheet,
    [string]$TargetName,
    [string]$TargetPhone,
    [string]$Exclude,
    [ValidateSet('auto', 'table', 'scan')][string]$Mode = 'auto',
    [string]$WorkDir,
    [string]$Out,
    [switch]$Aliases
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
Add-Type -AssemblyName System.IO.Compression
try { Add-Type -AssemblyName System.IO.Compression.FileSystem } catch { }

$script:ReadableExt = @('.csv', '.tsv', '.txt', '.md', '.xlsx', '.xlsm', '.pptx', '.docx', '.hwpx')
$script:UnreadableExt = @('.xls', '.ppt', '.doc', '.hwp', '.pdf', '.gsheet', '.gslides', '.gdoc', '.png', '.jpg', '.jpeg')
$script:Report = New-Object System.Collections.Generic.List[string]

function Add-Line([string]$Text) { $script:Report.Add($Text) }

function Stop-WithMessage([string]$Text) {
    if ($script:RunRoster) {
        $script:Report | Write-Output
        Write-Output $Text
        exit 2
    }
    throw $Text
}

# ---------- 가리기 ----------

function Hide-Private([string]$Text) {
    if (-not $Text) { return '' }
    $t = $Text
    $t = [regex]::Replace($t, '(?<!\d)\d{6}\s*-\s*[1-8]\d{6}(?!\d)', '******-*******')
    $t = [regex]::Replace($t, '(?<!\d)(?:\+?82[-. ]?)?0?1[016789][-. ]?\d{3,4}[-. ]?\d{4}(?!\d)', '***-****-****')
    $t = [regex]::Replace($t, '(?<!\d)\(?(?:0(?:2|[3-6]\d|50|60|70|80)|\+?82[-. ]?(?:2|[3-6]\d|50|60|70|80))[-. )]*\d{3,4}[-. ]?\d{4}(?!\d)', '***-****-****')
    $t = [regex]::Replace($t, '(?<!\d)(?:15|16|18)\d{2}[-. ]?\d{4}(?!\d)', '****-****')
    $t = [regex]::Replace($t, '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}', '***@***')
    return $t
}

function Format-Cell([string]$Text, [int]$Max = 40) {
    $t = (Hide-Private $Text) -replace '[\r\n\t]+', ' ' -replace '\|', '/'
    if ($t.Length -gt $Max) { $t = $t.Substring(0, $Max) + '…' }
    return $t
}

# ---------- 파일 읽기 ----------

function Read-AllBytesShared([string]$File) {
    $fs = New-Object System.IO.FileStream($File, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $ms = New-Object System.IO.MemoryStream
        $fs.CopyTo($ms)
        return , $ms.ToArray()
    }
    finally { $fs.Dispose() }
}

function Read-TextFile([string]$File) {
    $bytes = Read-AllBytesShared $File
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        return $strict.GetString($bytes)
    }
    catch {
        # 한글 윈도우 엑셀의 「CSV(쉼표로 분리)」 저장 형식
        try { [System.Text.Encoding]::RegisterProvider([System.Text.CodePagesEncodingProvider]::Instance) } catch { }
        return [System.Text.Encoding]::GetEncoding(949).GetString($bytes)
    }
}

function New-Row([int]$Number) {
    return [pscustomobject]@{ Number = $Number; Cells = @{} }
}

function New-Block([string]$Label, [string]$Kind) {
    return [pscustomobject]@{ Label = $Label; Kind = $Kind; Rows = (New-Object System.Collections.Generic.List[object]) }
}

function Get-ColumnLetter([int]$Index) {
    $n = $Index + 1
    $s = ''
    while ($n -gt 0) {
        $r = ($n - 1) % 26
        $s = [string][char](65 + $r) + $s
        $n = [int][math]::Floor([double]($n - 1) / 26)
    }
    return $s
}

function Get-ColumnIndex([string]$Letters) {
    $n = 0
    foreach ($ch in $Letters.ToUpperInvariant().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
    return $n - 1
}

function Read-Delimited([string]$File, [string]$Delimiter) {
    $text = Read-TextFile $File
    $block = New-Block 'CSV' 'table'
    $d = [regex]::Escape($Delimiter)
    $pattern = '\G(?:"(?<q>(?:[^"]|"")*)"[^' + $d + '\r\n]*|(?<p>[^' + $d + '\r\n]*))(?<end>' + $d + '|\r\n|\n|\r|$)'
    $regex = New-Object System.Text.RegularExpressions.Regex($pattern)
    $pos = 0
    $rowNo = 1
    $col = 0
    $row = New-Row $rowNo
    while ($pos -lt $text.Length) {
        $m = $regex.Match($text, $pos)
        if (-not $m.Success -or $m.Length -eq 0) { break }
        if ($m.Groups['q'].Success) { $value = $m.Groups['q'].Value.Replace('""', '"') }
        else { $value = $m.Groups['p'].Value }
        if ($value.Trim()) { $row.Cells[$col] = $value.Trim() }
        $pos += $m.Length
        if ($m.Groups['end'].Value -eq $Delimiter) { $col++ }
        else {
            if ($row.Cells.Count -gt 0) { $block.Rows.Add($row) }
            $rowNo++
            $col = 0
            $row = New-Row $rowNo
        }
    }
    if ($row.Cells.Count -gt 0) { $block.Rows.Add($row) }
    return , @($block)
}

function Read-PlainText([string]$File) {
    $text = Read-TextFile $File
    $block = New-Block '본문' 'text'
    $i = 0
    foreach ($line in ($text -split "\r\n|\n|\r")) {
        $i++
        if ($line.Trim()) {
            $row = New-Row $i
            $row.Cells[0] = $line.Trim()
            $block.Rows.Add($row)
        }
    }
    return , @($block)
}

function Open-Zip([string]$File) {
    $fs = New-Object System.IO.FileStream($File, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try { return New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false) }
    catch {
        $fs.Dispose()
        throw '파일을 풀 수 없습니다. 깨졌거나, 암호가 걸렸거나, 이름만 바꾼 옛 형식일 수 있습니다.'
    }
}

function Read-ZipXml($Zip, [string]$Entry) {
    $e = $Zip.GetEntry($Entry)
    if ($null -eq $e) { return $null }
    $stream = $e.Open()
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.PreserveWhitespace = $true
        $doc.Load($stream)
        return $doc
    }
    finally { $stream.Dispose() }
}

function Get-RelationMap($Zip, [string]$Entry, [string]$BaseDir) {
    $map = @{}
    $doc = Read-ZipXml $Zip $Entry
    if ($null -eq $doc) { return $map }
    foreach ($r in $doc.SelectNodes("//*[local-name()='Relationship']")) {
        $t = $r.GetAttribute('Target')
        if ($t.StartsWith('/')) { $t = $t.TrimStart('/') } else { $t = $BaseDir + '/' + $t }
        $map[$r.GetAttribute('Id')] = $t
    }
    return $map
}

function Get-RelationId($Node) {
    foreach ($a in $Node.Attributes) {
        if ($a.LocalName -eq 'id' -and $a.NamespaceURI -like '*relationships*') { return $a.Value }
    }
    return $null
}

function Read-XlsxRows($Doc, $Block, $Shared) {
    if ($null -eq $Doc -or $Doc.DocumentElement.LocalName -ne 'worksheet') { throw '엑셀 표 시트가 아닙니다.' }
    $auto = 0
    foreach ($r in $Doc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
        $next = $auto + 1
        if ($r.GetAttribute('r')) { $next = [int]$r.GetAttribute('r') }
        if ($next -le $auto -or $next -gt 1048576) { throw '엑셀 행 번호가 올바르지 않습니다.' }
        $auto = $next
        $row = New-Row $auto
        $colAuto = -1
        foreach ($c in $r.ChildNodes) {
            if ($c.LocalName -ne 'c') { continue }
            $colAuto++
            $ref = $c.GetAttribute('r')
            if ($ref -match '^([A-Z]+)') { $colAuto = Get-ColumnIndex $Matches[1] }
            $type = $c.GetAttribute('t')
            $value = ''
            if ($type -eq 'inlineStr') {
                $parts = foreach ($t in $c.SelectNodes(".//*[local-name()='t']")) { $t.InnerText }
                $value = ($parts -join '')
            }
            else {
                $v = $c.SelectSingleNode("*[local-name()='v']")
                if ($null -ne $v) {
                    if ($type -eq 's') {
                        $index = [int]$v.InnerText
                        if ($index -lt 0 -or $index -ge $Shared.Count) { throw '공통 글자 목록에 없는 값입니다.' }
                        $value = $Shared[$index]
                    }
                    else { $value = $v.InnerText }
                }
            }
            if ($value -and $value.Trim()) { $row.Cells[$colAuto] = $value.Trim() }
        }
        if ($row.Cells.Count -gt 0) { $block.Rows.Add($row) }
    }
}

function Read-Xlsx([string]$File, [string]$SelectedSheet) {
    $zip = Open-Zip $File
    try {
        $shared = New-Object System.Collections.Generic.List[string]
        $sst = Read-ZipXml $zip 'xl/sharedStrings.xml'
        if ($null -ne $sst) {
            foreach ($si in $sst.SelectNodes("//*[local-name()='si']")) {
                $parts = foreach ($t in $si.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]")) { $t.InnerText }
                $shared.Add(($parts -join ''))
            }
        }
        $wb = Read-ZipXml $zip 'xl/workbook.xml'
        if ($null -eq $wb) { throw '엑셀 파일 모양이 아닙니다.' }
        $rels = Get-RelationMap $zip 'xl/_rels/workbook.xml.rels' 'xl'
        $blocks = @()
        foreach ($sheet in $wb.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $label = $sheet.GetAttribute('name')
            $block = New-Block $label 'table'
            $isHidden = $sheet.GetAttribute('state') -in @('hidden', 'veryHidden')
            if ($isHidden) { $block.Kind = 'hidden' }
            $block | Add-Member -NotePropertyName IsHidden -NotePropertyValue $isHidden
            $blocks += $block
            if ($isHidden -and $label -ne $SelectedSheet) { continue }
            try {
                $id = Get-RelationId $sheet
                if (-not $id -or -not $rels.ContainsKey($id)) { throw '시트 연결이 없습니다.' }
                Read-XlsxRows (Read-ZipXml $zip $rels[$id]) $block $shared
            }
            catch {
                $block.Kind = 'unread'
                $block.Rows.Clear()
            }
        }
        return , $blocks
    }
    finally { $zip.Dispose() }
}

function Get-ParagraphBlock($Doc, [string]$Label) {
    $block = New-Block $Label 'text'
    $i = 0
    foreach ($p in $Doc.SelectNodes("//*[local-name()='p']")) {
        $parts = New-Object System.Text.StringBuilder
        foreach ($t in $p.SelectNodes(".//*[local-name()='t']")) {
            $owner = $t.ParentNode
            while ($null -ne $owner -and $owner.LocalName -ne 'p') { $owner = $owner.ParentNode }
            if ([object]::ReferenceEquals($owner, $p)) { [void]$parts.Append($t.InnerText) }
        }
        $line = $parts.ToString().Trim()
        if ($line) {
            $i++
            $row = New-Row $i
            $row.Cells[0] = $line
            $block.Rows.Add($row)
        }
    }
    return $block
}

function Read-Pptx([string]$File) {
    $zip = Open-Zip $File
    try {
        $pres = Read-ZipXml $zip 'ppt/presentation.xml'
        if ($null -eq $pres) { throw 'PPT 파일 모양이 아닙니다.' }
        $rels = Get-RelationMap $zip 'ppt/_rels/presentation.xml.rels' 'ppt'
        $blocks = @()
        $n = 0
        foreach ($s in $pres.SelectNodes("//*[local-name()='sldIdLst']/*[local-name()='sldId']")) {
            $n++
            $entry = $rels[(Get-RelationId $s)]
            if (-not $entry) { continue }
            $doc = Read-ZipXml $zip $entry
            if ($null -eq $doc) { continue }
            $blocks += (Get-ParagraphBlock $doc ("{0}번째 슬라이드" -f $n))
        }
        return , $blocks
    }
    finally { $zip.Dispose() }
}

function Read-Docx([string]$File) {
    $zip = Open-Zip $File
    try {
        $blocks = @()
        foreach ($e in @($zip.Entries | Where-Object { $_.FullName -match '^word/(document|header\d*|footer\d*)\.xml$' })) {
            $label = '본문'
            if ($e.FullName -notlike '*document.xml') { $label = '머리글·바닥글' }
            $blocks += (Get-ParagraphBlock (Read-ZipXml $zip $e.FullName) $label)
        }
        return , $blocks
    }
    finally { $zip.Dispose() }
}

function Read-Hwpx([string]$File) {
    $zip = Open-Zip $File
    try {
        $blocks = @()
        $n = 0
        foreach ($e in @($zip.Entries | Where-Object { $_.FullName -match '^Contents/section\d+\.xml$' } | Sort-Object FullName)) {
            $n++
            $blocks += (Get-ParagraphBlock (Read-ZipXml $zip $e.FullName) ("{0}구역" -f $n))
        }
        return , $blocks
    }
    finally { $zip.Dispose() }
}

function Read-Blocks([string]$File, [string]$SelectedSheet) {
    if (-not (Test-Path -LiteralPath $File -PathType Leaf)) { throw '입력 파일을 찾을 수 없습니다.' }
    $full = (Resolve-Path -LiteralPath $File).ProviderPath
    $ext = [System.IO.Path]::GetExtension($full).ToLowerInvariant()
    switch ($ext) {
        '.csv' { return , (Read-Delimited $full ',') }
        '.tsv' { return , (Read-Delimited $full "`t") }
        '.txt' { return , (Read-PlainText $full) }
        '.md' { return , (Read-PlainText $full) }
        '.xlsx' { return , (Read-Xlsx $full $SelectedSheet) }
        '.xlsm' { return , (Read-Xlsx $full $SelectedSheet) }
        '.pptx' { return , (Read-Pptx $full) }
        '.docx' { return , (Read-Docx $full) }
        '.hwpx' { return , (Read-Hwpx $full) }
        default { throw ("이 도구가 읽지 못하는 형식입니다: {0}" -f $ext) }
    }
}

function Get-Location($Block, $Row, [int]$Col) {
    if ($Block.Kind -eq 'text') { return ("{0} {1}번째 문단" -f $Block.Label, $Row.Number) }
    $cell = "{0}{1}" -f (Get-ColumnLetter $Col), $Row.Number
    if ($Block.Label -eq 'CSV') { return $cell }
    $suffix = ''
    if ($Block.Kind -eq 'hidden') { $suffix = ' (숨긴 시트)' }
    return ("시트 '{0}' {1}{2}" -f (Format-Cell $Block.Label 60), $cell, $suffix)
}

function Expand-Paths([string]$List) {
    if (-not $List) { Stop-WithMessage '-Path 에 파일이나 폴더를 적어 주세요.' }
    $files = New-Object System.Collections.Generic.List[string]
    foreach ($item in ($List -split '\|')) {
        $p = $item.Trim()
        if (-not $p) { continue }
        if (Test-Path -LiteralPath $p -PathType Container) {
            foreach ($f in (Get-ChildItem -LiteralPath $p -Recurse -File)) {
                if ($f.Name.StartsWith('~$') -or $f.Name.StartsWith('.')) { continue }
                $files.Add($f.FullName)
            }
        }
        elseif (Test-Path -LiteralPath $p -PathType Leaf) { $files.Add((Resolve-Path -LiteralPath $p).ProviderPath) }
        else { Stop-WithMessage '지정한 파일이나 폴더를 찾을 수 없습니다.' }
    }
    return , $files
}

# ---------- 이름·연락처 ----------

$script:NameTitles = '선생님|님|씨|조장|도우미|팀장'
$script:NameParticles = '에게서|한테서|으로부터|께서는|에게|한테|께서|께|으로|처럼|까지|부터|이랑|하고|은|는|이|가|을|를|의|와|과|랑|도|만|로'

function ConvertTo-NameKey([string]$Text) {
    if (-not $Text) { return '' }
    $t = $Text -replace '\([^)]*\)', '' -replace '（[^）]*）', ''
    $t = $t -replace '[\s 　]', ''
    $t = $t -replace ('(?<=.{2})(?:선생님|님|씨)(?:' + $script:NameParticles + ')?$'), ''
    return $t
}

function Get-NameRegex([string]$Key) {
    $chars = foreach ($c in $Key.ToCharArray()) { [regex]::Escape([string]$c) }
    $body = $chars -join '[  　]?'
    $title = '(?:[  　]*(?:' + $script:NameTitles + '))?'
    $particle = '(?:' + $script:NameParticles + ')?'
    return '(?<![\p{L}\p{N}])' + $body + $title + $particle + '(?![\p{L}\p{N}])'
}

function ConvertTo-Jamo([string]$Text) {
    $list = New-Object System.Collections.Generic.List[int]
    foreach ($c in $Text.ToCharArray()) {
        $code = [int]$c
        if ($code -ge 0xAC00 -and $code -le 0xD7A3) {
            $i = $code - 0xAC00
            $list.Add(1000 + [int][math]::Floor([double]$i / 588))
            $list.Add(2000 + [int][math]::Floor([double]($i % 588) / 28))
            $list.Add(3000 + ($i % 28))
        }
        else { $list.Add($code) }
    }
    return , $list.ToArray()
}

# 자모 하나만 다른 이름(받아 적기 실수일 수 있음)
function Test-NearName([string]$A, [string]$B) {
    if ($A -eq $B -or $A.Length -lt 2 -or $B.Length -lt 2) { return $false }
    if ([math]::Abs($A.Length - $B.Length) -gt 1) { return $false }
    if ($A.Length -ne $B.Length) {
        if ($A.Length -gt $B.Length) { $long = $A; $short = $B } else { $long = $B; $short = $A }
        if ($short.Length -lt 3) { return $false }
        for ($i = 0; $i -lt $long.Length; $i++) {
            if ($long.Remove($i, 1) -eq $short) { return $true }
        }
        return $false
    }
    $x = ConvertTo-Jamo $A
    $y = ConvertTo-Jamo $B
    if ($x.Length -ne $y.Length) { return $false }
    $diff = 0
    for ($i = 0; $i -lt $x.Length; $i++) {
        if ($x[$i] -ne $y[$i]) {
            $diff++
            if ($diff -gt 1) { return $false }
        }
    }
    return ($diff -eq 1)
}

function ConvertTo-PhoneKey([string]$Text) {
    if (-not $Text) { return '' }
    $d = $Text -replace '\D', ''
    if ($d.StartsWith('82') -and $d.Length -ge 11) { $d = '0' + $d.Substring(2) }
    if ($d.Length -eq 10 -and $d -match '^1[016789]') { $d = '0' + $d }
    return $d
}

function Get-PhoneProblem([string]$Text) {
    if (-not $Text) { return '비어 있음' }
    if ($Text -match '[Ee]\+') { return '엑셀이 숫자로 바꿔 버린 것 같음' }
    $d = $Text -replace '\D', ''
    if (-not $d) { return '숫자가 없음' }
    if ($d.StartsWith('82') -and $d.Length -ge 11) { $d = '0' + $d.Substring(2) }
    if ($d.Length -eq 10 -and $d -match '^10') { return '맨 앞 0 이 빠진 것 같음' }
    if ($d -match '^010') {
        if ($d.Length -ne 11) { return ("자리 수가 {0}개" -f $d.Length) }
        return ''
    }
    if ($d -match '^0' -and $d.Length -ge 9 -and $d.Length -le 12) { return '' }
    return '전화번호 꼴이 아님'
}

function Get-ContactIdentity([string]$Text) {
    if ($Text -match '^(?:\*{2,4}[-. ]?)*(\d{4})$') { return @{ Full = ''; Tail = $Matches[1] } }
    $full = ConvertTo-PhoneKey $Text
    if ($Text -match '^[+()0-9 .-]+$' -and $full -match '^0(?:\d{8,10})$') {
        return @{ Full = $full; Tail = $full.Substring($full.Length - 4) }
    }
    return @{ Full = ''; Tail = '' }
}

# ---------- 표 읽기 ----------

function Stop-SheetSelection($Blocks, [string]$Role, [string]$Message) {
    if ($script:RunRoster) { Add-SheetNotices $Blocks $null $Role }
    Stop-WithMessage ("{0}에서 {1}" -f $Role, $Message)
}

function Select-Block($Blocks, [string]$Sheet, [string]$Role) {
    if ($Sheet) {
        foreach ($b in $Blocks) {
            if ($b.Label -ne $Sheet) { continue }
            if ($b.Kind -eq 'unread') { Stop-SheetSelection $Blocks $Role '지정한 시트를 읽지 못했습니다.' }
            if ($b.Rows.Count -eq 0) { Stop-SheetSelection $Blocks $Role '지정한 시트에 읽을 내용이 없습니다.' }
            return $b
        }
        Stop-SheetSelection $Blocks $Role '지정한 시트를 찾지 못했습니다.'
    }
    foreach ($b in $Blocks) {
        if ($b.Kind -ne 'hidden' -and $b.Kind -ne 'unread' -and $b.Rows.Count -gt 0) { return $b }
    }
    Stop-SheetSelection $Blocks $Role '읽을 내용이 없습니다.'
}

function Find-Header($Block, [string]$Wanted) {
    if ($Wanted) {
        $w = $Wanted -replace '\s', ''
        $i = 0
        foreach ($row in $Block.Rows) {
            foreach ($v in $row.Cells.Values) {
                $c = $v -replace '\s', ''
                if ($c -eq $w -or ($c.Length -le 30 -and $c.Contains($w))) { return $i }
            }
            $i++
            if ($i -ge 15) { break }
        }
    }
    $i = 0
    foreach ($row in $Block.Rows) {
        foreach ($v in $row.Cells.Values) {
            if (($v -replace '\s', '') -match '^(이름|성명|성함|참가자|참가자명|참가자이름|신청자|신청자명)(\(.*\))?$') { return $i }
        }
        $i++
        if ($i -ge 15) { break }
    }
    return -1
}

function Find-Column($Header, [string]$Wanted, [string]$Pattern) {
    $keys = @($Header.Cells.Keys | Sort-Object)
    if ($Wanted) {
        $w = $Wanted -replace '\s', ''
        foreach ($k in $keys) { if (($Header.Cells[$k] -replace '\s', '') -eq $w) { return $k } }
        foreach ($k in $keys) { if (($Header.Cells[$k] -replace '\s', '').Contains($w)) { return $k } }
        if ($Wanted -match '^[A-Za-z]{1,2}$') { return (Get-ColumnIndex $Wanted) }
        Stop-WithMessage ("지정한 열이 없습니다. 열의 알파벳 위치: {0}" -f (($keys | ForEach-Object { Get-ColumnLetter $_ }) -join ', '))
    }
    foreach ($k in $keys) { if (($Header.Cells[$k] -replace '\s', '') -match $Pattern) { return $k } }
    return -1
}

$script:AliasPattern = '가명-[a-f0-9]{32}'

function Get-SafeField([string]$Title) {
    switch -Regex ($Title -replace '\s', '') {
        '^(조|편성조|배정조|조번호|조편성)$' { return '조' }
        '^(상태|신청상태|참가상태|등록상태)$' { return '상태' }
        '^(이름|성명|성함|참가자|참가자명|참가자이름|신청자|신청자명)(\(.*\))?$' { return '이름' }
        '(연락처|전화|휴대폰|핸드폰)' { return '연락처' }
        default { return '기타' }
    }
}

function Get-SafeValue([string]$Field, [string]$Value) {
    if (-not $Value) { return '' }
    switch ($Field) {
        '이름' {
            if ($Value -cmatch ('^' + $script:AliasPattern + '$')) { return $Value }
            if ($Value -match "^[\p{L}][\p{L}'’ .-]{0,39}$") { return (Format-Cell $Value) }
        }
        '조' {
            if ($Value -match '^(?:(?:[0-9]{1,3}|[A-Z]|[가-하])\s*(?:조|팀)?|[가-힣]{1,8}(?:조|팀))$') { return $Value }
        }
        '상태' {
            if ($Value -match '^(?:참가|참석|신청|등록|확정|승인|완료|불참|대기|취소)(?:\s*(?:취소|대기|완료|확정))?$') { return $Value }
        }
    }
    return '비공개'
}

function Read-People($Block, [string]$NameColumn, [string]$PhoneColumn, [string]$ExcludeRule, [string]$Role, [switch]$UseAliases) {
    $headerAt = Find-Header $Block $NameColumn
    if ($headerAt -lt 0) {
        if (-not $NameColumn) { return $null }
        $headerAt = 0
    }
    $header = $Block.Rows[$headerAt]
    $nameCol = Find-Column $header $NameColumn '^(이름|성명|성함|참가자|참가자명|참가자이름|신청자|신청자명)(\(.*\))?$'
    if ($nameCol -lt 0) { return $null }
    $phoneCol = Find-Column $header $PhoneColumn '(연락처|전화|휴대폰|핸드폰|휴대전화)'
    $codeCol = -1
    $tailCol = -1
    if ($UseAliases) {
        $codeCol = Find-Column $header '' '^대조코드$'
        $tailCol = Find-Column $header '' '^끝자리대조코드$'
        if ($codeCol -lt 0 -or $tailCol -lt 0) { Stop-WithMessage '가명 사본의 대조코드 열을 찾지 못했습니다.' }
    }
    $fieldColumns = @{}
    foreach ($k in ($header.Cells.Keys | Sort-Object)) {
        if ($k -in @($nameCol, $phoneCol, $codeCol, $tailCol)) { continue }
        $h = $header.Cells[$k] -replace '\s', ''
        if ($h -match '^(번호|순번|No\.?|연번)$') { continue }
        # 제목이 같은 열도 각각의 위치에 남깁니다.
        $id = $h
        while ($fieldColumns.ContainsKey($id)) { $id += '#' }
        $fieldColumns[$id] = [pscustomobject]@{ Col = $k; Label = (Get-SafeField $h) }
    }
    $statusColumns = @($fieldColumns.Values | Where-Object { $_.Label -eq '상태' })
    $rules = @()
    if ($ExcludeRule -and $Role -eq '기준') {
        foreach ($r in ($ExcludeRule -split '\|')) {
            $pair = $r -split '=', 2
            if ($pair.Count -ne 2 -or -not $pair[1].Trim()) { Stop-WithMessage '-Exclude 는 "열이름=값" 모양으로 적어 주세요.' }
            $w = $pair[0] -replace '\s', ''
            $col = Find-Column $header '' ('^' + [regex]::Escape($w) + '$')
            if ($col -lt 0) { Stop-WithMessage '제외 규칙의 열이 기준 명단에 없습니다.' }
            $rules += [pscustomobject]@{ Col = $col; Value = $pair[1].Trim() }
        }
    }

    $people = New-Object System.Collections.Generic.List[object]
    $excluded = New-Object System.Collections.Generic.List[object]
    for ($i = $headerAt + 1; $i -lt $Block.Rows.Count; $i++) {
        $row = $Block.Rows[$i]
        $raw = $row.Cells[$nameCol]
        if (-not $raw) { continue }
        $key = ConvertTo-NameKey $raw
        if (-not $key -or $key -match '^(이름|성명|합계|총원|계)$' -or $key -match '^\d+$') { continue }
        $phone = ''
        if ($phoneCol -ge 0) { $phone = [string]$row.Cells[$phoneCol] }
        $identity = Get-ContactIdentity $phone
        if ($UseAliases) {
            if ($key -cnotmatch ('^' + $script:AliasPattern + '$')) { Stop-WithMessage '가명 형식의 이름만 대조할 수 있습니다.' }
            $fullCode = [string]$row.Cells[$codeCol]
            $tailCode = [string]$row.Cells[$tailCol]
            if (($fullCode -and $fullCode -cnotmatch '^F[a-f0-9]{32}$') -or ($tailCode -and $tailCode -cnotmatch '^T[a-f0-9]{32}$')) {
                Stop-WithMessage '가명 사본의 대조코드 형식이 올바르지 않습니다.'
            }
            $identity = @{ Full = $fullCode; Tail = $tailCode }
        }
        $fields = @{}
        foreach ($f in $fieldColumns.Keys) { $fields[$f] = [string]$row.Cells[$fieldColumns[$f].Col] }
        $skip = $false
        if ($Role -eq '기준') {
            foreach ($col in $statusColumns) {
                if ($row.Cells[$col.Col] -match '^\s*(?:신청\s*|참가\s*)?취소(?:\s*완료)?\s*$') { $skip = $true }
            }
            foreach ($r in $rules) { if (([string]$row.Cells[$r.Col]).Contains($r.Value)) { $skip = $true } }
        }
        $person = [pscustomobject]@{
            Name = (Get-SafeValue '이름' $key); Key = $key; Phone = $phone; PhoneKey = (ConvertTo-PhoneKey $phone)
            Identity = $identity; Row = $row.Number; Fields = $fields; Excluded = $skip; OriginalName = $raw
        }
        if ($skip) { $excluded.Add($person) } else { $people.Add($person) }
    }
    return [pscustomobject]@{
        People = $people; Excluded = $excluded; FieldColumns = $fieldColumns; HeaderRow = $header.Number
        NameColumn = (Get-ColumnLetter $nameCol); PhoneColumn = $phoneCol
    }
}

function Group-ByName($People) {
    $map = [ordered]@{}
    foreach ($p in $People) {
        if (-not $map.Contains($p.Key)) { $map[$p.Key] = New-Object System.Collections.Generic.List[object] }
        $map[$p.Key].Add($p)
    }
    return $map
}

function Add-Table([string]$Title, [string[]]$Columns, $Rows) {
    Add-Line ''
    Add-Line ("## {0} ({1}건)" -f $Title, @($Rows).Count)
    if (@($Rows).Count -eq 0) {
        Add-Line '없음'
        return
    }
    Add-Line ('| ' + ($Columns -join ' | ') + ' |')
    Add-Line ('|' + ('---|' * $Columns.Count))
    foreach ($r in $Rows) { Add-Line $r }
}

function Add-DuplicateSection([string]$Role, $Groups) {
    $rows = @()
    foreach ($key in $Groups.Keys) {
        $list = $Groups[$key]
        if ($list.Count -lt 2) { continue }
        $ids = @($list | ForEach-Object { $_.Identity.Full } | Where-Object { $_ } | Sort-Object -Unique)
        $withFull = @($list | Where-Object { $_.Identity.Full }).Count
        if ($ids.Count -eq 1 -and $withFull -eq $list.Count) { $judge = '같은 사람이 두 번 들어간 것 같음' }
        elseif ($ids.Count -eq $list.Count) { $judge = '이름만 같은 다른 사람일 수 있음(동명이인)' }
        else { $judge = '중복인지 동명이인인지 확인 필요' }
        $where = ($list | ForEach-Object { "{0}행" -f $_.Row }) -join ', '
        $rows += ("| {0} | {1} | {2} |" -f $list[0].Name, $where, $judge)
    }
    Add-Table ("{0} 안에서 같은 이름이 두 번 이상" -f $Role) @('이름', '위치', '판단') $rows
}

function Add-PhoneSection([string]$Role, $Table) {
    if ($Table.PhoneColumn -lt 0) { return }
    $rows = @()
    foreach ($p in $Table.People) {
        $problem = Get-PhoneProblem $p.Phone
        if ($problem) { $rows += ("| {0} | {1}{2} | {3} |" -f $p.Name, (Get-ColumnLetter $Table.PhoneColumn), $p.Row, $problem) }
    }
    Add-Table ("{0} 연락처 확인" -f $Role) @('이름', '위치', '문제') $rows
}

function Test-IdentityMatch($Left, $Right, [string]$By) {
    if ($Left.Full -and $Right.Full) { return ($Left.Full -eq $Right.Full) }
    return ($By -eq 'Tail' -and $Left.Tail -and $Left.Tail -eq $Right.Tail)
}

function Test-DifferentIdentity($Left, $Right) {
    if ($Left.Full -and $Right.Full) { return ($Left.Full -ne $Right.Full) }
    return ($Left.Tail -and $Right.Tail -and $Left.Tail -ne $Right.Tail)
}

function Match-NameGroup($BasePeople, $TargetPeople) {
    $pairs = New-Object System.Collections.Generic.List[object]
    if ($BasePeople.Count -eq 1 -and $TargetPeople.Count -eq 1 -and -not $BasePeople[0].Excluded) {
        $pairs.Add([pscustomobject]@{ Base = $BasePeople[0]; Target = $TargetPeople[0] })
        return @{ Pairs = $pairs; BaseLeft = @(); TargetLeft = @() }
    }
    $matchedBase = @{}
    $matchedTarget = @{}
    foreach ($by in @('Full', 'Tail')) {
        foreach ($left in $BasePeople) {
            if ($matchedBase.ContainsKey($left.Row)) { continue }
            $choices = @($TargetPeople | Where-Object { Test-IdentityMatch $left.Identity $_.Identity $by })
            if ($choices.Count -ne 1 -or $matchedTarget.ContainsKey($choices[0].Row)) { continue }
            $right = $choices[0]
            $reverse = @($BasePeople | Where-Object { Test-IdentityMatch $_.Identity $right.Identity $by })
            if ($reverse.Count -ne 1) { continue }
            $pairs.Add([pscustomobject]@{ Base = $left; Target = $right })
            $matchedBase[$left.Row] = $true
            $matchedTarget[$right.Row] = $true
        }
    }
    # 취소자만 한 명이고 대상에 같은 이름 한 명이 남은 경우도 포함합니다.
    if ($pairs.Count -eq 0 -and $BasePeople.Count -eq 1 -and $TargetPeople.Count -eq 1 -and
        -not (Test-DifferentIdentity $BasePeople[0].Identity $TargetPeople[0].Identity)) {
        $pairs.Add([pscustomobject]@{ Base = $BasePeople[0]; Target = $TargetPeople[0] })
        return @{ Pairs = $pairs; BaseLeft = @(); TargetLeft = @() }
    }
    return @{
        Pairs = $pairs
        BaseLeft = @($BasePeople | Where-Object { $null -ne $_ -and -not $matchedBase.ContainsKey($_.Row) })
        TargetLeft = @($TargetPeople | Where-Object { $null -ne $_ -and -not $matchedTarget.ContainsKey($_.Row) })
    }
}

function Compare-Tables($BaseTable, $TargetTable, [switch]$UseAliases) {
    Add-Line ''
    Add-Line ("- 기준: {0}행 제목줄, 이름 {1}열, {2}명 (제외한 줄 {3})" -f $BaseTable.HeaderRow, $BaseTable.NameColumn, $BaseTable.People.Count, $BaseTable.Excluded.Count)
    Add-Line ("- 대상: {0}행 제목줄, 이름 {1}열, {2}명" -f $TargetTable.HeaderRow, $TargetTable.NameColumn, $TargetTable.People.Count)

    $bg = Group-ByName (@($BaseTable.People.ToArray()) + @($BaseTable.Excluded.ToArray()))
    $tg = Group-ByName $TargetTable.People
    $missing = @()
    $missingKeys = @()
    $extra = @()
    $extraKeys = @()
    $remove = @()
    $uncertain = @()
    $phoneDiff = @()
    $fieldDiff = @()
    foreach ($key in (@(@($bg.Keys) + @($tg.Keys)) | Select-Object -Unique)) {
        $match = Match-NameGroup $bg[$key] $tg[$key]
        foreach ($person in $match.BaseLeft) {
            $possible = @($match.TargetLeft | Where-Object { -not (Test-DifferentIdentity $person.Identity $_.Identity) })
            if ($possible.Count -gt 0) {
                $uncertain += ("| {0} | 기준 {1}행 | 상대를 한 사람으로 확인할 수 없음 |" -f $person.Name, $person.Row)
            }
            elseif (-not $person.Excluded) {
                $missing += ("| {0} | 기준 {1}행 |" -f $person.Name, $person.Row)
                if (-not $tg.Contains($key)) { $missingKeys += $key }
            }
        }
        foreach ($person in $match.TargetLeft) {
            $possible = @($match.BaseLeft | Where-Object { -not (Test-DifferentIdentity $person.Identity $_.Identity) })
            if ($possible.Count -gt 0) {
                $uncertain += ("| {0} | 대상 {1}행 | 상대를 한 사람으로 확인할 수 없음 |" -f $person.Name, $person.Row)
            }
            elseif ($bg.Contains($key) -and $bg[$key].Count -eq 1 -and $bg[$key][0].Excluded) {
                $uncertain += ("| {0} | 대상 {1}행 | 기준 취소자와 연락처가 달라 확인이 필요함 |" -f $person.Name, $person.Row)
            }
            else {
                $extra += ("| {0} | 대상 {1}행 |" -f $person.Name, $person.Row)
                if (-not $bg.Contains($key)) { $extraKeys += $key }
            }
        }
        foreach ($pair in $match.Pairs) {
            $a = $pair.Base
            $b = $pair.Target
            if ($a.Excluded) {
                $remove += ("| {0} | 기준 {1}행, 대상 {2}행 | 기준에서 제외된 사람이 남아 있음 |" -f $a.Name, $a.Row, $b.Row)
                continue
            }
            if ($BaseTable.PhoneColumn -ge 0 -and $TargetTable.PhoneColumn -ge 0 -and
                ($a.PhoneKey -ne $b.PhoneKey -or (-not $a.PhoneKey -and $a.Phone -cne $b.Phone))) {
                $phoneDiff += ("| {0} | 기준 {1}{2} | 대상 {3}{4} | 변경 |" -f $a.Name,
                    (Get-ColumnLetter $BaseTable.PhoneColumn), $a.Row, (Get-ColumnLetter $TargetTable.PhoneColumn), $b.Row)
            }
            foreach ($field in ($a.Fields.Keys | Sort-Object { $BaseTable.FieldColumns[$_].Col })) {
                if (-not $b.Fields.ContainsKey($field) -or $a.Fields[$field] -ceq $b.Fields[$field]) { continue }
                $colA = $BaseTable.FieldColumns[$field]
                $colB = $TargetTable.FieldColumns[$field]
                $va = Get-SafeValue $colA.Label $a.Fields[$field]
                $vb = Get-SafeValue $colB.Label $b.Fields[$field]
                if ($colA.Label -notin @('조', '상태') -or '비공개' -in @($va, $vb)) { $va = $vb = '비공개' }
                $fieldDiff += ("| {0} | {1} | {2} | {3} | 기준 {4}{5}, 대상 {6}{7} | 변경 |" -f $a.Name, $colA.Label,
                    $va, $vb, (Get-ColumnLetter $colA.Col), $a.Row, (Get-ColumnLetter $colB.Col), $b.Row)
            }
        }
    }
    Add-Table '대상에 빠진 사람 (기준에는 있음)' @('이름', '위치') $missing
    Add-Table '대상에만 있는 사람 (기준에는 없음)' @('이름', '위치') $extra
    Add-Table '대상에서 지워야 할 사람' @('이름', '위치', '이유') $remove
    Add-Table '확인 필요' @('이름', '위치', '이유') $uncertain

    if (-not $UseAliases) {
        $near = @()
        foreach ($a in ($missingKeys | Sort-Object -Unique)) {
            foreach ($b in ($extraKeys | Sort-Object -Unique)) {
                if (Test-NearName $a $b) { $near += ("| {0} | {1} |" -f $bg[$a][0].Name, $tg[$b][0].Name) }
            }
        }
        Add-Table '이름 철자가 다른 것 같음' @('기준의 이름', '대상의 이름') $near
    }
    Add-Table '연락처가 서로 다름' @('이름', '기준 위치', '대상 위치', '표시') $phoneDiff
    Add-Table '같은 이름의 열인데 값이 다름' @('이름', '열 종류', '기준 값', '대상 값', '위치', '표시') $fieldDiff
    Add-DuplicateSection '기준' (Group-ByName $BaseTable.People)
    Add-DuplicateSection '대상' $tg
    Add-PhoneSection '기준' $BaseTable
    Add-PhoneSection '대상' $TargetTable
}

function Compare-Scan($BaseTable, $TargetBlocks) {
    Add-Line ''
    Add-Line ("- 기준: 이름 {0}열, {1}명 (제외 규칙으로 뺀 줄 {2})" -f $BaseTable.NameColumn, $BaseTable.People.Count, $BaseTable.Excluded.Count)
    Add-Line '- 대상: 표 모양이 아니라 파일의 모든 글자에서 이름을 찾았습니다(자리배치표·명찰·PPT 등). 그림 속 글자는 읽지 못합니다.'

    $cells = New-Object System.Collections.Generic.List[object]
    foreach ($b in $TargetBlocks) {
        foreach ($row in $b.Rows) {
            foreach ($c in ($row.Cells.Keys | Sort-Object)) {
                $cells.Add([pscustomobject]@{ Text = [string]$row.Cells[$c]; Where = (Get-Location $b $row $c) })
            }
        }
    }

    $bg = Group-ByName $BaseTable.People
    $missing = @()
    $missingKeys = @()
    $many = @()
    $ambiguous = @()
    $excludedGroups = Group-ByName $BaseTable.Excluded
    foreach ($k in $bg.Keys) {
        $regex = New-Object System.Text.RegularExpressions.Regex((Get-NameRegex $k))
        $hits = @()
        foreach ($cell in $cells) {
            foreach ($m in $regex.Matches($cell.Text)) { $hits += $cell.Where }
        }
        if ($hits.Count -gt 0 -and ($bg[$k].Count -gt 1 -or $excludedGroups.Contains($k))) {
            $ambiguous += ("| {0} | {1} |" -f $bg[$k][0].Name, (($hits | Select-Object -Unique -First 6) -join ', '))
        }
        if ($hits.Count -eq 0) {
            $missingKeys += $k
            foreach ($person in $bg[$k]) {
                $missing += ("| {0} | 기준 {1}행 |" -f $person.Name, $person.Row)
            }
        }
        elseif ($hits.Count -ne $bg[$k].Count) {
            $shown = ($hits | Select-Object -First 6) -join ', '
            $many += ("| {0} | {1} | {2} | {3} |" -f $bg[$k][0].Name, $bg[$k].Count, $hits.Count, $shown)
        }
    }
    Add-Table '대상에서 한 번도 안 보이는 사람' @('이름', '기준 위치') $missing
    Add-Table '나온 횟수가 기준 인원과 다른 이름 (여러 번 나오는 것이 정상인 파일도 있음)' @('이름', '기준 인원', '대상에 나온 횟수', '위치') $many

    Add-Table '확인 필요 (같은 이름의 사람을 글자만으로 가를 수 없음)' @('이름', '위치') $ambiguous

    $removed = @()
    $removedSeen = @{}
    foreach ($p in $BaseTable.Excluded) {
        if ($bg.Contains($p.Key) -or $removedSeen.ContainsKey($p.Key)) { continue }
        $removedSeen[$p.Key] = $true
        $regex = New-Object System.Text.RegularExpressions.Regex((Get-NameRegex $p.Key))
        foreach ($cell in $cells) {
            if ($regex.IsMatch($cell.Text)) { $removed += ("| {0} | {1} |" -f $p.Name, $cell.Where) }
        }
    }
    Add-Table '대상에서 지워야 할 사람 (기준에서 제외됐는데 남은 이름)' @('이름', '위치') $removed

    $surnames = '김이박최정강조윤장임한오서신권황안송전홍유고문양손배백허남심노하곽성차주우구민진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용'
    $common = '^(강의장|강의실|상담실|진행팀|조장님|도우미|명상실|안내문|이동시|점심시|저녁시|아침시|휴게실|화장실|주차장|사무실|기숙사|일정표|배치도|참가자|진행자|자리표|명찰용|신청자|전체반|오전반|오후반|준비물|마무리|소감문|이름표)$'
    $unknown = @()
    $near = @()
    $seen = @{}
    $unknownLocations = @{}
    foreach ($cell in $cells) {
        $whole = (ConvertTo-NameKey $cell.Text) -replace '(조장|도우미|팀장)$', ''
        if ($whole.Length -eq 3 -and $whole -match '^[가-힣]{3}$' -and $surnames.Contains([string]$whole[0]) -and $whole -notmatch $common) {
            if (-not $bg.Contains($whole) -and -not $removedSeen.ContainsKey($whole) -and -not $unknownLocations.ContainsKey($cell.Where)) {
                $unknownLocations[$cell.Where] = $true
                $unknown += ("| {0} |" -f $cell.Where)
            }
        }
        if ($missingKeys.Count -gt 0 -and $missingKeys.Count -le 30) {
            $tokens = @($cell.Text -split '[^가-힣]+') + @($whole)
            foreach ($tok in $tokens) {
                if ($tok.Length -lt 2 -or $tok.Length -gt 5 -or $bg.Contains($tok)) { continue }
                foreach ($m in $missingKeys) {
                    $sig = $m + '/' + $cell.Where
                    if (-not $seen.ContainsKey($sig) -and (Test-NearName $m $tok)) {
                        $seen[$sig] = $true
                        $near += ("| {0} | {1} |" -f $bg[$m][0].Name, $cell.Where)
                    }
                }
            }
        }
    }
    Add-Table '이름 철자가 다른 것 같음' @('기준의 이름', '위치') $near
    Add-Table '기준에 없는데 이름처럼 보이는 칸 (강사·진행팀·일반 낱말일 수 있음, 눈으로 확인)' @('위치') $unknown
    Add-DuplicateSection '기준' $bg
    Add-PhoneSection '기준' $BaseTable
}

# 이름 열이 옆으로 여러 번 나오는 표(조별로 나란히 적은 표)는 칸 전체에서 찾아야 빠지지 않습니다.
function Test-SideBySide($Block) {
    $at = Find-Header $Block ''
    if ($at -lt 0) { return $false }
    $n = @($Block.Rows[$at].Cells.Values | Where-Object { ($_ -replace '\s', '') -match '^(이름|성명|성함|참가자|참가자명)(\(.*\))?$' }).Count
    return ($n -ge 2)
}

function Add-SheetNotices($Blocks, $Used, [string]$Role, [switch]$ListOthers) {
    $unread = @($Blocks | Where-Object { $_.Kind -eq 'unread' } | ForEach-Object { Format-Cell $_.Label 60 })
    $hidden = @($Blocks | Where-Object { $_.IsHidden -and $_.Label -ne $Used.Label } | ForEach-Object { Format-Cell $_.Label 60 })
    if ($unread.Count -gt 0) { Add-Line ("- {0}에서 읽지 못한 시트: {1}" -f $Role, ($unread -join ', ')) }
    if ($hidden.Count -gt 0) { Add-Line ("- {0}에서 건너뛴 숨긴 시트: {1}" -f $Role, ($hidden -join ', ')) }
    if ($Used.IsHidden) { Add-Line ("- {0}에서 지정한 숨긴 시트를 읽었습니다." -f $Role) }
    if ($ListOthers) {
        $others = @($Blocks | Where-Object { $_.Label -ne $Used.Label -and $_.Kind -eq 'table' } | ForEach-Object { Format-Cell $_.Label 60 })
        if ($others.Count -gt 0) { Add-Line ("- {0}에서 이번에 대조하지 않은 다른 시트: {1}" -f $Role, ($others -join ', ')) }
    }
}

# ---------- 업무 폴더 안에서 새 결과·사본 만들기 ----------

function Get-ResultRoot([string]$Folder) {
    if (-not $Folder -or -not (Test-Path -LiteralPath $Folder -PathType Container)) {
        Stop-WithMessage '-WorkDir 에 실제 업무 폴더를 적어 주세요.'
    }
    $work = Get-Item -LiteralPath $Folder -Force
    if ($work.PSProvider.Name -ne 'FileSystem' -or ($work.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        Stop-WithMessage '업무 폴더는 바로가기가 아닌 일반 파일 폴더여야 합니다.'
    }
    return (Join-Path $work.FullName '결과')
}

function Get-SafeResultPath([string]$ResultRoot, [string]$Requested) {
    $dest = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Requested)
    $prefix = $ResultRoot + [IO.Path]::DirectorySeparatorChar
    $comparison = [StringComparison]::Ordinal
    if ($env:OS -eq 'Windows_NT') { $comparison = [StringComparison]::OrdinalIgnoreCase }
    if (-not $dest.StartsWith($prefix, $comparison)) {
        Stop-WithMessage '저장 위치는 업무 폴더의 결과 폴더 안이어야 합니다.'
    }
    $relative = $dest.Substring($prefix.Length)
    if ($relative -match '[:<>|?*"\x00-\x1f]|[. ](?:[/\\]|$)' -or
        ($relative -split '[/\\]') -match '^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9]|CONIN\$|CONOUT\$)(?:\..*)?$') {
        Stop-WithMessage '결과 이름에 사용할 수 없는 글자 또는 이름이 있습니다.'
    }
    $current = $dest
    while ($true) {
        $item = Get-Item -LiteralPath $current -Force -ErrorAction SilentlyContinue
        if ($null -ne $item -and ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            Stop-WithMessage '결과를 바로가기나 연결된 폴더에 저장할 수 없습니다.'
        }
        if ([string]::Equals($current, $ResultRoot, $comparison)) { break }
        $current = [IO.Path]::GetDirectoryName($current)
    }
    return $dest
}

function Write-NewText([string]$Destination, [string]$Text) {
    $bytes = [Text.Encoding]::UTF8.GetBytes($Text)
    $stream = [IO.File]::Open($Destination, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
        try {
            $bom = [byte[]](0xEF, 0xBB, 0xBF)
            $stream.Write($bom, 0, $bom.Length)
            $stream.Write($bytes, 0, $bytes.Length)
        }
        finally { $stream.Dispose() }
    }
    catch {
        [IO.File]::Delete($Destination)
        throw
    }
}

function Write-Report {
    $text = $script:Report -join "`r`n"
    if ($Out) {
        $null = Get-SafeResultPath $script:ReportRoot $script:ReportPath
        try { Write-NewText $script:ReportPath ($text + "`r`n") }
        catch [IO.IOException] {
            if (Test-Path -LiteralPath $script:ReportPath) { Stop-WithMessage '이미 있는 결과 파일입니다. 새 이름으로 저장해 주세요.' }
            throw
        }
    }
    Write-Output $text
    if ($Out) { Write-Output '결과를 저장했습니다.' }
}

function Copy-Verified([string]$Source, [string]$Destination) {
    $before = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
    $inputStream = [IO.File]::Open($Source, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    $created = $false
    try {
        $outputStream = [IO.File]::Open($Destination, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        $created = $true
        try { $inputStream.CopyTo($outputStream) }
        finally { $outputStream.Dispose() }
        $copied = (Get-FileHash -LiteralPath $Destination -Algorithm SHA256).Hash
        $after = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
        if ($before -ne $after -or $before -ne $copied) { throw '사본 내용이 원본과 일치하지 않습니다.' }
    }
    catch {
        if ($created) { [IO.File]::Delete($Destination) }
        throw
    }
    finally { $inputStream.Dispose() }
}

# 다른 로컬 스크립트에서 불러올 때는 위의 공통 함수만 가져옵니다.
if ($MyInvocation.InvocationName -eq '.') { return }
$script:RunRoster = $true

try {
    if (-not $Action) { Stop-WithMessage '-Action 에 info, find, compare, backup 중 하나를 적어 주세요.' }
    if ($Aliases -and ($Action -ne 'compare' -or $Mode -eq 'scan')) { Stop-WithMessage '가명 사본은 표 대조에 쓸 수 있습니다.' }
    if ($Out) {
        $script:ReportRoot = Get-ResultRoot $WorkDir
        $script:ReportPath = Get-SafeResultPath $script:ReportRoot $Out
        if (Test-Path -LiteralPath $script:ReportPath) { Stop-WithMessage '이미 있는 결과 파일입니다. 새 이름으로 저장해 주세요.' }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($script:ReportPath))
    }
    switch ($Action) {
        'info' {
            foreach ($file in (Expand-Paths $Path)) {
                Add-Line ("# {0}" -f (Format-Cell ([IO.Path]::GetFileName($file)) 80))
                $ext = [IO.Path]::GetExtension($file).ToLowerInvariant()
                if ($script:ReadableExt -notcontains $ext) {
                    Add-Line '이 도구가 읽지 못하는 형식입니다.'
                    continue
                }
                try { $blocks = Read-Blocks $file }
                catch {
                    Add-Line '파일을 읽지 못했습니다. 형식과 암호를 확인해 주세요.'
                    continue
                }
                Add-SheetNotices $blocks $null '이 파일'
                foreach ($b in $blocks) {
                    if ($b.Kind -in @('hidden', 'unread')) { continue }
                    Add-Line ''
                    Add-Line ("## {0} — 내용 있는 줄 {1}개" -f (Format-Cell $b.Label 60), $b.Rows.Count)
                    if ($b.Kind -ne 'table' -or $b.Rows.Count -eq 0) { continue }
                    $headerAt = Find-Header $b ''
                    if ($headerAt -lt 0) {
                        Add-Line '이름 제목을 찾지 못했습니다. 원본에서 이름 열의 알파벳 위치를 확인해 주세요.'
                        continue
                    }
                    $header = $b.Rows[$headerAt]
                    $safeColumns = @{}
                    $parts = foreach ($k in ($header.Cells.Keys | Sort-Object)) {
                        $kind = Get-SafeField $header.Cells[$k]
                        if ($kind -in @('이름', '조', '상태')) { $safeColumns[$k] = $kind }
                        "{0}={1}" -f (Get-ColumnLetter $k), $kind
                    }
                    Add-Line ("- 제목 {0}행: {1}" -f $header.Number, ($parts -join ' · '))
                    foreach ($row in ($b.Rows | Select-Object -Skip ($headerAt + 1) -First 5)) {
                        $parts = foreach ($k in ($safeColumns.Keys | Sort-Object)) {
                            $value = [string]$row.Cells[$k]
                            if ($safeColumns[$k] -eq '이름') { $value = ConvertTo-NameKey $value }
                            "{0}={1}" -f (Get-ColumnLetter $k), (Get-SafeValue $safeColumns[$k] $value)
                        }
                        Add-Line ("- {0}행: {1}" -f $row.Number, ($parts -join ' · '))
                    }
                }
                Add-Line ''
            }
            Write-Report
        }
        'find' {
            $key = ConvertTo-NameKey $Name
            if ($key.Length -lt 2) { Stop-WithMessage '-Name 에 찾을 이름을 두 글자 이상 적어 주세요.' }
            $regex = New-Object System.Text.RegularExpressions.Regex((Get-NameRegex $key))
            $found = @()
            $near = @()
            $unread = @()
            $count = 0
            Add-Line ("# '{0}' 찾기" -f (Get-SafeValue '이름' $key))
            foreach ($file in (Expand-Paths $Path)) {
                $ext = [IO.Path]::GetExtension($file).ToLowerInvariant()
                $short = Format-Cell ([IO.Path]::GetFileName($file)) 80
                if ($script:ReadableExt -notcontains $ext) {
                    if ($script:UnreadableExt -contains $ext) { $unread += ("| {0} | 이 형식은 읽지 못함 |" -f $short) }
                    continue
                }
                try { $blocks = Read-Blocks $file }
                catch {
                    $unread += ("| {0} | 파일을 읽지 못함 |" -f $short)
                    continue
                }
                $count++
                Add-SheetNotices $blocks $null $short
                foreach ($b in $blocks) {
                    if ($b.Kind -in @('hidden', 'unread')) { continue }
                    foreach ($row in $b.Rows) {
                        foreach ($c in ($row.Cells.Keys | Sort-Object)) {
                            $text = [string]$row.Cells[$c]
                            if ($regex.IsMatch($text)) {
                                $found += ("| {0} | {1} |" -f $short, (Get-Location $b $row $c))
                            }
                            else {
                                foreach ($tok in ($text -split '[^가-힣]+')) {
                                    if ($tok.Length -le 5 -and (Test-NearName $key $tok)) {
                                        $near += ("| {0} | {1} |" -f $short, (Get-Location $b $row $c))
                                        break
                                    }
                                }
                            }
                        }
                    }
                }
            }
            Add-Line ("- 읽은 파일 {0}개" -f $count)
            Add-Table '이름이 나온 곳' @('파일', '위치') $found
            Add-Table '비슷한 이름 (오타인지 다른 사람인지 확인)' @('파일', '위치') $near
            Add-Table '읽지 못한 파일 (사람이 직접 확인)' @('파일', '이유') $unread
            Add-Line ''
            Add-Line '그림·사진 속 글자와 온라인 구글 시트 원본은 찾지 못합니다.'
            Write-Report
        }
        'compare' {
            if (-not $Base -or -not $Target) { Stop-WithMessage '-Base(기준 명단)와 -Target(대조할 파일)을 모두 적어 주세요.' }
            Add-Line '# 명단 대조 결과'
            Add-Line ''
            $baseBlocks = Read-Blocks $Base $BaseSheet
            $usedBase = Select-Block $baseBlocks $BaseSheet '기준 파일'
            Add-Line ("- 기준 파일: {0} ({1})" -f (Format-Cell ([IO.Path]::GetFileName($Base)) 80), (Format-Cell $usedBase.Label 60))
            Add-SheetNotices $baseBlocks $usedBase '기준 파일' -ListOthers
            $baseTable = Read-People $usedBase $BaseName $BasePhone $Exclude '기준' -UseAliases:$Aliases
            if ($null -eq $baseTable) { Stop-WithMessage '기준 명단 이름 열을 찾지 못했습니다. info 로 열을 확인한 뒤 -BaseName 을 적어 주세요.' }
            $targetBlocks = Read-Blocks $Target $TargetSheet
            $targetTable = $null
            $targetBlock = $null
            if ($Mode -ne 'scan' -or $TargetSheet -or $Aliases) {
                $targetBlock = Select-Block $targetBlocks $TargetSheet '대상 파일'
                $sideBySide = ($Mode -eq 'auto' -and -not $TargetName -and (Test-SideBySide $targetBlock))
                if ($Mode -ne 'scan' -and $targetBlock.Kind -ne 'text' -and -not $sideBySide) {
                    $targetTable = Read-People $targetBlock $TargetName $TargetPhone '' '대상' -UseAliases:$Aliases
                }
                if (($Mode -eq 'table' -or $Aliases) -and $null -eq $targetTable) {
                    Stop-WithMessage '대상에서 이름 열을 찾지 못했습니다. -TargetName 을 확인해 주세요.'
                }
            }
            $scanBlocks = @($targetBlocks | Where-Object { $_.Kind -notin @('hidden', 'unread') })
            if ($null -ne $targetTable -or $TargetSheet) { $scanBlocks = @($targetBlock) }
            $labels = ($scanBlocks | ForEach-Object { Format-Cell $_.Label 60 }) -join ', '
            Add-Line ("- 대상 파일: {0} ({1})" -f (Format-Cell ([IO.Path]::GetFileName($Target)) 80), $labels)
            if ($null -ne $targetTable -or $TargetSheet) {
                Add-SheetNotices $targetBlocks $targetBlock '대상 파일' -ListOthers
            }
            else { Add-SheetNotices $targetBlocks $null '대상 파일' }
            if ($null -ne $targetTable) { Compare-Tables $baseTable $targetTable -UseAliases:$Aliases }
            else {
                if ($scanBlocks.Count -eq 0) { Stop-WithMessage '대상에 검색할 수 있는 시트가 없습니다.' }
                Compare-Scan $baseTable $scanBlocks
            }
            Write-Report
        }
        'backup' {
            $root = Get-ResultRoot $WorkDir
            $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
            $folder = $stamp + '-' + [guid]::NewGuid().ToString('N').Substring(0, 12)
            $dest = Get-SafeResultPath $root (Join-Path (Join-Path $root '원본사본') $folder)
            $files = Expand-Paths $Path
            [void][IO.Directory]::CreateDirectory($dest)
            Add-Line ("# 고치기 전 사본 — {0}" -f $stamp)
            Add-Line ''
            Add-Line '| 원본 | 사본 | 확인 |'
            Add-Line '|---|---|---|'
            $names = @{}
            foreach ($file in $files) {
                $leaf = [IO.Path]::GetFileName($file)
                $copyName = $leaf
                $i = 1
                while ($names.ContainsKey($copyName)) {
                    $i++
                    $copyName = [IO.Path]::GetFileNameWithoutExtension($leaf) + "_$i" + [IO.Path]::GetExtension($leaf)
                }
                $names[$copyName] = $true
                $copy = Get-SafeResultPath $root (Join-Path $dest $copyName)
                try { Copy-Verified $file $copy }
                catch {
                    Add-Line '사본 내용을 확인하지 못했습니다. 원본은 고치지 마세요.'
                    throw
                }
                Add-Line ("| {0} | 결과/원본사본/{1}/{2} | 원본과 내용 같음 |" -f (Format-Cell $leaf 80), $folder, (Format-Cell $copyName 80))
            }
            Write-Report
        }
    }
    exit 0
}
catch {
    $script:Report | Write-Output
    Write-Output '파일을 처리하지 못했습니다. 파일 형식, 암호, 저장 폴더 권한을 확인해 주세요.'
    exit 1
}
