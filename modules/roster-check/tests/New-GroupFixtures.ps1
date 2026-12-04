# 조 배정 시험용 가짜 명단 만들기. 모든 이름·센터·값은 지어낸 것이고, 같은 인자면 늘 같은 자료가 나옵니다.
# Test-GroupAssign.ps1 과 Invoke-GroupAssignDemo.ps1 이 불러 씁니다. 따로 실행하면 만들기만 확인하고 끝납니다.

$script:FakeFamily = @('김', '이', '박', '최', '정', '강', '조', '윤', '장', '임', '한', '오', '서', '신', '권', '황')
$script:FakeGiven = @('하늘', '바다', '나무', '솔', '별', '봄', '여름', '가을', '겨울', '달', '빛', '들', '샘', '숲', '이슬', '구름', '보라', '다솜', '한결', '누리')
$script:FakeCenters = @('가람', '나래', '다온', '라온', '마루', '바른', '사랑', '아라', '자람', '차오름', '카라', '타래', '파랑', '하람', '고운', '노을')

function Get-FakeName([int]$Index) {
    $family = $script:FakeFamily[$Index % $script:FakeFamily.Count]
    $given = $script:FakeGiven[[int][Math]::Floor($Index / $script:FakeFamily.Count) % $script:FakeGiven.Count]
    $round = [int][Math]::Floor($Index / ($script:FakeFamily.Count * $script:FakeGiven.Count))
    if ($round -gt 0) { $given = $given + $script:FakeGiven[$round % $script:FakeGiven.Count] }
    return $family + $given
}

# 과정마다 사람을 만듭니다. $Spec 예: @(@{ course='과정생'; count=48; centers=12; men=24 }, ...)
function New-FakePeople($Spec, [int]$Start = 0) {
    $people = New-Object System.Collections.Generic.List[object]
    $index = $Start
    $centerOffset = 0
    foreach ($course in $Spec) {
        $men = $course.count / 2
        if ($null -ne $course.men) { $men = $course.men }
        $centerCount = 8
        if ($null -ne $course.centers) { $centerCount = $course.centers }
        for ($i = 0; $i -lt $course.count; $i++) {
            $gender = '여'
            # 남자를 센터와 연령에 고르게 흩어 둡니다.
            if (($i * 7919) % $course.count -lt $men) { $gender = '남' }
            $year = 1952 + (($i * 11) % 44)
            if ($null -ne $course.year) { $year = $course.year }
            $center = $script:FakeCenters[($centerOffset + ($i % $centerCount)) % $script:FakeCenters.Count] + '센터'
            if ($course.center_of) { $center = & $course.center_of $i }
            $people.Add([ordered]@{
                '이름' = (Get-FakeName $index); '성별' = $gender
                '생년월일' = ('{0}-{1:D2}-{2:D2}' -f $year, (1 + ($i * 5) % 12), (1 + ($i * 3) % 28))
                '연락처' = ('PHONE-MARKER-{0:D4}' -f $index); '주소' = ('ADDR-MARKER-{0:D4}' -f $index)
                '과정' = $course.course; '센터' = $center; '상태' = '참가'; '상담메모' = ('COUNSEL-MARKER-{0:D4}' -f $index)
            })
            $index++
        }
        $centerOffset += $centerCount
    }
    return , $people
}

function ConvertTo-FakeCsvText($Rows, [string[]]$Columns, [string]$Delimiter = ',') {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add(($Columns -join $Delimiter))
    foreach ($row in $Rows) {
        $cells = foreach ($column in $Columns) {
            $value = [string]$row[$column]
            if ($value.Contains($Delimiter) -or $value.Contains('"')) { $value = '"' + $value.Replace('"', '""') + '"' }
            $value
        }
        $lines.Add(($cells -join $Delimiter))
    }
    return ($lines.ToArray() -join "`r`n") + "`r`n"
}

function Write-FakeText([string]$Path, [string]$Text, [string]$Encoding = 'utf8bom') {
    $dir = [IO.Path]::GetDirectoryName($Path)
    if (-not [IO.Directory]::Exists($dir)) { $null = [IO.Directory]::CreateDirectory($dir) }
    if ($Encoding -eq 'cp949') {
        try { [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance) } catch { }
        [IO.File]::WriteAllBytes($Path, [Text.Encoding]::GetEncoding(949).GetBytes($Text))
    }
    elseif ($Encoding -eq 'utf8') { [IO.File]::WriteAllText($Path, $Text, (New-Object Text.UTF8Encoding($false))) }
    else { [IO.File]::WriteAllText($Path, $Text, (New-Object Text.UTF8Encoding($true))) }
}

function Write-FakeCsv([string]$Path, $Rows, [string[]]$Columns, [string]$Encoding = 'utf8bom', [string]$Prefix = '') {
    Write-FakeText $Path ($Prefix + (ConvertTo-FakeCsvText $Rows $Columns)) $Encoding
}

function Write-FakeTsv([string]$Path, $Rows, [string[]]$Columns) {
    Write-FakeText $Path (ConvertTo-FakeCsvText $Rows $Columns "`t") 'utf8'
}

# 엑셀 없이 아주 작은 xlsx 를 만듭니다. 숫자로 보이는 값($Numbers 의 칸)은 숫자 칸으로 넣습니다.
function Write-FakeXlsx([string]$Path, $Rows, [string[]]$Columns, [string[]]$Numbers = @(), [string]$SheetName = '최종명단') {
    Add-Type -AssemblyName System.IO.Compression
    $dir = [IO.Path]::GetDirectoryName($Path)
    if (-not [IO.Directory]::Exists($dir)) { $null = [IO.Directory]::CreateDirectory($dir) }
    if ([IO.File]::Exists($Path)) { [IO.File]::Delete($Path) }
    $escape = { param($t) [Security.SecurityElement]::Escape([string]$t) }
    $sheet = New-Object Text.StringBuilder
    [void]$sheet.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
    $all = New-Object System.Collections.Generic.List[object]
    $header = [ordered]@{}
    foreach ($column in $Columns) { $header[$column] = $column }
    $all.Add($header)
    foreach ($row in $Rows) { $all.Add($row) }
    for ($r = 0; $r -lt $all.Count; $r++) {
        [void]$sheet.Append(('<row r="{0}">' -f ($r + 1)))
        for ($c = 0; $c -lt $Columns.Count; $c++) {
            $letter = [string][char](65 + $c)
            $value = [string]$all[$r][$Columns[$c]]
            if ($r -gt 0 -and $Numbers -contains $Columns[$c] -and $value -match '\A\d+(\.\d+)?\z') {
                [void]$sheet.Append(('<c r="{0}{1}"><v>{2}</v></c>' -f $letter, ($r + 1), $value))
            }
            elseif ($value) {
                [void]$sheet.Append(('<c r="{0}{1}" t="inlineStr"><is><t>{2}</t></is></c>' -f $letter, ($r + 1), (& $escape $value)))
            }
        }
        [void]$sheet.Append('</row>')
    }
    [void]$sheet.Append('</sheetData></worksheet>')
    $files = [ordered]@{
        '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
        '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        'xl/workbook.xml' = ('<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="{0}" sheetId="1" r:id="rId1"/></sheets></workbook>' -f (& $escape $SheetName))
        'xl/_rels/workbook.xml.rels' = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
        'xl/worksheets/sheet1.xml' = $sheet.ToString()
    }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew)
    try {
        $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            foreach ($name in $files.Keys) {
                $entry = $zip.CreateEntry($name)
                $writer = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding($false)))
                try { $writer.Write($files[$name]) } finally { $writer.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $stream.Dispose() }
}

function New-FakeLeaders($Spec, [int]$Start = 500) {
    # $Spec 예: @(@{ course='과정생'; center='가람센터' }, ...)
    $list = New-Object System.Collections.Generic.List[object]
    $index = $Start
    foreach ($item in $Spec) {
        $row = [ordered]@{ '이름' = (Get-FakeName $index); '센터' = $item.center; '과정' = $item.course; '연락처' = ('PHONE-MARKER-L{0:D3}' -f $index); '조' = '' }
        if ($item.group) { $row['조'] = [string]$item.group }
        $list.Add($row)
        $index++
    }
    return , $list
}

$script:FakeRosterColumns = @('이름', '성별', '생년월일', '연락처', '주소', '과정', '센터', '상태', '상담메모')
$script:FakeLeaderColumns = @('이름', '센터', '과정', '연락처', '조')

if ($MyInvocation.InvocationName -ne '.') {
    $ErrorActionPreference = 'Stop'
    $a = New-FakePeople @(@{ course = '과정생'; count = 10 })
    $b = New-FakePeople @(@{ course = '과정생'; count = 10 })
    if ((ConvertTo-FakeCsvText $a $script:FakeRosterColumns) -cne (ConvertTo-FakeCsvText $b $script:FakeRosterColumns)) { throw '가짜 명단이 실행마다 다릅니다.' }
    Write-Output '조 배정 가짜 명단 만들기 확인 통과.'
}
