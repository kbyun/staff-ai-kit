# 자리배치표 시험용 OOXML과 CSV. 실제 자료 없이 새 폴더에서 실행합니다.
param([string]$Destination)

if (-not $Destination) {
    $check = Join-Path ([IO.Path]::GetTempPath()) ('seat-fixtures-' + [Guid]::NewGuid().ToString('N'))
    try {
        $null = & $PSCommandPath -Destination $check
        if (@(Get-ChildItem -LiteralPath $check -File).Count -ne 7) { throw '자리표 시험 자료 파일 수가 다릅니다.' }
        '자리표 합성 자료 생성 확인'
    }
    finally {
        if ([IO.Directory]::Exists($check)) { [IO.Directory]::Delete($check, $true) }
    }
    return
}

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$utf8 = [Text.UTF8Encoding]::new($false)
$utf8Bom = [Text.UTF8Encoding]::new($true)
$a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$p = 'http://schemas.openxmlformats.org/presentationml/2006/main'
$r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
$destinationPath = [IO.Path]::GetFullPath($Destination)
if ([IO.Directory]::Exists($destinationPath) -or [IO.File]::Exists($destinationPath)) { throw '시험 자료용으로 새 폴더를 지정하세요.' }
$null = [IO.Directory]::CreateDirectory($destinationPath)

function Save-Part($Zip, $Name, $Text) {
    $entry = $Zip.CreateEntry($Name).Open()
    try { $data = $utf8.GetBytes($Text); $entry.Write($data, 0, $data.Length) }
    finally { $entry.Dispose() }
}

function New-Shape($Id, $Text, $X, $Y) {
    return '<p:sp><p:nvSpPr><p:cNvPr id="{0}" name="상자 {0}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{2}" y="{3}"/><a:ext cx="2800000" cy="410000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2800"><a:latin typeface="Calibri"/><a:ea typeface="맑은 고딕"/></a:rPr><a:t>{1}</a:t></a:r></a:p></p:txBody></p:sp>' -f $Id,$Text,$X,$Y
}

function New-Title($Text, $Hall) {
    $body = (New-Shape 2 '15차 나들이' 1000000 500000) + (New-Shape 3 "$Text 자리배치표" 1000000 1300000)
    if ($Hall) { $body += New-Shape 4 $Hall 1000000 2200000 }
    return $body
}

function New-Cell($Text, $Color, [bool]$Direct) {
    $fill = '<a:schemeClr val="{0}"/>' -f $Color
    if ($Direct) { $fill = '<a:srgbClr val="F79646"/>' }
    return '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="3600"><a:ea typeface="맑은 고딕"/></a:rPr><a:t>{0}</a:t></a:r></a:p></a:txBody><a:tcPr marL="91440" marR="91440"><a:solidFill>{1}</a:solidFill></a:tcPr></a:tc>' -f $Text,$fill
}

function New-Table($Text, $Matrix, [bool]$Header, [bool]$Labels, [bool]$Groups, [int]$Width = 1500000) {
    $offset = [int]$Header
    $cols = $Matrix[0].Count + $offset
    $rows = $Matrix.Count
    $body = (New-Shape 2 '스크린' 4700000 200000) + (New-Shape 3 $Text 8000000 200000) + (New-Shape 4 '합반(금, 토 저녁, 일)' 700000 700000)
    $body += New-Shape 5 '가상 안내 문구' 700000 6100000
    $body += '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="자리 표"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1000000" y="1400000"/><a:ext cx="{0}" cy="{1}"/></p:xfrm><a:graphic><a:graphicData uri="{2}/table"><a:tbl><a:tblPr/><a:tblGrid>' -f ($Width * $cols),(900000 * ($rows + $offset)),$a
    $body += ('<a:gridCol w="{0}"/>' -f $Width) * $cols
    $body += '</a:tblGrid>'
    if ($Header) {
        $body += '<a:tr h="900000">' + (New-Cell '1열' 'bg1' $false)
        foreach ($column in 0..($cols - 2)) { $body += New-Cell ([string]'가나다라마바사아자차'[$column]) 'bg1' $false }
        $body += '</a:tr>'
    }
    $palette = @('bg1','accent6','accent5','accent3','accent4')
    for ($i = 0; $i -lt $rows; $i++) {
        $body += '<a:tr h="900000">'
        if ($Header) {
            $name = ''
            if ($i) { $name = '{0}열' -f ($i + 1) }
            $body += New-Cell $name 'bg1' $false
        }
        for ($j = 0; $j -lt $Matrix[$i].Count; $j++) {
            $group = $Matrix[$i][$j]
            $name = ''
            if ($group) { $name = '옛자리{0}{1}' -f ($i + 1),($j + 1) }
            $color = 'accent1'
            if ($Groups) { $color = $palette[$group] }
            $body += New-Cell $name $color ($Groups -and $i -eq 1 -and $j -eq 1)
        }
        $body += '</a:tr>'
    }
    $body += '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
    if ($Labels) {
        $id = 7
        foreach ($n in 1..4) {
            $x = 1010000 + (($n - 1) % 2 * 3 + $offset) * $Width
            $y = 1230000 + ([Math]::Floor(($n - 1) / 2) * 2 + $offset) * 900000
            $body += New-Shape $id ("${n}조") $x $y
            $id++
        }
    }
    return $body
}

function New-Theme {
    $palette = [ordered]@{ dk1 = '000000'; lt1 = 'FFFFFF'; dk2 = '203864'; lt2 = 'E7E6E6'; accent1 = '4472C4'; accent2 = 'ED7D31'
        accent3 = 'A5A5A5'; accent4 = 'FFC000'; accent5 = '5B9BD5'; accent6 = '70AD47'; hlink = '0563C1'; folHlink = '954F72' }
    $colors = $(foreach ($key in $palette.Keys) { '<a:{0}><a:srgbClr val="{1}"/></a:{0}>' -f $key,$palette[$key] }) -join ''
    $font = '<a:latin typeface="Calibri"/><a:ea typeface="맑은 고딕"/><a:cs typeface=""/>'
    $fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    return ('<a:theme xmlns:a="{0}" name="합성"><a:themeElements><a:clrScheme name="합성">{1}</a:clrScheme>' +
        '<a:fontScheme name="합성"><a:majorFont>{2}</a:majorFont><a:minorFont>{2}</a:minorFont></a:fontScheme>' +
        '<a:fmtScheme name="합성"><a:fillStyleLst>{3}</a:fillStyleLst><a:lnStyleLst>{4}</a:lnStyleLst>' +
        '<a:effectStyleLst>{5}</a:effectStyleLst><a:bgFillStyleLst>{3}</a:bgFillStyleLst></a:fmtScheme>' +
        '</a:themeElements></a:theme>') -f $a,$colors,$font,($fill * 3),(("<a:ln w=`"12700`">$fill</a:ln>") * 3),('<a:effectStyle><a:effectLst/></a:effectStyle>' * 3)
}

$matrix = @(@(1,1,1,2,2,2),@(1,1,1,2,2,2),@(3,3,1,2,4,4),@(3,3,3,4,4,4))
function Save-Deck([string]$Name, [bool]$Headers, [bool]$Hidden, [int]$Width = 1500000, [int]$SmallWidth = $Width) {
    $slides = @(
        (New-Title '합반' ''), (New-Table '합반' $matrix $Headers $false $true $Width), (New-Table '합반' $matrix $Headers $true $true $Width),
        (New-Title '분반(1과정)' '큰 강의장'), (New-Table '분반(1과정)' $matrix $Headers $false $false $Width),
        (New-Title '분반(2과정)' '작은 강의장'), (New-Table '분반(2과정)' @(@(1,1,1),@(1,1,1)) $Headers $false $false $SmallWidth)
    )
    $file = [IO.File]::Open((Join-Path $destinationPath $Name), 'CreateNew')
    $zip = [IO.Compression.ZipArchive]::new($file, 'Create', $false)
    try {
        $treeStart = '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        $tree = $treeStart + '</p:spTree>'
        $ids = ''
        $relations = '<Relationship Id="rIdMaster" Type="{0}/slideMaster" Target="slideMasters/slideMaster1.xml"/>' -f $r
        $types = '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        for ($i = 1; $i -le $slides.Count; $i++) {
            $ids += '<p:sldId id="{0}" r:id="rId{1}"/>' -f (255 + $i),$i
            $relations += '<Relationship Id="rId{0}" Type="{1}/slide" Target="slides/slide{0}.xml"/>' -f $i,$r
            $types += '<Override PartName="/ppt/slides/slide{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' -f $i
            $show = ''
            if ($Hidden -and $i -eq 3) { $show = ' show="0"' }
            Save-Part $zip "ppt/slides/slide$i.xml" ('<p:sld xmlns:p="{0}" xmlns:a="{1}"{2}><p:cSld>{3}{4}</p:spTree></p:cSld></p:sld>' -f $p,$a,$show,$treeStart,$slides[$i-1])
            Save-Part $zip "ppt/slides/_rels/slide$i.xml.rels" ('<Relationships xmlns="{0}"><Relationship Id="rId1" Type="{1}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>' -f $rel,$r)
        }
        $types += '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        Save-Part $zip '[Content_Types].xml' ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{0}</Types>' -f $types)
        Save-Part $zip '_rels/.rels' ('<Relationships xmlns="{0}"><Relationship Id="rId1" Type="{1}/officeDocument" Target="ppt/presentation.xml"/></Relationships>' -f $rel,$r)
        Save-Part $zip 'ppt/presentation.xml' ('<p:presentation xmlns:p="{0}" xmlns:r="{1}"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst><p:sldIdLst>{2}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>' -f $p,$r,$ids)
        Save-Part $zip 'ppt/_rels/presentation.xml.rels' ('<Relationships xmlns="{0}">{1}</Relationships>' -f $rel,$relations)
        Save-Part $zip 'ppt/slideLayouts/slideLayout1.xml' ('<p:sldLayout xmlns:p="{0}" xmlns:a="{1}" type="blank"><p:cSld>{2}</p:cSld></p:sldLayout>' -f $p,$a,$tree)
        Save-Part $zip 'ppt/slideLayouts/_rels/slideLayout1.xml.rels' ('<Relationships xmlns="{0}"><Relationship Id="rId1" Type="{1}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>' -f $rel,$r)
        Save-Part $zip 'ppt/slideMasters/slideMaster1.xml' ('<p:sldMaster xmlns:p="{0}" xmlns:a="{1}" xmlns:r="{2}"><p:cSld>{3}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>' -f $p,$a,$r,$tree)
        Save-Part $zip 'ppt/slideMasters/_rels/slideMaster1.xml.rels' ('<Relationships xmlns="{0}"><Relationship Id="rId1" Type="{1}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="{1}/theme" Target="../theme/theme1.xml"/></Relationships>' -f $rel,$r)
        Save-Part $zip 'ppt/theme/theme1.xml' (New-Theme)
    }
    finally { $zip.Dispose() }
}

Save-Deck 'template.pptx' $false $false
Save-Deck 'headings.pptx' $true $false
Save-Deck 'lecture.pptx' $false $true
Save-Deck 'narrow.pptx' $false $false 1200000
Save-Deck 'hall-widths.pptx' $false $false 1500000 1100000

$csv = [Collections.Generic.List[string]]::new()
$csv.Add("이름,성별,합반 조,합반 조장,`"참가자1`n:과정 선택`",참고사항,상담순서")
$groups = @(1) * 7 + @(2) * 7 + @(3) * 5 + @(4) * 5
for ($i = 0; $i -lt $groups.Count; $i++) {
    $gender = @('남','여','모름')[$i % 3]
    $split = 1
    if ($i % 4 -eq 3) { $split = 2 }
    $csv.Add(('가상{0:D2},{1},{2},가상조장,{3}과정,EXCLUDED-NOTE,EXCLUDED-ORDER' -f ($i + 1),$gender,$groups[$i],$split))
}
$csv.Add('가상조장,여,1,조장,,EXCLUDED-NOTE,EXCLUDED-ORDER')
[IO.File]::WriteAllLines((Join-Path $destinationPath 'manual.csv'), $csv.ToArray(), $utf8Bom)
[IO.File]::WriteAllText((Join-Path $destinationPath 'expected.json'), (ConvertTo-Json -InputObject $matrix -Compress), $utf8)
return $destinationPath
