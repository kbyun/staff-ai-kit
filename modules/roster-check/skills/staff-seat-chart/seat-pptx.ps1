$script:Drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$script:Presentation = 'http://schemas.openxmlformats.org/presentationml/2006/main'
$script:OfficeRelations = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:PackageRelations = 'http://schemas.openxmlformats.org/package/2006/relationships'

function Read-SeatXml($Zip, [string]$Path, [switch]$Optional) {
    $entry = $Zip.GetEntry($Path)
    if (-not $entry -and $Optional) { return $null }
    if (-not $entry -or $entry.Length -gt 33554432) { Stop-Group 'unreadable_file' }
    $options = [Xml.XmlReaderSettings]::new()
    $options.DtdProcessing = 'Prohibit'
    $options.XmlResolver = $null
    $options.MaxCharactersInDocument = 33554432
    $stream = $entry.Open()
    try {
        $reader = [Xml.XmlReader]::Create($stream, $options)
        try {
            $doc = [Xml.XmlDocument]::new()
            $doc.XmlResolver = $null
            $doc.PreserveWhitespace = $true
            $doc.Load($reader)
            return $doc
        }
        finally { $reader.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Get-SeatRelationships($Zip, [string]$Part, [string]$Parent, [switch]$Optional) {
    $doc = Read-SeatXml $Zip $Part -Optional:$Optional
    $map = @{}
    if (-not $doc) { return $map }
    $base = [Uri]::new('https://package.invalid/' + $Parent)
    foreach ($node in $doc.DocumentElement.ChildNodes) {
        if ($node.LocalName -cne 'Relationship') { continue }
        $id = $node.GetAttribute('Id')
        if (-not $id -or $map.ContainsKey($id)) { Stop-Group 'unreadable_file' }
        $type = $node.GetAttribute('Type')
        $path = ''
        $target = $node.GetAttribute('Target')
        if ($node.GetAttribute('TargetMode') -cne 'External') {
            $uri = [Uri]::new($base, $target)
            if ($uri.Host -cne $base.Host -or $uri.Scheme -cne $base.Scheme -or $uri.Query -or $uri.Fragment -or $target.Contains('\')) {
                Stop-Group 'unreadable_file'
            }
            $path = [Uri]::UnescapeDataString($uri.AbsolutePath.TrimStart('/'))
        }
        $map[$id] = @{ path = $path; type = $type; node = $node }
    }
    return $map
}

function Get-SeatNamespaces($Doc) {
    $ns = [Xml.XmlNamespaceManager]::new($Doc.NameTable)
    $ns.AddNamespace('p', $script:Presentation)
    $ns.AddNamespace('a', $script:Drawing)
    return , $ns
}

function Get-SeatText($Node, $Ns) {
    return (@($Node.SelectNodes('.//a:t', $Ns) | ForEach-Object { $_.InnerText }) -join '').Trim()
}

function Set-SeatText($Body, $Ns, [string]$Text, [int]$Font = 0) {
    $doc = $Body.OwnerDocument
    $para = $Body.SelectSingleNode('./a:p', $Ns)
    if (-not $para) {
        $para = $doc.CreateElement('a','p',$script:Drawing)
        $null = $Body.AppendChild($para)
    }
    $run = $para.SelectSingleNode('./a:r', $Ns)
    if (-not $run) {
        $run = $doc.CreateElement('a','r',$script:Drawing)
        $end = $para.SelectSingleNode('./a:endParaRPr', $Ns)
        $null = $para.InsertBefore($run, $end)
    }
    $value = $run.SelectSingleNode('./a:t', $Ns)
    if (-not $value) {
        $value = $doc.CreateElement('a','t',$script:Drawing)
        $null = $run.AppendChild($value)
    }
    foreach ($node in $Body.SelectNodes('./a:p', $Ns)) {
        if ($node -ne $para) { $null = $Body.RemoveChild($node); continue }
        foreach ($other in $node.SelectNodes('./a:r|./a:br|./a:fld', $Ns)) {
            if ($other -ne $run) { $null = $node.RemoveChild($other) }
        }
    }
    $value.InnerText = $Text
    if ($Font -gt 0) {
        $properties = $run.SelectSingleNode('./a:rPr', $Ns)
        if (-not $properties) {
            $properties = $doc.CreateElement('a','rPr',$script:Drawing)
            $null = $run.PrependChild($properties)
        }
        $properties.SetAttribute('sz', [string]$Font)
    }
}

# 여러 글자 조각에 걸친 회차·분반 토큰도 기존 글꼴과 스타일 조각을 유지하며 바꿉니다.
function Update-SeatShapeText($Shape, $Ns, [string]$Pattern, [string]$Replacement) {
    if (-not $Pattern) { return }
    foreach ($para in $Shape.SelectNodes('./p:txBody/a:p', $Ns)) {
        $nodes = @($para.SelectNodes('.//a:t', $Ns))
        $text = ($nodes | ForEach-Object { $_.InnerText }) -join ''
        $matchesFound = [regex]::Matches($text, $Pattern)
        for ($i = $matchesFound.Count - 1; $i -ge 0; $i--) {
            $match = $matchesFound[$i]
            if ($match.Value -ceq $Replacement) { continue }
            $position = 0
            $put = $false
            foreach ($node in $nodes) {
                $length = $node.InnerText.Length
                $left = [Math]::Max(0, $match.Index - $position)
                $right = [Math]::Min($length, $match.Index + $match.Length - $position)
                if ($left -lt $right) {
                    $insert = ''
                    if (-not $put) { $insert = $Replacement; $put = $true }
                    $node.InnerText = $node.InnerText.Substring(0, $left) + $insert + $node.InnerText.Substring($right)
                }
                $position += $length
                if ($position -ge $match.Index + $match.Length) { break }
            }
        }
    }
}

function Get-SeatColor($Cell, $Ns) {
    $color = $Cell.SelectSingleNode('./a:tcPr/a:solidFill/*', $Ns)
    if (-not $color) { return '' }
    return $color.LocalName + ':' + $color.GetAttribute('val')
}

function Get-SeatColorMap($Override, $Master, $Inherited, $Ns) {
    $mapping = $Override.SelectSingleNode('./a:overrideClrMapping', $Ns)
    if ($mapping) { return $mapping }
    if ($Override.SelectSingleNode('./a:masterClrMapping', $Ns)) { return $Master }
    return $Inherited
}

function Read-SeatColorContext($Zip, $Slide, $Cache) {
    try {
        $rels = Get-SeatRelationships $Zip (Get-SeatPartRelsPath $Slide.path) $Slide.path -Optional
        if (@($rels.Values | Where-Object type -ceq "$script:OfficeRelations/themeOverride").Count) { return }
        $layout = @($rels.Values | Where-Object type -ceq "$script:OfficeRelations/slideLayout")
        if ($layout.Count -ne 1 -or $layout[0].path -cnotmatch '^ppt/slideLayouts/[^/]+\.xml$') { return }
        $layoutPath = $layout[0].path
        if (-not $Cache.ContainsKey($layoutPath)) {
            $rels = Get-SeatRelationships $Zip (Get-SeatPartRelsPath $layoutPath) $layoutPath -Optional
            if (@($rels.Values | Where-Object type -ceq "$script:OfficeRelations/themeOverride").Count) { return }
            $master = @($rels.Values | Where-Object type -ceq "$script:OfficeRelations/slideMaster")
            if ($master.Count -ne 1 -or $master[0].path -cnotmatch '^ppt/slideMasters/[^/]+\.xml$') { return }
            $masterPath = $master[0].path
            if (-not $Cache.ContainsKey($masterPath)) {
                $doc = Read-SeatXml $Zip $masterPath
                $map = $doc.SelectSingleNode('/p:sldMaster/p:clrMap', (Get-SeatNamespaces $doc))
                if (-not $map) { return }
                $rels = Get-SeatRelationships $Zip (Get-SeatPartRelsPath $masterPath) $masterPath -Optional
                $theme = @($rels.Values | Where-Object type -ceq "$script:OfficeRelations/theme")
                $palette = $null
                if ($theme.Count) {
                    if ($theme.Count -ne 1 -or $theme[0].path -cnotmatch '^ppt/theme/[^/]+\.xml$') { return }
                    $doc = Read-SeatXml $Zip $theme[0].path
                    $palette = $doc.SelectSingleNode('/a:theme/a:themeElements/a:clrScheme', (Get-SeatNamespaces $doc))
                    if (-not $palette) { return }
                }
                $Cache[$masterPath] = @{ map = $map; palette = $palette }
            }
            $masterContext = $Cache[$masterPath]
            $doc = Read-SeatXml $Zip $layoutPath
            $ns = Get-SeatNamespaces $doc
            $override = $doc.SelectSingleNode('/p:sldLayout/p:clrMapOvr', $ns)
            $map = $masterContext.map
            if ($override) { $map = Get-SeatColorMap $override $map $map $ns }
            $Cache[$layoutPath] = @{ map = $map; master = $masterContext.map; palette = $masterContext.palette }
        }
        $layoutContext = $Cache[$layoutPath]
        $map = $layoutContext.map
        $override = $Slide.doc.SelectSingleNode('/p:sld/p:clrMapOvr', $Slide.ns)
        if ($override) { $map = Get-SeatColorMap $override $layoutContext.master $map $Slide.ns }
        return @{ map = $map; palette = $layoutContext.palette }
    }
    catch {
        # 색 테마만 읽지 못한 경우 인원과 자리 비교는 계속합니다.
        return
    }
}

function Get-SeatVisibleFill($Cell, $Slide) {
    $ns = $Slide.ns
    if ($Cell.SelectSingleNode('./a:tcPr/a:noFill', $ns)) { return 'transparent' }
    $color = $Cell.SelectSingleNode('./a:tcPr/a:solidFill/*', $ns)
    if (-not $color) { return }
    $opacity = 100000
    $transforms = @($color.SelectNodes('./*', $ns))
    if ($transforms.Count) {
        if ($transforms.Count -ne 1 -or
            $transforms[0].NamespaceURI -cne $script:Drawing -or $transforms[0].LocalName -cne 'alpha' -or
            $transforms[0].GetAttribute('val') -notmatch '^\d{1,6}$') { return }
        $opacity = [int]$transforms[0].GetAttribute('val')
        if ($opacity -gt 100000) { return }
        if (-not $opacity) { return 'transparent' }
    }
    if ($color.NamespaceURI -cne $script:Drawing) { return }
    if ($color.LocalName -ceq 'schemeClr') {
        $context = $Slide.colors
        if (-not $context) { return }
        $role = $color.GetAttribute('val')
        if ($role -cnotmatch '^(?:accent[1-6]|bg[12]|lt[12]|dk[12]|tx[12]|hlink|folHlink)$') { return }
        $mapped = $context.map.GetAttribute($role)
        if ($mapped) { $role = $mapped }
        elseif ($role -cnotmatch '^(?:dk|lt)[12]$') { return }
        if ($role -cnotmatch '^(?:accent[1-6]|lt[12]|dk[12]|hlink|folHlink)$') { return }
        if (-not $context.palette) { return "scheme:$role/$opacity" }
        $color = $context.palette.SelectSingleNode("./a:$role/*", $ns)
        if (-not $color -or $color.SelectSingleNode('./*', $ns)) { return }
    }
    $rgb = ''
    if ($color.LocalName -ceq 'srgbClr') { $rgb = $color.GetAttribute('val') }
    elseif ($color.LocalName -ceq 'sysClr') { $rgb = $color.GetAttribute('lastClr') }
    if ($rgb -match '^[0-9a-f]{6}$') { return "rgb:$($rgb.ToUpperInvariant())/$opacity" }
}

function Set-SeatColor($Cell, $Ns, [string]$Color) {
    if (-not $Color) { return }
    $p = $Cell.SelectSingleNode('./a:tcPr', $Ns)
    $doc = $Cell.OwnerDocument
    if (-not $p) {
        $p = $doc.CreateElement('a','tcPr',$script:Drawing)
        $null = $Cell.AppendChild($p)
    }
    foreach ($fill in $p.SelectNodes('./a:noFill|./a:solidFill|./a:gradFill|./a:blipFill|./a:pattFill|./a:grpFill', $Ns)) {
        $null = $p.RemoveChild($fill)
    }
    $set = $doc.CreateElement('a','solidFill',$script:Drawing)
    $parts = $Color.Split(':')
    $value = $doc.CreateElement('a',$parts[0],$script:Drawing)
    $value.SetAttribute('val', $parts[1])
    $null = $set.AppendChild($value)
    $null = $p.InsertBefore($set, $p.SelectSingleNode('./a:cell3D|./a:extLst', $Ns))
}

function Read-SeatTable($Slide) {
    $ns = $Slide.ns
    $tables = @($Slide.doc.SelectNodes('/p:sld/p:cSld/p:spTree/p:graphicFrame/a:graphic/a:graphicData/a:tbl', $ns))
    if ($tables.Count -ne 1) { Stop-Group 'table_unreadable' @{ slide = $Slide.number } }
    $table = $tables[0]
    $rows = @($table.SelectNodes('./a:tr', $ns))
    $grid = @($table.SelectNodes('./a:tblGrid/a:gridCol', $ns))
    if (-not $rows.Count -or $rows.Count -gt 200 -or -not $grid.Count -or $grid.Count -gt 40) {
        Stop-Group 'table_unreadable' @{ slide = $Slide.number }
    }
    $columns = @($grid | ForEach-Object { [long]$_.GetAttribute('w') })
    if (@($columns | Where-Object { $_ -lt 10000 -or $_ -gt 50000000 }).Count) { Stop-Group 'table_unreadable' @{ slide = $Slide.number } }
    $cells = [Collections.Generic.List[object]]::new()
    foreach ($row in $rows) {
        $one = @($row.SelectNodes('./a:tc', $ns))
        if ($one.Count -ne $grid.Count -or $row.GetAttribute('h') -notmatch '^\d{1,8}$' -or [long]$row.GetAttribute('h') -lt 10000) {
            Stop-Group 'table_unreadable' @{ slide = $Slide.number; row = ($cells.Count + 1) }
        }
        for ($column = 0; $column -lt $one.Count; $column++) {
            $cell = $one[$column]
            if (($cell.HasAttribute('gridSpan') -and $cell.GetAttribute('gridSpan') -cne '1') -or
                ($cell.HasAttribute('rowSpan') -and $cell.GetAttribute('rowSpan') -cne '1') -or
                $cell.GetAttribute('hMerge') -in @('1','true') -or $cell.GetAttribute('vMerge') -in @('1','true') -or
                -not $cell.SelectSingleNode('./a:txBody', $ns)) {
                Stop-Group 'table_unreadable' @{ slide = $Slide.number; row = ($cells.Count + 1); column = ($column + 1) }
            }
        }
        $cells.Add($one)
    }
    $offset = 0
    if ((Get-SeatText $cells[0][0] $ns) -match '^1\s*열$') {
        if ($columns.Count -lt 2 -or $rows.Count -lt 2 -or (Get-SeatText $cells[0][1] $ns) -cne '가') {
            Stop-Group 'table_unreadable' @{ slide = $Slide.number; row = 1 }
        }
        $offset = 1
    }
    $shape = $table.ParentNode.ParentNode.ParentNode
    $frame = $shape.SelectSingleNode('./p:xfrm', $ns)
    if (-not $frame.SelectSingleNode('./a:off', $ns) -or -not $frame.SelectSingleNode('./a:ext', $ns)) { Stop-Group 'table_unreadable' @{ slide = $Slide.number } }
    return @{ node = $table; cells = $cells.ToArray(); rows = $rows; columns = $columns; offset = $offset; frame = $frame
        height = $rows.Count - $offset; width = $columns.Count - $offset }
}

function Get-SeatSlideShapes($Slide) {
    foreach ($shape in $Slide.doc.SelectNodes('/p:sld/p:cSld/p:spTree//p:sp[p:txBody]', $Slide.ns)) {
        $paragraphs = @($shape.SelectNodes('./p:txBody/a:p', $Slide.ns) | ForEach-Object { Get-SeatText $_ $Slide.ns } | Where-Object { $_ })
        if ($paragraphs.Count) { @{ node = $shape; text = ($paragraphs -join "`n"); lines = $paragraphs } }
    }
}

function Get-SeatSlideInfo($Slide, [bool]$Lecture, $Expected = $null) {
    $shapes = @(Get-SeatSlideShapes $Slide)
    $lines = @($shapes | ForEach-Object { $_.lines })
    $screen = @($lines | Where-Object { $_ -ceq '스크린' })
    $divisions = @($lines | Where-Object { $_ -match '^분반\s*\(([^()]+)\)' } | ForEach-Object {
        [regex]::Match($_, '^분반\s*\(([^()]+)\)').Groups[1].Value.Trim()
    } | Select-Object -Unique)
    $combined = @($lines | Where-Object { $_ -match '^합반(?:\s*자리배치표)?$' })
    $title = @($lines | Where-Object { $_ -match '자리\s*배치\s*표' })
    $hall = @($lines | Where-Object { $_ -match '^[\p{L}0-9 .·-]{0,30}(?:강의장|강의실)$' } | Select-Object -Unique)
    $times = @($lines | Where-Object { $_ -match '^합반\s*\([^()]+\)$' })
    $groupLabels = @($shapes | Where-Object { $_.text -match '^([1-9][0-9]{0,2})\s*조$' })
    $Slide.shapes = $shapes
    $Slide.hall = ''
    if ($hall.Count -eq 1) { $Slide.hall = $hall[0] }
    $Slide.times = $times
    $Slide.groups = $groupLabels
    $Slide.combined_label = [bool]$combined.Count
    $Slide.combined_mark = [bool]$combined.Count -or [bool]$times.Count
    $Slide.course = ''
    if ($divisions.Count -eq 1) { $Slide.course = $divisions[0] }
    elseif ($divisions.Count -gt 1) { $Slide.course = '?' }
    if ($Expected -and -not $Slide.course -and $Expected.section -cne '합반' -and -not $combined.Count) {
        $Slide.course = $Expected.section
    }
    if ($Expected.kind -ceq 'title' -and -not $Slide.hall) { $Slide.hall = $Expected.hall }
    $Slide.kind = 'other'
    if ($screen.Count -or $Expected.kind -ceq 'table') {
        if ($screen.Count -gt 1) { Stop-Group 'table_unreadable' @{ slide = $Slide.number } }
        $Slide.kind = 'table'
        try { $Slide.table = Read-SeatTable $Slide }
        catch {
            if (-not $Lecture -or (Get-GroupCode $_.Exception) -cne 'table_unreadable') { throw }
            $Slide.kind = 'unreadable'
        }
    }
    elseif (-not $Lecture -and $Slide.doc.SelectNodes('//a:tbl', $Slide.ns).Count) {
        Stop-Group 'table_unreadable' @{ slide = $Slide.number }
    }
    elseif ($title.Count -or ($Expected.kind -ceq 'title' -and $shapes.Count)) { $Slide.kind = 'title' }
    return $Slide
}

function Read-SeatDeck($Zip, [bool]$Lecture = $false, $KnownCharts = $null, [switch]$ReadColors) {
    if ($Zip.Entries.Count -gt 30000) { Stop-Group 'unreadable_file' }
    $parts = @{}
    foreach ($entry in $Zip.Entries) {
        if ($parts.ContainsKey($entry.FullName)) { Stop-Group 'unreadable_file' }
        $parts[$entry.FullName] = $true
    }
    $types = Read-SeatXml $Zip '[Content_Types].xml'
    $main = $types.SelectSingleNode("/*/*[local-name()='Override' and @PartName='/ppt/presentation.xml']")
    if (-not $main -or $main.GetAttribute('ContentType') -cne 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml') {
        Stop-Group 'unreadable_file'
    }
    $doc = Read-SeatXml $Zip 'ppt/presentation.xml'
    $ns = Get-SeatNamespaces $doc
    $ids = $doc.SelectSingleNode('/p:presentation/p:sldIdLst', $ns)
    if (-not $ids -or $ids.ChildNodes.Count -gt 5000) { Stop-Group 'unreadable_file' }
    $rels = Get-SeatRelationships $Zip 'ppt/_rels/presentation.xml.rels' 'ppt/presentation.xml'
    $slides = [Collections.Generic.List[object]]::new()
    $seen = @{}
    $colorCache = @{}
    $number = 0
    $known = @{}
    foreach ($chart in $KnownCharts) {
        $known[[int]$chart.title_slide] = @{ kind = 'title'; section = $chart.key; hall = $chart.hall }
        foreach ($table in $chart.slides) { $known[[int]$table] = @{ kind = 'table'; section = $chart.key } }
    }
    foreach ($id in $ids.SelectNodes('./p:sldId', $ns)) {
        $key = Get-RelationId $id
        $relation = $rels[$key]
        if (-not $relation -or $relation.type -notmatch '/slide$' -or $relation.path -cnotmatch '^ppt/slides/[^/]+\.xml$' -or
            $seen.ContainsKey($relation.path)) { Stop-Group 'unreadable_file' }
        $seen[$relation.path] = $true
        $slideDoc = Read-SeatXml $Zip $relation.path
        if ($slideDoc.DocumentElement.NamespaceURI -cne $script:Presentation -or $slideDoc.DocumentElement.LocalName -cne 'sld') { Stop-Group 'unreadable_file' }
        $number++
        $slide = @{ doc = $slideDoc; id = $id; ns = (Get-SeatNamespaces $slideDoc); number = $number; path = $relation.path
            relation = $relation; hidden = $slideDoc.DocumentElement.GetAttribute('show') -in @('0','false') }
        $slide.expected = $known[$number]
        $info = Get-SeatSlideInfo $slide $Lecture $slide.expected
        if ($ReadColors -and $info.kind -ceq 'table') { $info.colors = Read-SeatColorContext $Zip $info $colorCache }
        if (-not $Lecture -or $info.kind -cin @('table','unreadable')) { $slides.Add($info) }
    }
    if ($known.Count -and $known.Count -ne $number) { Stop-Group 'template_mismatch' }
    return @{ doc = $doc; ns = $ns; ids = $ids; slides = $slides.ToArray(); relations = $rels }
}

function Get-SeatSections($Deck) {
    $sections = [Collections.Generic.List[object]]::new()
    $current = $null
    foreach ($slide in $Deck.slides) {
        if ($slide.kind -eq 'title') {
            $current = @{ title = $slide; tables = [Collections.Generic.List[object]]::new(); course = $slide.course; hall = $slide.hall }
            $sections.Add($current)
        }
        elseif ($slide.kind -eq 'table') {
            if (-not $current -or $current.course -ceq '?' -or $slide.course -cne $current.course) { Stop-Group 'template_mismatch' @{ slide = $slide.number } }
            $current.tables.Add($slide)
        }
        else { Stop-Group 'template_mismatch' @{ slide = $slide.number } }
    }
    if (-not $sections.Count -or @($sections | Where-Object { -not $_.course }).Count -ne 1 -or $sections[0].course) { Stop-Group 'template_mismatch' }
    foreach ($section in $sections) {
        if (-not $section.tables.Count) { Stop-Group 'table_unreadable' @{ slide = $section.title.number } }
        $shapes = @($section.tables | ForEach-Object { "$($_.table.height):$($_.table.width):$($_.table.offset)" } | Select-Object -Unique)
        if ($shapes.Count -ne 1) { Stop-Group 'template_mismatch' @{ slide = $section.title.number } }
    }
    return , $sections.ToArray()
}

function Get-SeatBands($Slide, [int]$GroupCount) {
    $t = $Slide.table
    $width = $t.width
    if ($width -le 1) { return 1 }
    # 조 색이 첫 줄에서 나뉘고 다음 줄의 조가 그 경계를 건너지 않으면 띠 경계로 씁니다.
    $colors = for ($c = 0; $c -lt $width; $c++) { Get-SeatColor $t.cells[$t.offset][$c+$t.offset] $Slide.ns }
    $cuts = @(0)
    for ($c = 1; $c -lt $width; $c++) {
        if (-not $colors[$c] -or -not $colors[$c-1] -or $colors[$c] -ceq $colors[$c-1]) { continue }
        $cross = $false
        for ($r = $t.offset; $r -lt $t.rows.Count; $r++) {
            $left = $t.cells[$r][$c-1+$t.offset]
            $right = $t.cells[$r][$c+$t.offset]
            if ((Get-SeatText $left $Slide.ns) -and (Get-SeatText $right $Slide.ns) -and
                (Get-SeatColor $left $Slide.ns) -ceq (Get-SeatColor $right $Slide.ns)) { $cross = $true; break }
        }
        if (-not $cross) { $cuts += $c }
    }
    $cuts += $width
    if ($cuts.Count -gt 2 -and $cuts.Count -le 5) {
        for ($i = 1; $i -lt $cuts.Count; $i++) { $cuts[$i] - $cuts[$i-1] }
        return
    }
    $bands = 2
    if ($GroupCount -gt 4) { $bands = 3 }
    if ($GroupCount -gt 9) { $bands = 4 }
    $bands = [Math]::Min($bands, $width)
    for ($i = 0; $i -lt $bands; $i++) {
        [int]([Math]::Floor(($i + 1) * $width / $bands) - [Math]::Floor($i * $width / $bands))
    }
}

function Get-SeatPalette($Slide) {
    $palette = @{}
    $t = $Slide.table
    $ns = $Slide.ns
    $off = $t.frame.SelectSingleNode('./a:off', $ns)
    $x = [long]$off.GetAttribute('x')
    $y = [long]$off.GetAttribute('y')
    $shift = 0L
    if ($Slide.groups.Count) {
        $first = $Slide.groups[0].node.SelectSingleNode('./p:spPr/a:xfrm/a:off', $ns)
        $front = $y
        if ($t.offset) { $front += [long]$t.rows[0].GetAttribute('h') }
        if ($first) { $shift = [Math]::Max(0L, [Math]::Min([long]$t.rows[$t.offset].GetAttribute('h') / 2, $front - [long]$first.GetAttribute('y'))) }
    }
    foreach ($group in $Slide.groups) {
        $number = [int][regex]::Match($group.text, '^\d+').Value
        $position = $group.node.SelectSingleNode('./p:spPr/a:xfrm/a:off', $ns)
        if (-not $position) { continue }
        $cx = [long]$position.GetAttribute('x')
        $cy = [long]$position.GetAttribute('y') + $shift
        $column = 0
        while ($column -lt $t.columns.Count - 1 -and $cx -ge ($x + ($t.columns[0..$column] | Measure-Object -Sum).Sum)) { $column++ }
        $row = $t.offset
        $edge = $y
        for ($r = 0; $r -lt $t.rows.Count - 1; $r++) {
            $edge += [long]$t.rows[$r].GetAttribute('h')
            if ($cy -lt $edge) { break }
            $row = $r + 1
        }
        $column = [Math]::Max($t.offset, $column)
        $color = Get-SeatColor $t.cells[$row][$column] $ns
        if ($color -match '^schemeClr:accent[1-6]$') { $palette[$number] = $color }
    }
    foreach ($duplicate in @($palette.GetEnumerator() | Group-Object Value | Where-Object Count -gt 1)) {
        foreach ($item in $duplicate.Group) { $palette.Remove($item.Key) }
    }
    return $palette
}

function Get-SeatGroupColor([int]$Group, $Palette) {
    if ($Palette.ContainsKey($Group)) { return $Palette[$Group] }
    return ('schemeClr:accent{0}' -f @(6,5,3,4,2,1)[($Group - 1) % 6])
}

function Read-SeatCells($Slide, [switch]$VisibleColors) {
    $t = $Slide.table
    if (-not $t) { return }
    for ($r = $t.offset; $r -lt $t.rows.Count; $r++) {
        for ($c = $t.offset; $c -lt $t.columns.Count; $c++) {
            $cell = $t.cells[$r][$c]
            $name = Get-SeatText $cell $Slide.ns
            if (-not $name) { continue }
            $color = if ($VisibleColors) { Get-SeatVisibleFill $cell $Slide } else { Get-SeatColor $cell $Slide.ns }
            [pscustomobject]@{ line = ($r - $t.offset + 1); column = ($c - $t.offset + 1); name = $name; color = $color }
        }
    }
}

function Get-SeatDeckLayouts($Deck, $Schedule, [bool]$Adopted, $Previous) {
    $sections = Get-SeatSections $Deck
    $combined = $sections[0]
    $layouts = [Collections.Generic.List[object]]::new()
    $layouts.Add(@{ key = '합반'; hall = $Schedule.hall; section = $combined; keep_seats = $false })
    $split = @($sections | Where-Object course)
    $used = @{}
    foreach ($division in $Schedule.divisions) {
        $exact = @($split | Where-Object { $_.course -ceq $division.course -and (-not $_.hall -or $_.hall -ceq $division.hall) })
        if ($Adopted) { $exact = @($split | Where-Object course -ceq $division.course) }
        if (-not $exact.Count -and -not $Adopted) {
            $exact = @($split | Where-Object { $_.hall -ceq $division.hall -and -not $used.ContainsKey($_.title.number) })
            if (-not $exact.Count) { $exact = @($split | Where-Object { -not $_.hall -and -not $used.ContainsKey($_.title.number) }) }
        }
        if (-not $exact.Count -and -not $Adopted) { $exact = @($split | Where-Object { $_.hall -ceq $division.hall }) }
        if (-not $exact.Count -and -not $Adopted) { $exact = @($split | Where-Object { $_.course -ceq $division.course }) }
        if ($exact.Count -ne 1) { Stop-Group 'template_mismatch' @{ division = $division.course } }
        $section = $exact[0]
        $used[$section.title.number] = $true
        $layouts.Add(@{ key = $division.course; hall = $division.hall; section = $section
            keep_seats = ($division.hall -ceq $Schedule.hall) })
    }
    if ($Adopted -and $layouts.Count -ne $sections.Count) { Stop-Group 'template_mismatch' }
    foreach ($layout in $layouts) {
        if ($layout.keep_seats) {
            $layout.hall_table = $layouts[0].hall_table
            $layout.use_hall_widths = $layout.section.hall -and $layout.section.hall -cne $layout.hall
            continue
        }
        $section = $layout.section
        if ($section.hall -cne $layout.hall) {
            $sameHall = @($sections | Where-Object hall -ceq $layout.hall)
            $old = @($Previous | Where-Object key -ceq $layout.key)[0]
            if ($sameHall.Count) {
                $widths = @($sameHall | ForEach-Object { $_.tables[0].table.width } | Select-Object -Unique)
                if ($widths.Count -ne 1) { Stop-Group 'template_mismatch' @{ section = $layout.key } }
                # An unnamed combined table supplies its bands only when the named hall agrees with its grid.
                $here = $section.tables[0].table
                $there = $sameHall[0].tables[0].table
                $seatWidths = $here.columns[$here.offset..($here.columns.Count - 1)] -join ','
                $hallWidths = $there.columns[$there.offset..($there.columns.Count - 1)] -join ','
                if ($section.hall -or $seatWidths -cne $hallWidths) { $section = $sameHall[0] }
            }
            elseif ($section.hall -or ($old -and $old.hall -cne $layout.hall)) {
                Stop-Group 'template_mismatch' @{ section = $layout.key }
            }
        }
        $layout.use_hall_widths = $section.title.number -ne $layout.section.title.number
        $layout.hall_table = @($section.tables | Sort-Object { -$_.groups.Count })[0]
    }
    return , $layouts.ToArray()
}

function Write-SeatXmlBytes($Doc) {
    $buffer = [IO.MemoryStream]::new()
    try {
        $writerSettings = [Xml.XmlWriterSettings]::new()
        $writerSettings.Encoding = [Text.UTF8Encoding]::new($false)
        $writerSettings.NewLineHandling = 'None'
        $writer = [Xml.XmlWriter]::Create($buffer, $writerSettings)
        try { $Doc.Save($writer) }
        finally { $writer.Dispose() }
        return , $buffer.ToArray()
    }
    finally { $buffer.Dispose() }
}

function Add-SeatZipEntry($Zip, [string]$Name, [byte[]]$Bytes) {
    $stream = $Zip.CreateEntry($Name).Open()
    try { $stream.Write($Bytes, 0, $Bytes.Length) }
    finally { $stream.Dispose() }
}

function Get-SeatSignature($Cells) {
    $names = [string[]]@($Cells | ForEach-Object { $_.name })
    [Array]::Sort($names, [StringComparer]::Ordinal)
    return Get-Hash (ConvertTo-TextBytes ($names -join "`n"))
}

function Get-SeatPrior($Deck) {
    foreach ($slide in $Deck.slides) {
        if ($slide.kind -ceq 'table') {
            $cells = @(Read-SeatCells $slide)
            [ordered]@{ section = $slide.course; signature = (Get-SeatSignature $cells); count = $cells.Count
                name_hashes = @($cells | ForEach-Object { Get-Hash (ConvertTo-TextBytes $_.name) } | Select-Object -Unique) }
        }
    }
}

function Update-SeatTable($Slide, $Chart, $PeopleByRow, $Palette, [bool]$Groups, $HallTable) {
    $table = $Slide.table
    $ns = $Slide.ns
    $offset = $table.offset
    $columns = @($table.node.SelectNodes('./a:tblGrid/a:gridCol', $ns))
    $newCount = $Chart.width + $offset
    $rowCount = $Chart.height + $offset
    $pos = @{}
    foreach ($slot in $Chart.slots) { $pos[(Get-SeatKey $slot.line $slot.column)] = $slot }
    $grid = $columns[0].ParentNode
    for ($c = $columns.Count - 1; $c -ge $newCount; $c--) { $null = $grid.RemoveChild($columns[$c]) }
    for ($c = $columns.Count; $c -lt $newCount; $c++) { $null = $grid.AppendChild($columns[-1].CloneNode($true)) }
    $gridColumns = @($grid.SelectNodes('./a:gridCol', $ns))
    $dimensions = @($table.columns)
    if ($HallTable) {
        $dimensions = @()
        if ($offset) { $dimensions += $table.columns[0] }
        $dimensions += @($HallTable.columns[$HallTable.offset..($HallTable.columns.Count - 1)])
        for ($i = 0; $i -lt $newCount; $i++) {
            $gridColumns[$i].SetAttribute('w', [string]$dimensions[$i])
        }
        $frameWidth = [long](($dimensions | Measure-Object -Sum).Sum)
        $table.frame.SelectSingleNode('./a:ext', $ns).SetAttribute('cx', [string]$frameWidth)
    }
    $totalHeight = [long](($table.rows | ForEach-Object { [long]$_.GetAttribute('h') } | Measure-Object -Sum).Sum)
    $grown = $Chart.height -gt $table.height
    foreach ($row in $table.rows) { $null = $table.node.RemoveChild($row) }
    $baseFont = 0
    foreach ($cell in (Read-SeatCells $Slide | Select-Object -First 1)) {
        $old = $table.cells[$cell.line - 1 + $offset][$cell.column - 1 + $offset]
        $fontNode = $old.SelectSingleNode('./a:txBody/a:p/a:r/a:rPr[@sz]|./a:txBody/a:p/a:pPr/a:defRPr[@sz]', $ns)
        if ($fontNode) { $baseFont = [int]$fontNode.GetAttribute('sz') }
    }
    if ($baseFont -le 0) { $baseFont = 3600 }
    $occupied = @($Chart.slots | Where-Object row).Count
    $height = 0L
    for ($r = 0; $r -lt $rowCount; $r++) {
        $sample = [Math]::Min($r, $table.rows.Count - 1)
        $row = $table.rows[$sample].CloneNode($true)
        $cells = @($row.SelectNodes('./a:tc', $ns))
        while ($cells.Count -gt $newCount) {
            $null = $row.RemoveChild($cells[-1])
            $cells = @($row.SelectNodes('./a:tc', $ns))
        }
        while ($cells.Count -lt $newCount) {
            $null = $row.AppendChild($cells[-1].CloneNode($true))
            $cells = @($row.SelectNodes('./a:tc', $ns))
        }
        if ($grown) {
            $newHeight = [long][Math]::Floor($totalHeight / $rowCount)
            if ($offset -and $r -eq 0) { $newHeight = [Math]::Min($newHeight, [long]$table.rows[0].GetAttribute('h')) }
            $row.SetAttribute('h', [string]$newHeight)
        }
        $height += [long]$row.GetAttribute('h')
        for ($c = 0; $c -lt $cells.Count; $c++) {
            $cell = $cells[$c]
            $body = $cell.SelectSingleNode('./a:txBody', $ns)
            if (-not $body) { Stop-Group 'table_unreadable' @{ slide = $Slide.number; row = ($r + 1); column = ($c + 1) } }
            if ($offset -and ($r -eq 0 -or $c -eq 0)) {
                if ($r -eq 0 -and $c -ge $table.width + $offset) {
                    Set-SeatText $body $ns (Get-SeatColumnLabel $c)
                }
                if ($c -eq 0 -and $r -ge $table.rows.Count) { Set-SeatText $body $ns ("${r}열") }
                continue
            }
            $line = $r - $offset + 1
            $column = $c - $offset + 1
            $slot = $pos[(Get-SeatKey $line $column)]
            $name = ''
            $color = ''
            $font = $baseFont
            $oldStyle = $body.SelectSingleNode('./a:p/a:r/a:rPr[@sz]', $ns)
            if ($oldStyle) { $font = [int]$oldStyle.GetAttribute('sz') }
            if ($grown) {
                if ($occupied -gt 30) { $font = 2800 }
                else { $font = 3600 }
            }
            if ($slot.row) {
                $name = $PeopleByRow[[int]$slot.row].name
                $length = 0.0
                foreach ($character in $name.ToCharArray()) {
                    if ([int]$character -lt 128) { $length += 0.58 }
                    elseif ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($character) -ne 'NonSpacingMark') { $length++ }
                }
                $gutter = 182880L
                $props = $cell.SelectSingleNode('./a:tcPr', $ns)
                if ($props -and $props.HasAttribute('marL') -and $props.HasAttribute('marR')) {
                    $gutter = [long]$props.GetAttribute('marL') + [long]$props.GetAttribute('marR')
                }
                $fit = [int][Math]::Floor([Math]::Max(1, $dimensions[$c] - $gutter) / (127 * $length))
                if ($fit -lt $font) {
                    $font = [Math]::Max(800, $fit)
                    @{ slide = $Slide.new_number; section = $Chart.key; line = $line; column = $column; row = $slot.row; font_pt = ($font / 100); overflows_at_minimum = ($fit -lt 800) }
                }
            }
            if ($Groups -and $slot.row) { $color = Get-SeatGroupColor $slot.owner $Palette }
            elseif ($Groups) { $color = 'schemeClr:bg1' }
            elseif ($Chart.key -cne '합반') {
                $color = Get-SeatColor $table.cells[$offset][$offset] $ns
                if ($color -notmatch '^schemeClr:(?:accent[1-6]|bg[12]|tx[12])$') { $color = 'schemeClr:accent1' }
            }
            Set-SeatText $body $ns $name $font
            Set-SeatColor $cell $ns $color
        }
        $null = $table.node.InsertBefore($row, $table.node.SelectSingleNode('./a:extLst', $ns))
    }
    $frame = $table.frame.SelectSingleNode('./a:ext', $ns)
    $frame.SetAttribute('cy', [string]$height)
    $Slide.render_widths = $dimensions
}

function Update-SeatGroupLabels($Slide, $Chart, [bool]$Show, $Donor) {
    $ns = $Slide.ns
    $original = @($Slide.groups)
    if (-not $Show) {
        foreach ($label in $original) { $null = $label.node.ParentNode.RemoveChild($label.node) }
        return
    }
    $labels = @{}
    foreach ($label in $original) { $labels[[int][regex]::Match($label.text, '^\d+').Value] = $label.node }
    if ($original.Count) {
        $model = $original[0].node.CloneNode($true)
        $parent = $original[0].node.ParentNode
    }
    elseif ($Donor) {
        $model = $Slide.doc.ImportNode($Donor, $true)
        $parent = $Slide.doc.SelectSingleNode('/p:sld/p:cSld/p:spTree', $ns)
    }
    else { return }
    $maximumId = [int](($Slide.doc.SelectNodes('//p:cNvPr/@id', $ns) | ForEach-Object { [int]$_.Value } | Measure-Object -Maximum).Maximum)
    $table = $Slide.table
    $off = $table.frame.SelectSingleNode('./a:off', $ns)
    $x = [long]$off.GetAttribute('x')
    $y = [long]$off.GetAttribute('y')
    $sampleY = $model.SelectSingleNode('./p:spPr/a:xfrm/a:off', $ns)
    $delta = 340000L
    if ($sampleY -and [long]$sampleY.GetAttribute('y') -lt $y) { $delta = $y - [long]$sampleY.GetAttribute('y') }
    $rows = @($table.node.SelectNodes('./a:tr', $ns))
    foreach ($group in @($Chart.slots | Where-Object row | Group-Object owner | Sort-Object { [int]$_.Name })) {
        $number = [int]$group.Name
        if ($labels.ContainsKey($number)) { $node = $labels[$number]; $labels.Remove($number) }
        else {
            $node = $model.CloneNode($true)
            $id = $node.SelectSingleNode('./p:nvSpPr/p:cNvPr', $ns)
            $maximumId++
            $id.SetAttribute('id', [string]$maximumId)
            $id.SetAttribute('name', "조 이름표 $number")
            $null = $parent.AppendChild($node)
        }
        $anchor = @($group.Group | Sort-Object line,column)[0]
        $column = $anchor.column - 1 + $table.offset
        $line = $anchor.line - 1 + $table.offset
        $tx = $x
        $ty = $y
        for ($i = 0; $i -lt $column; $i++) { $tx += $Slide.render_widths[$i] }
        for ($i = 0; $i -lt $line; $i++) { $ty += [long]$rows[$i].GetAttribute('h') }
        $location = $node.SelectSingleNode('./p:spPr/a:xfrm/a:off', $ns)
        if ($location) { $location.SetAttribute('x', [string]$tx); $location.SetAttribute('y', [string]($ty - $delta)) }
        Set-SeatText ($node.SelectSingleNode('./p:txBody', $ns)) $ns ("${number}조")
    }
    foreach ($extra in $labels.Values) { $null = $parent.RemoveChild($extra) }
}

function Update-SeatHeadings($Slide, $Layout, $Schedule, $RoundName, [bool]$Adopted, [bool]$ChangeTime) {
    foreach ($shape in $Slide.shapes) {
        $node = $shape.node
        $ns = $Slide.ns
        $text = $shape.text
        if (-not $Adopted) {
            Update-SeatShapeText $node $ns '(?<!\d)\d+\s*차(?![가-힣\d])' $RoundName
            if ($Layout.key -cne '합반') {
                Update-SeatShapeText $node $ns '분반\s*\([^()]+\)' ("분반({0})" -f $Layout.key)
            }
            if ($Layout.section.hall) { Update-SeatShapeText $node $ns ([regex]::Escape($Layout.section.hall)) $Layout.hall }
        }
        elseif ($Layout.section.hall -and $Layout.section.hall -cne $Layout.hall -and $Layout.section.hall -cin $shape.lines) {
            Update-SeatShapeText $node $ns ('^' + [regex]::Escape($Layout.section.hall) + '$') $Layout.hall
        }
        if ((-not $Adopted -or $ChangeTime) -and $Schedule.time -and $Layout.key -ceq '합반' -and @($shape.lines | Where-Object { $_ -match '^합반\s*\([^()]+\)$' }).Count) {
            Update-SeatShapeText $node $ns '^합반\s*\([^()]+\)$' ("합반({0})" -f $Schedule.time)
        }
    }
    if (($Adopted -and -not $ChangeTime) -or -not $Schedule.time -or $Layout.key -cne '합반' -or
        $Slide.kind -cne 'table' -or $Slide.times.Count) { return }
    $sample = @($Slide.shapes | Where-Object text -ceq '합반' | Select-Object -First 1)[0].node
    if (-not $sample) { $sample = @($Slide.shapes | Where-Object text -ceq '스크린' | Select-Object -First 1)[0].node }
    if (-not $sample) { Stop-Group 'template_mismatch' @{ slide = $Slide.number } }
    $node = $sample.CloneNode($true)
    $ns = $Slide.ns
    $id = $node.SelectSingleNode('./p:nvSpPr/p:cNvPr', $ns)
    $next = 1 + [int](($Slide.doc.SelectNodes('//p:cNvPr/@id', $ns) | ForEach-Object { [int]$_.Value } | Measure-Object -Maximum).Maximum)
    $id.SetAttribute('id', [string]$next)
    $id.SetAttribute('name', '합반 시간')
    $location = $node.SelectSingleNode('./p:spPr/a:xfrm/a:off', $ns)
    $size = $node.SelectSingleNode('./p:spPr/a:xfrm/a:ext', $ns)
    if ($location -and $size) {
        $location.SetAttribute('x', '400000')
        $location.SetAttribute('y', [string]([long]$location.GetAttribute('y') + [long]$size.GetAttribute('cy')))
        $size.SetAttribute('cx', '4500000')
    }
    Set-SeatText ($node.SelectSingleNode('./p:txBody', $ns)) $ns ("합반({0})" -f $Schedule.time)
    $null = $sample.ParentNode.AppendChild($node)
}

function Get-SeatPartRelsPath([string]$Part) {
    $split = $Part.LastIndexOf('/')
    return $Part.Insert($split + 1, '_rels/') + '.rels'
}

function Render-SeatDeck($Zip, $Deck, $Layouts, $Charts, $People, $Schedule, $Settings, $RoundName, [bool]$Adopted, [bool]$ChangeTime) {
    $package = @{}
    $active = @{}
    $number = 0
    $warnings = [Collections.Generic.List[object]]::new()
    $overflow = [Collections.Generic.List[object]]::new()
    $peopleByRow = @{}
    foreach ($person in $People) { $peopleByRow[[int]$person.row] = $person }
    $types = Read-SeatXml $Zip '[Content_Types].xml'
    $rels = Read-SeatXml $Zip 'ppt/_rels/presentation.xml.rels'
    $sourceTypes = @{}
    $donor = @($Layouts[0].section.tables | ForEach-Object { $_.groups } | Select-Object -First 1)[0].node
    foreach ($item in $types.DocumentElement.SelectNodes("./*[local-name()='Override']")) {
        $sourceTypes[$item.GetAttribute('PartName')] = $item
        if ($item.GetAttribute('PartName') -match '^/ppt/(?:slides/|notesSlides/|comments/)') { $null = $item.ParentNode.RemoveChild($item) }
    }
    foreach ($item in @($rels.DocumentElement.ChildNodes)) {
        if ($item -is [Xml.XmlElement] -and $item.GetAttribute('Type') -match '/slide$') { $null = $item.ParentNode.RemoveChild($item) }
    }
    foreach ($id in @($Deck.ids.SelectNodes('./p:sldId', $Deck.ns))) { $null = $Deck.ids.RemoveChild($id) }
    foreach ($node in $Deck.doc.SelectNodes('/p:presentation/p:custShowLst|/p:presentation/p:extLst', $Deck.ns)) { $null = $node.ParentNode.RemoveChild($node) }

    for ($i = 0; $i -lt $Layouts.Count; $i++) {
        $layout = $Layouts[$i]
        $chart = $Charts[$i]
        $chart.slides = @()
        $chart.visible_slides = @()
        $chart.title_slide = $number + 1
        $palette = Get-SeatPalette @($layout.section.tables | Sort-Object { -$_.groups.Count })[0]
        foreach ($source in @($layout.section.title) + $layout.section.tables.ToArray()) {
            $slide = $source.Clone()
            $slide.doc = $source.doc.CloneNode($true)
            $slide.ns = Get-SeatNamespaces $slide.doc
            $slide = Get-SeatSlideInfo $slide $false $source.expected
            $number++
            $slide.new_number = $number
            $path = $source.path
            $originalName = $source.path
            if ($active.ContainsKey($path)) { $path = "ppt/slides/staffkit-seat-$number.xml" }
            $active[$path] = $true
            $id = $Deck.doc.CreateElement('p','sldId',$script:Presentation)
            $id.SetAttribute('id', [string](255 + $number))
            $relationId = "rIdStaffSeat$number"
            while ($Deck.relations.ContainsKey($relationId)) { $relationId += 'X' }
            $null = $id.SetAttribute('id', $script:OfficeRelations, $relationId)
            $null = $Deck.ids.AppendChild($id)
            $relation = $rels.CreateElement('Relationship', $script:PackageRelations)
            $relation.SetAttribute('Id', $relationId)
            $relation.SetAttribute('Type', $script:OfficeRelations + '/slide')
            $relation.SetAttribute('Target', $path.Substring(4))
            $null = $rels.DocumentElement.AppendChild($relation)
            $type = $sourceTypes['/' + $originalName]
            if (-not $type) { Stop-Group 'unreadable_file' }
            $type = $type.CloneNode($true)
            $type.SetAttribute('PartName', '/' + $path)
            $null = $types.DocumentElement.AppendChild($type)
            $oldRelationsPath = Get-SeatPartRelsPath $originalName
            $slideRels = Read-SeatXml $Zip $oldRelationsPath -Optional
            if ($slideRels) {
                foreach ($rel in $slideRels.DocumentElement.SelectNodes("./*[local-name()='Relationship']")) {
                    if ($rel.GetAttribute('Type') -match '/(?:notesSlide|comments)$') { $null = $rel.ParentNode.RemoveChild($rel) }
                    elseif ($rel.GetAttribute('Type') -match '/slide$') { Stop-Group 'template_mismatch' @{ slide = $source.number } }
                }
                $package[(Get-SeatPartRelsPath $path)] = Write-SeatXmlBytes $slideRels
            }
            Update-SeatHeadings $slide $layout $Schedule $RoundName $Adopted $ChangeTime
            if ($slide.kind -ceq 'table') {
                $chart.slides += $number
                if (-not $slide.hidden) { $chart.visible_slides += $number }
                if ($chart.key -cne '합반' -and $slide.combined_mark) { $warnings.Add(@{ code = 'combined_mark_on_division'; slide = $number }) }
                if ($chart.width -ne $slide.table.width -or $chart.height -ne $slide.table.height) {
                    $warnings.Add(@{ code = 'template_dimensions_changed'; slide = $number; rows = $chart.height; columns = $chart.width })
                }
                $groups = $chart.key -ceq '합반' -or $Settings.division_style -ceq 'groups' -or
                    ($Settings.division_style -ceq 'template' -and $slide.groups.Count -gt 0)
                $hallTable = $null
                if ($chart.width -ne $slide.table.width -or $layout.use_hall_widths) {
                    $hallTable = $layout.hall_table.table
                    if ($hallTable.width -ne $chart.width) { Stop-Group 'template_mismatch' @{ section = $layout.key } }
                }
                foreach ($issue in @(Update-SeatTable $slide $chart $peopleByRow $palette $groups $hallTable)) { $overflow.Add($issue) }
                $addLabels = $chart.key -cne '합반' -and $Settings.division_style -ceq 'groups' -and -not $Adopted
                Update-SeatGroupLabels $slide $chart ($groups -and ($slide.groups.Count -gt 0 -or $addLabels)) $donor
            }
            $package[$path] = Write-SeatXmlBytes $slide.doc
        }
    }
    $package['[Content_Types].xml'] = Write-SeatXmlBytes $types
    $package['ppt/presentation.xml'] = Write-SeatXmlBytes $Deck.doc
    $package['ppt/_rels/presentation.xml.rels'] = Write-SeatXmlBytes $rels
    $buffer = [IO.MemoryStream]::new()
    try {
        $output = [IO.Compression.ZipArchive]::new($buffer, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            $expanded = 0L
            $copied = @{}
            foreach ($item in $Zip.Entries) {
                if ($package.ContainsKey($item.FullName) -or $item.FullName -match '^ppt/(?:slides/|notesSlides/|comments/)') { continue }
                if ($item.FullName -match '^/|\\|(?:^|/)\.\.?(?:/|$)' -or $copied.ContainsKey($item.FullName)) { Stop-Group 'unreadable_file' }
                $copied[$item.FullName] = $true
                $expanded += $item.Length
                if ($expanded -gt 209715200) { Stop-Group 'file_too_large' }
                $src = $item.Open()
                try {
                    $dst = $output.CreateEntry($item.FullName).Open()
                    try { $src.CopyTo($dst) }
                    finally { $dst.Dispose() }
                }
                finally { $src.Dispose() }
            }
            foreach ($key in @($package.Keys | Sort-Object)) { Add-SeatZipEntry $output $key $package[$key] }
        }
        finally { $output.Dispose() }
        return @{ bytes = $buffer.ToArray(); overflow = $overflow.ToArray(); warnings = $warnings.ToArray() }
    }
    finally { $buffer.Dispose() }
}
