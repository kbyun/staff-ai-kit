function Get-SeatColumnLabel([int]$Index) {
    $labels = '가나다라마바사아자차카타파하'
    if ($Index -le $labels.Length) { return [string]$labels[$Index - 1] }
    return Get-ColumnLetter ($Index - 1)
}

function Read-SeatAdoption($Layouts, $Previous, $PreviousDeck, $People, $Settings) {
    $issues = [Collections.Generic.List[object]]::new()
    $charts = [Collections.Generic.List[object]]::new()
    foreach ($layout in $Layouts) {
        $old = @($Previous | Where-Object key -ceq $layout.key)[0]
        $members = @($People | Where-Object { $layout.key -ceq '합반' -or $_.division -ceq $layout.key })
        $peopleByName = @{}
        foreach ($person in $members) {
            if (-not $peopleByName.ContainsKey($person.name)) { $peopleByName[$person.name] = @() }
            $peopleByName[$person.name] += $person
        }
        $chart = @{ key = $layout.key; hall = $layout.hall; keep_seats = $layout.keep_seats
            title_slide = $layout.section.title.number; slides = @(); visible_slides = @(); slots = @() }
        $first = $true
        $colorSlide = @($old.slides | ForEach-Object { $PreviousDeck.slides[$_ - 1] } | Sort-Object { -$_.groups.Count })[0]
        $palette = Get-SeatPalette $colorSlide
        foreach ($slide in $layout.section.tables) {
            $chart.slides += $slide.number
            if (-not $slide.hidden) { $chart.visible_slides += $slide.number }
            $slots = [Collections.Generic.List[object]]::new()
            $seen = @{}
            $groupColors = $layout.key -ceq '합반' -or $Settings.division_style -ceq 'groups' -or
                ($Settings.division_style -ceq 'template' -and $slide.groups.Count)
            $filled = @(Read-SeatCells $slide)
            foreach ($cell in $filled) {
                $match = @($peopleByName[$cell.name] | Where-Object { $_ })
                $detail = @{ slide = $slide.number; section = $layout.key; line = $cell.line; column = $cell.column; code = 'unassigned_cell' }
                if ($match.Count -gt 1) {
                    $rows = @($match | ForEach-Object row)
                    $at = @($old.slots | Where-Object { $_.row -in $rows -and $_.line -eq $cell.line -and $_.column -eq $cell.column })
                    if ($groupColors) { $match = @($match | Where-Object { (Get-SeatGroupColor $_.group $palette) -ceq $cell.color }) }
                    if ($match.Count -gt 1 -and $at.Count -eq 1) { $match = @($match | Where-Object row -eq $at[0].row) }
                    if ($match.Count -ne 1) {
                        $detail.rows = $rows
                        Stop-Group 'ambiguous_person' $detail
                    }
                }
                if (-not $match.Count) { $issues.Add($detail); continue }
                $person = $match[0]
                $detail.row = $person.row
                if ($seen.ContainsKey([int]$person.row)) { $detail.code = 'duplicate_cell'; $issues.Add($detail); continue }
                $seen[[int]$person.row] = $true
                if ($groupColors -and $cell.color -cne (Get-SeatGroupColor $person.group $palette)) {
                    $detail.code = 'group_color_mismatch'
                    $issues.Add($detail)
                }
                $prior = @($old.slots | Where-Object row -eq $person.row)
                $fixed = $prior.Count -eq 1 -and $prior[0].fixed
                if ($fixed -and ($prior[0].line -ne $cell.line -or $prior[0].column -ne $cell.column)) {
                    Stop-Group 'fixed_seat_changed' $detail
                }
                $slots.Add((New-SeatSlot $cell.line $cell.column $person.group $person.row $fixed))
            }
            foreach ($slot in $old.slots) {
                if ($slot.fixed -and -not $seen.ContainsKey([int]$slot.row)) {
                    Stop-Group 'fixed_seat_changed' @{ section = $layout.key; previous_row = $slot.row; line = $slot.line; column = $slot.column }
                }
            }
            foreach ($person in $members) {
                if (-not $seen.ContainsKey([int]$person.row)) {
                    $issues.Add(@{ slide = $slide.number; section = $layout.key; row = $person.row; code = 'missing_person' })
                }
            }
            if ($first) {
                # 이름 없는 칸의 소속은 PPTX에 없으므로, 앞 버전에서 확인된 빈칸만 이을 수 있습니다.
                $occupied = @{}
                foreach ($cell in $filled) { $occupied[(Get-SeatKey $cell.line $cell.column)] = $true }
                foreach ($slot in $old.slots) {
                    if (-not $layout.keep_seats -and -not $slot.row -and $slot.owner -and $slot.line -le $slide.table.height -and $slot.column -le $slide.table.width -and
                        -not $occupied.ContainsKey((Get-SeatKey $slot.line $slot.column))) {
                        $slots.Add((New-SeatSlot $slot.line $slot.column $slot.owner))
                    }
                }
                $chart.slots = $slots.ToArray()
                $chart.width = $slide.table.width
                $chart.height = $slide.table.height
                $chart.bands = @(Get-SeatBands $slide @($members | Group-Object group).Count)
                $first = $false
            }
            else {
                $known = @{}
                foreach ($slot in $chart.slots) { $known[(Get-SeatKey $slot.line $slot.column)] = $slot.row }
                foreach ($slot in $slots) {
                    if ($known[(Get-SeatKey $slot.line $slot.column)] -ne $slot.row) {
                        $issues.Add(@{ slide = $slide.number; section = $layout.key; row = $slot.row; line = $slot.line; column = $slot.column; code = 'duplicate_slide_mismatch' })
                    }
                }
            }
        }
        $charts.Add($chart)
    }
    foreach ($chart in $charts) {
        if (-not $chart.keep_seats) { continue }
        $combined = $charts[0]
        foreach ($slot in $chart.slots) {
            if (-not @($combined.slots | Where-Object { $_.row -eq $slot.row -and $_.line -eq $slot.line -and $_.column -eq $slot.column }).Count) {
                $issues.Add(@{ slide = $chart.slides[0]; section = $chart.key; row = $slot.row; line = $slot.line; column = $slot.column; code = 'same_hall_mismatch' })
            }
        }
        if ($chart.width -ne $combined.width -or $chart.height -ne $combined.height) {
            $issues.Add(@{ slide = $chart.slides[0]; section = $chart.key; code = 'same_hall_mismatch' })
        }
    }
    return @{ charts = $charts.ToArray(); issues = $issues.ToArray() }
}

function Get-SeatDeckAudit($Deck, $Charts, $People, $OldDeck, $Prior, $RoundName, [bool]$Adopted) {
    $issues = [Collections.Generic.List[object]]::new()
    $warnings = [Collections.Generic.List[object]]::new()
    $knownNames = @{}
    foreach ($person in $People) { $knownNames[$person.name] = $true }
    $oldNames = @{}
    foreach ($slide in $OldDeck.slides) {
        foreach ($cell in @(Read-SeatCells $slide)) { if (-not $knownNames.ContainsKey($cell.name)) { $oldNames[$cell.name] = $true } }
    }
    $oldHashes = @{}
    foreach ($entry in $Prior) { foreach ($hash in $entry.name_hashes) { $oldHashes[$hash] = $true } }
    $namesByRow = @{}
    foreach ($person in $People) { $namesByRow[[int]$person.row] = $person.name }
    foreach ($chart in $Charts) {
        $expected = @{}
        foreach ($slot in $chart.slots) {
            if ($slot.row) { $expected[(Get-SeatKey $slot.line $slot.column)] = $slot.row }
        }
        foreach ($number in @($chart.title_slide) + $chart.slides) {
            $slide = $Deck.slides[$number - 1]
            foreach ($shape in $slide.shapes) {
                if (@([regex]::Matches($shape.text, '(?<!\d)\d+\s*차(?![가-힣\d])') | Where-Object Value -cne $RoundName).Count) {
                    $issues.Add(@{ code = 'old_round_text'; slide = $number })
                    break
                }
            }
            if ($slide.kind -ceq 'table') {
                $seen = @{}
                if ($Adopted -and $chart.key -cne '합반' -and $slide.combined_mark) { $warnings.Add(@{ code = 'combined_mark_on_division'; slide = $number }) }
                foreach ($cell in @(Read-SeatCells $slide)) {
                    $pos = Get-SeatKey $cell.line $cell.column
                    $seen[$pos] = $true
                    $row = $expected[$pos]
                    if (-not $row -or $namesByRow[[int]$row] -cne $cell.name) {
                        $code = 'unexpected_cell'
                        if ($oldNames.ContainsKey($cell.name) -or (-not $knownNames.ContainsKey($cell.name) -and $oldHashes.ContainsKey((Get-Hash (ConvertTo-TextBytes $cell.name))))) { $code = 'previous_round_name' }
                        $issues.Add(@{ code = $code; slide = $number; line = $cell.line; column = $cell.column; row = $row })
                    }
                }
                foreach ($pos in $expected.Keys) {
                    if (-not $seen.ContainsKey($pos)) { $issues.Add(@{ code = 'missing_person'; slide = $number; row = $expected[$pos] }) }
                }
            }
            elseif ($chart.key -cne '합반' -and ($slide.course -cne $chart.key -or
                ($slide.hall -and $slide.hall -cne $chart.hall -and -not $Adopted))) {
                $issues.Add(@{ code = 'section_label_mismatch'; slide = $number })
            }
            foreach ($shape in $slide.shapes) {
                foreach ($line in $shape.lines) {
                    if ($oldNames.ContainsKey($line) -or (-not $knownNames.ContainsKey($line) -and $oldHashes.ContainsKey((Get-Hash (ConvertTo-TextBytes $line))))) {
                        $issues.Add(@{ code = 'previous_round_name'; slide = $number })
                    }
                }
            }
        }
    }
    return @{ issues = $issues.ToArray(); warnings = $warnings.ToArray() }
}

function New-SeatRosterWorkbook($People, $RoundName) {
    $ordered = [object[]]@($People | Sort-Object row)
    $names = [string[]]@($ordered | ForEach-Object { $_.name })
    [Array]::Sort([array]$names, [array]$ordered, [System.Collections.IComparer][StringComparer]::Create([Globalization.CultureInfo]::GetCultureInfo('ko-KR'), $false))
    $perColumn = 28
    $blocks = 3
    $perPage = $perColumn * $blocks
    $pages = [int][Math]::Ceiling($ordered.Count / $perPage)
    $types = [Text.StringBuilder]::new()
    $ids = [Text.StringBuilder]::new()
    $rels = [Text.StringBuilder]::new()
    $buffer = [IO.MemoryStream]::new()
    try {
        $zip = [IO.Compression.ZipArchive]::new($buffer, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            for ($page = 1; $page -le $pages; $page++) {
                $start = ($page - 1) * $perPage
                $count = [Math]::Min($perPage, $ordered.Count - $start)
                $columns = [int][Math]::Ceiling($count / $perColumn)
                $lines = [int][Math]::Ceiling($count / $columns)
                $sheet = [Text.StringBuilder]::new()
                $last = Get-ColumnLetter ($columns * 2 - 1)
                $null = $sheet.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols>')
                for ($c = 1; $c -le $columns * 2; $c++) {
                    $width = 13
                    if ($c % 2) { $width = 26 }
                    $null = $sheet.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f $c, $width))
                }
                $null = $sheet.Append(('<' + '/cols><sheetData><row r="1" ht="32" customHeight="1"><c r="A1" s="1" t="inlineStr"><is><t>{0} 조별 참가자 명단</t></is></c></row>') -f $RoundName)
                for ($r = 0; $r -le $lines; $r++) {
                    $row = $r + 2
                    $null = $sheet.Append(('<row r="{0}" ht="24" customHeight="1">' -f $row))
                    for ($i = 0; $i -lt $columns; $i++) {
                        $n = Get-ColumnLetter ($i * 2)
                        $g = Get-ColumnLetter ($i * 2 + 1)
                        if ($r -eq 0) { $value = '이름'; $group = '조'; $style = 1 }
                        else {
                            $index = $i * $lines + $r - 1
                            if ($index -ge $count) { continue }
                            $person = $ordered[$start + $index]
                            $value = [Security.SecurityElement]::Escape($person.name)
                            $group = '{0}조' -f $person.group
                            $style = 2
                        }
                        $null = $sheet.Append(('<c r="{0}{2}" s="{5}" t="inlineStr"><is><t>{3}</t></is></c><c r="{1}{2}" s="{5}" t="inlineStr"><is><t>{4}</t></is></c>' -f $n,$g,$row,$value,$group,$style))
                    }
                    $null = $sheet.Append('</row>')
                }
                $null = $sheet.Append(('</sheetData><mergeCells count="1"><mergeCell ref="A1:{0}1"/></mergeCells><printOptions horizontalCentered="1"/><pageMargins left="0.4" right="0.4" top="0.55" bottom="0.55" header="0.2" footer="0.2"/><pageSetup paperSize="8" orientation="portrait" fitToWidth="1" fitToHeight="1"/></worksheet>' -f $last))
                Add-SeatZipEntry $zip "xl/worksheets/sheet$page.xml" (ConvertTo-TextBytes $sheet.ToString())
                $null = $types.Append(('<Override PartName="/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' -f $page))
                $null = $ids.Append(('<sheet name="조별 참가자 {0}" sheetId="{0}" r:id="rId{0}"/>' -f $page))
                $null = $rels.Append(('<Relationship Id="rId{0}" Type="{1}/worksheet" Target="worksheets/sheet{0}.xml"/>' -f $page,$script:OfficeRelations))
            }
            $ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
            $typeXml = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + $types + '</Types>'
            Add-SeatZipEntry $zip '[Content_Types].xml' (ConvertTo-TextBytes $typeXml)
            Add-SeatZipEntry $zip '_rels/.rels' (ConvertTo-TextBytes ('<Relationships xmlns="{0}"><Relationship Id="rId1" Type="{1}/officeDocument" Target="xl/workbook.xml"/></Relationships>' -f $script:PackageRelations,$script:OfficeRelations))
            Add-SeatZipEntry $zip 'xl/workbook.xml' (ConvertTo-TextBytes ('<workbook xmlns="{0}" xmlns:r="{1}"><sheets>{2}</sheets></workbook>' -f $ns,$script:OfficeRelations,$ids))
            Add-SeatZipEntry $zip 'xl/_rels/workbook.xml.rels' (ConvertTo-TextBytes ('<Relationships xmlns="{0}">{1}<Relationship Id="rIdStyles" Type="{2}/styles" Target="styles.xml"/></Relationships>' -f $script:PackageRelations,$rels,$script:OfficeRelations))
            $styles = @'
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="3"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="18"/><name val="맑은 고딕"/></font><font><sz val="15"/><name val="맑은 고딕"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" shrinkToFit="1"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
'@
            Add-SeatZipEntry $zip 'xl/styles.xml' (ConvertTo-TextBytes $styles)
        }
        finally { $zip.Dispose() }
        return , $buffer.ToArray()
    }
    finally { $buffer.Dispose() }
}

function Get-SeatChartAppearance($Deck, $Chart) {
    $parts = foreach ($number in $Chart.slides) {
        $slide = $Deck.slides[$number - 1]
        [string]$slide.hidden
        $slide.table.frame.OuterXml
        $slide.table.node.OuterXml
        foreach ($label in $slide.groups) { $label.node.OuterXml }
    }
    return Get-Hash (ConvertTo-TextBytes ($parts -join "`n"))
}

function Get-SeatLabelPlacement($Label, $Ns) {
    if ($Label.node.ParentNode.LocalName -cne 'spTree') { return }
    $transform = $Label.node.SelectSingleNode('./p:spPr/a:xfrm', $Ns)
    if (-not $transform) { return }
    $coordinates = @($transform.SelectNodes('./a:off/@x|./a:off/@y|./a:ext/@cx|./a:ext/@cy', $Ns))
    if ($coordinates.Count -ne 4 -or @($coordinates | Where-Object Value -notmatch '^-?\d{1,15}$').Count) { return }
    $offset = $transform.SelectSingleNode('./a:off', $Ns)
    $extent = $transform.SelectSingleNode('./a:ext', $Ns)
    $angle = $transform.GetAttribute('rot')
    if ($angle -and $angle -notmatch '^-?\d{1,10}$') { return }
    $rotation = (([long]$angle % 21600000) + 21600000) % 21600000
    return @($Label.text, [long]$offset.GetAttribute('x'), [long]$offset.GetAttribute('y'),
        [long]$extent.GetAttribute('cx'), [long]$extent.GetAttribute('cy'), $rotation,
        ($transform.GetAttribute('flipH') -in @('1','true')), ($transform.GetAttribute('flipV') -in @('1','true'))) -join "`t"
}

function Compare-SeatDisplay($Actual, $Expected) {
    $shown = @($Actual.groups | Where-Object { -not $_.node.SelectSingleNode("./p:nvSpPr/p:cNvPr[@hidden='1' or @hidden='true']", $Actual.ns) })
    $wanted = @($Expected.groups | Where-Object { -not $_.node.SelectSingleNode("./p:nvSpPr/p:cNvPr[@hidden='1' or @hidden='true']", $Expected.ns) })
    if ((($shown.text | Sort-Object -CaseSensitive) -join "`n") -cne (($wanted.text | Sort-Object -CaseSensitive) -join "`n")) { return 'different' }
    $shownAt = @($shown | ForEach-Object { Get-SeatLabelPlacement $_ $Actual.ns })
    $wantedAt = @($wanted | ForEach-Object { Get-SeatLabelPlacement $_ $Expected.ns })
    $unknown = $shownAt.Count -ne $shown.Count -or $wantedAt.Count -ne $wanted.Count
    if (-not $unknown -and (($shownAt | Sort-Object -CaseSensitive) -join "`n") -cne (($wantedAt | Sort-Object -CaseSensitive) -join "`n")) {
        return 'different'
    }
    $a = $Actual.table
    $b = $Expected.table
    if ($a.height -ne $b.height -or $a.width -ne $b.width) { return 'different' }
    for ($row = 0; $row -lt $a.height; $row++) {
        for ($col = 0; $col -lt $a.width; $col++) {
            $left = Get-SeatVisibleFill $a.cells[$row + $a.offset][$col + $a.offset] $Actual
            $right = Get-SeatVisibleFill $b.cells[$row + $b.offset][$col + $b.offset] $Expected
            if ($left -and $right -and $left -ceq $right) { continue }
            if ($left -and $right -and $left -cnotlike 'scheme:*' -and $right -cnotlike 'scheme:*') { return 'different' }
            $unknown = $true
        }
    }
    if ($unknown) { return 'unknown' }
    return 'same'
}

function Compare-SeatLectureDeck($Lecture, $Final, $Review) {
    $expected = @{}
    foreach ($chart in $Review.charts) {
        $list = [Collections.Generic.List[object]]::new()
        foreach ($number in $chart.slides) {
            $slide = $Final.slides[$number - 1]
            $cells = @(Read-SeatCells $slide -VisibleColors)
            $list.Add(@{ slide = $slide; cells = $cells; signature = (Get-SeatSignature $cells); labelled = [bool]$slide.groups.Count })
        }
        $expected[$chart.key] = $list.ToArray()
    }
    $oldHashes = @{}
    $currentNames = @{}
    foreach ($set in $expected.Values) {
        foreach ($variant in $set) { foreach ($cell in $variant.cells) { $currentNames[$cell.name] = $true } }
    }
    foreach ($set in $Review.prior) { foreach ($hash in $set.name_hashes) { $oldHashes[$hash] = $true } }
    foreach ($slide in $Lecture.slides) {
        if ($slide.kind -notin @('table','unreadable')) { continue }
        $section = $slide.course
        if ($slide.combined_label) {
            if ($section) { $section = '?' }
            else { $section = '합반' }
        }
        $entry = [ordered]@{ slide = $slide.number; hidden = $slide.hidden; section = $section; count = 0; expected_count = $null
            result = '확인 필요(반)'; replacement_slide = $null; different_cells = @() }
        if ($slide.kind -ceq 'unreadable') { $entry.result = '확인 필요(표)'; $entry; continue }
        $cells = @(Read-SeatCells $slide -VisibleColors)
        $entry.count = $cells.Count
        $signature = Get-SeatSignature $cells
        $previous = @($Review.prior | Where-Object { $_.signature -ceq $signature -and $_.count -gt 0 })
        $sectionMatches = @($expected.Keys | Where-Object { $signature -in $expected[$_].signature })
        $inferred = -not $section -and $cells.Count -gt 0 -and $sectionMatches.Count -eq 1
        if ($inferred) {
            $section = $sectionMatches[0]
            $entry.section = $section
        }
        elseif ($section -ceq '?' -or (-not $section -and $sectionMatches.Count -gt 1) -or
            ($section -and $sectionMatches.Count -and $section -cnotin $sectionMatches)) {
            if ($sectionMatches.Count -eq 1) { $entry['matching_section'] = $sectionMatches[0] }
            $entry
            continue
        }
        if (-not $section -or -not $expected.ContainsKey($section)) {
            if ($previous.Count) { $entry.result = '지난 회차 명단' }
            $entry
            continue
        }
        $variant = @($expected[$section] | Where-Object labelled -eq ([bool]$slide.groups.Count))
        if (-not $variant.Count) { $variant = $expected[$section] }
        $sameVisibility = @($variant | Where-Object { $_.slide.hidden -eq $slide.hidden })
        if ($sameVisibility.Count) { $variant = $sameVisibility }
        $target = @($variant | Where-Object { $_.slide.table.offset -eq $slide.table.offset } | Select-Object -First 1)[0]
        if (-not $target) { $target = $variant[0] }
        $entry.expected_count = $target.cells.Count
        $entry.replacement_slide = $target.slide.number
        $positions = @{}
        $actual = @{}
        foreach ($cell in $target.cells) { $positions[(Get-SeatKey $cell.line $cell.column)] = $cell }
        foreach ($cell in $cells) { $actual[(Get-SeatKey $cell.line $cell.column)] = $cell }
        $duplicates = @($target.cells | Group-Object name | Where-Object Count -gt 1 | ForEach-Object Name)
        $ambiguous = $false
        $keys = @(($positions.Keys + $actual.Keys) | Sort-Object -Unique)
        foreach ($key in $keys) {
            $wanted = $positions[$key]
            $seen = $actual[$key]
            $duplicate = $wanted.name -in $duplicates -or $seen.name -in $duplicates
            $sameCell = $wanted.name -ceq $seen.name
            if ($duplicate -and ($inferred -or -not $sameCell -or ($section -ceq '합반' -and $wanted.color -cne $seen.color))) {
                $matching = @($target.cells | Where-Object { $_.name -ceq $seen.name -and $_.color -ceq $seen.color })
                if ($matching.Count -ne 1 -or -not $seen.color) { $ambiguous = $true }
                if (($inferred -or $section -ceq '합반') -and $wanted.color -cne $seen.color) { $sameCell = $false }
            }
            if ($sameCell) { continue }
            $coords = $key.Split(':')
            $entry.different_cells += @{ line = [int]$coords[0]; column = [int]$coords[1] }
        }
        $entry['previous_only_cells'] = @()
        if ($signature -cne $target.signature) {
            $entry.previous_only_cells = @(foreach ($cell in $cells) {
                if (-not $currentNames.ContainsKey($cell.name) -and $oldHashes.ContainsKey((Get-Hash (ConvertTo-TextBytes $cell.name)))) {
                    @{ line = $cell.line; column = $cell.column }
                }
            })
        }
        if (($previous.Count -or ($cells.Count -gt 0 -and $entry.previous_only_cells.Count -eq $cells.Count)) -and
            $signature -cne $target.signature) { $entry.result = '지난 회차 명단' }
        elseif ($ambiguous) { $entry.result = '확인 필요(동명이인)'; $entry.replacement_slide = $null }
        elseif ($signature -cne $target.signature) { $entry.result = '인원 다름' }
        elseif ($entry.different_cells.Count) { $entry.result = '자리 다름' }
        else {
            $display = Compare-SeatDisplay $slide $target.slide
            if ($display -ceq 'different') { $entry.result = '표시 다름' }
            else {
                $entry.result = if ($display -ceq 'same') { '같음' } else { '확인 필요(표시)' }
                $entry.replacement_slide = $null
            }
        }
        $entry
    }
}
