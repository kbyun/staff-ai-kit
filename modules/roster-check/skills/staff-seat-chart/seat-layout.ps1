function Get-SeatIdentity($Person, [bool]$Manual) {
    if ($Manual) { return Get-RosterIdentity $Person.name '' '' $Person.gender }
    return Get-RosterIdentity $Person.name $Person.center $Person.course $Person.gender
}

function Join-SeatPeople($Previous, $Current, [bool]$Unchanged, [bool]$Manual) {
    $links = @{}
    if (-not $Previous) { return $links }
    $old = @{}
    $new = @{}
    foreach ($side in @(@{ people = $Previous; table = $old }, @{ people = $Current; table = $new })) {
        foreach ($person in $side.people) {
            if ($Unchanged) { $key = [string]$person.row }
            else { $key = Get-SeatIdentity $person $Manual }
            if ($side.table.ContainsKey($key)) {
                Stop-Group 'ambiguous_roster_change' @{ rows = @($side.table[$key].row, $person.row); side = $(if ($side.table -eq $old) { 'previous' } else { 'current' }) }
            }
            $side.table[$key] = $person
        }
    }
    $unmatched = @{}
    foreach ($key in $old.Keys) {
        if ($new.ContainsKey($key)) { $links[[int]$old[$key].row] = $new[$key] }
        else {
            $name = ConvertTo-NameKey $old[$key].name
            if (-not $unmatched.ContainsKey($name)) { $unmatched[$name] = @() }
            $unmatched[$name] += $old[$key].row
        }
    }
    foreach ($key in $new.Keys) {
        if ($old.ContainsKey($key)) { continue }
        $name = ConvertTo-NameKey $new[$key].name
        if ($unmatched.ContainsKey($name)) {
            Stop-Group 'ambiguous_roster_change' @{ rows = @($new[$key].row); previous_rows = $unmatched[$name] }
        }
    }
    return $links
}

function Get-SeatOrder($People, [string]$Order) {
    if ($Order -cne 'alternate_gender') { return $People }
    $men = @($People | Where-Object gender -ceq '남')
    $women = @($People | Where-Object gender -ceq '여')
    # 앞쪽 성별 묶음은 명단상 처음 등장하는 알려진 성별로 시작합니다.
    if (@($People | Where-Object gender -ne '모름' | Select-Object -First 1)[0].gender -ceq '여') {
        $first = $women
        $second = $men
    }
    else { $first = $men; $second = $women }
    $count = [Math]::Min($first.Count, $second.Count)
    $used = @{}
    for ($i = 0; $i -lt $count; $i++) {
        $first[$i]
        $second[$i]
        $used[$first[$i].row] = $true
        $used[$second[$i].row] = $true
    }
    foreach ($person in $People) { if (-not $used.ContainsKey($person.row)) { $person } }
}

function Get-SeatKey([int]$Line, [int]$Column) { return ('{0}:{1}' -f $Line, $Column) }

function New-SeatSlot([int]$Line, [int]$Column, [int]$Owner, [int]$Row = 0, [bool]$Fixed = $false) {
    return [pscustomobject]@{ line = $Line; column = $Column; owner = $Owner; row = $Row; fixed = $Fixed }
}

function Get-SeatLane($Bands, [int]$Lane) {
    $start = 1
    for ($i = 0; $i -lt $Lane; $i++) { $start += $Bands[$i] }
    return @($start..($start + $Bands[$Lane] - 1))
}

function Get-SeatHallGeometry($Table) {
    # 두 배 좌표를 쓰면 좌석 가운데와 홀 가운데를 정수로 비교할 수 있습니다.
    $centers = @{}
    $left = 0L
    for ($i = 1; $i -le $Table.width; $i++) {
        $size = $Table.columns[$Table.offset + $i - 1]
        $centers[$i] = 2 * $left + $size
        $left += $size
    }
    return @{ centers = $centers; middle = $left }
}

function Get-SeatRowEdges($Slots, $Hall, [string]$Edge) {
    $left = @($Slots | Where-Object { $Hall.centers[[int]$_.column] -le $Hall.middle } | Sort-Object column)
    $right = @($Slots | Where-Object { $Hall.centers[[int]$_.column] -gt $Hall.middle } | Sort-Object column)
    $ends = @(
        if ($Edge -cne 'aisle') {
            if ($left.Count) { @{ slot = $left[0]; distance = $Hall.centers[[int]$left[0].column] } }
            if ($right.Count) { @{ slot = $right[-1]; distance = 2 * $Hall.middle - $Hall.centers[[int]$right[-1].column] } }
        }
        if ($Edge -cne 'wall') {
            if ($left.Count) { @{ slot = $left[-1]; distance = $Hall.middle - $Hall.centers[[int]$left[-1].column] } }
            if ($right.Count) { @{ slot = $right[0]; distance = $Hall.centers[[int]$right[0].column] - $Hall.middle } }
        }
    )
    $seen = @{}
    foreach ($end in ($ends | Sort-Object { $_.distance }, { $_.slot.column })) {
        if ($seen.ContainsKey([int]$end.slot.column)) { continue }
        $seen[[int]$end.slot.column] = $true
        $end.slot
    }
}

function Switch-SeatLineAge($From, $To, [string]$Gender) {
    $older = $From.older[$Gender][0]
    $other = $To.other[$Gender][-1]
    $From.older[$Gender].RemoveAt(0)
    $To.other[$Gender].RemoveAt($To.other[$Gender].Count - 1)
    $To.older[$Gender].Add($older)
    $From.other[$Gender].Add($other)
    $From.members.Remove($older)
    $To.members.Remove($other)
    $To.members[$older] = $true
    $From.members[$other] = $true
    $From.older_count--
    $To.older_count++
}

function Set-SeatLineAges($Lines) {
    $genders = @('남','여')
    $otherGender = @{ '남' = '여'; '여' = '남' }
    # 뒤에서부터 남자, 앞에서부터 여자를 채우므로 두 성별이 함께 있는 줄은 최대 하나입니다.
    $boundary = $null
    foreach ($line in $Lines) {
        if (($line.older['남'].Count + $line.other['남'].Count) -and
            ($line.older['여'].Count + $line.other['여'].Count)) { $boundary = $line; break }
    }
    foreach ($line in $Lines) {
        while ($line.older_count -lt $line.edges.Count) {
            $donors = @{}
            foreach ($donor in $Lines) {
                if ($donor.older_count -le $donor.edges.Count) { continue }
                foreach ($gender in $genders) {
                    if (-not $donors.ContainsKey($gender) -and $donor.older[$gender].Count) { $donors[$gender] = $donor }
                }
            }
            if (-not $donors.Count) { return }
            $moved = $false
            foreach ($gender in $genders) {
                if (-not $line.other[$gender].Count -or -not $donors.ContainsKey($gender)) { continue }
                Switch-SeatLineAge $donors[$gender] $line $gender
                $moved = $true
                break
            }
            if ($moved) { continue }
            # 같은 성별을 바로 데려올 수 없다면 경계 줄에서 한 성별을 내보내고
            # 다른 성별의 연령2를 받습니다. 성별 모름은 줄을 옮기지 않습니다.
            if ($boundary -and $line -ne $boundary) {
                foreach ($gender in $genders) {
                    if (-not $line.other[$gender].Count -or -not $boundary.older[$gender].Count) { continue }
                    $replacement = $otherGender[$gender]
                    if (-not $boundary.other[$replacement].Count -or -not $donors.ContainsKey($replacement)) { continue }
                    Switch-SeatLineAge $boundary $line $gender
                    Switch-SeatLineAge $donors[$replacement] $boundary $replacement
                    $moved = $true
                    break
                }
            }
            if (-not $moved) { break }
        }
    }
}

function Set-SeatEdgeOrder($Slots, $People, $Retained, $OlderRows, $Hall, [string]$Edge) {
    foreach ($group in ($People | Group-Object group)) {
        $pending = @($group.Group | Where-Object { -not $Retained.ContainsKey([int]$_.row) })
        if (-not $pending.Count) { continue }
        $lines = @(foreach ($line in ($Slots | Where-Object owner -eq ([int]$group.Name) | Group-Object line | Sort-Object { [int]$_.Name })) {
            $openSeats = @($line.Group | Where-Object { $_.row -and -not $Retained.ContainsKey([int]$_.row) } | Sort-Object column)
            if ($openSeats.Count) {
                $openColumns = @($openSeats.column)
                @{
                    open = $openSeats; members = @{}; older_count = 0
                    edges = @(Get-SeatRowEdges $line.Group $Hall $Edge | Where-Object { $_.column -in $openColumns })
                    older = @{ '남' = [Collections.Generic.List[int]]::new(); '여' = [Collections.Generic.List[int]]::new() }
                    other = @{ '남' = [Collections.Generic.List[int]]::new(); '여' = [Collections.Generic.List[int]]::new() }
                }
            }
        })
        $backFirst = $lines.Clone()
        [Array]::Reverse($backFirst)
        foreach ($gender in @('남','여','모름')) {
            $members = @($pending | Where-Object gender -ceq $gender)
            $availableLines = $lines
            if ($gender -ceq '남') { $availableLines = $backFirst }
            $placed = 0
            foreach ($line in $availableLines) {
                while ($placed -lt $members.Count -and $line.members.Count -lt $line.open.Count) {
                    $row = [int]$members[$placed].row
                    $line.members[$row] = $true
                    if ($OlderRows.ContainsKey($row)) {
                        $line.older_count++
                        if ($gender -cne '모름') { $line.older[$gender].Add($row) }
                    }
                    elseif ($gender -cne '모름') { $line.other[$gender].Add($row) }
                    $placed++
                }
                if ($placed -eq $members.Count) { break }
            }
        }
        Set-SeatLineAges $lines
        foreach ($line in $lines) {
            $members = @($pending | Where-Object { $line.members.ContainsKey([int]$_.row) })
            $older = @($members | Where-Object { $OlderRows.ContainsKey([int]$_.row) })
            $usedRows = @{}
            $usedColumns = @{}
            foreach ($slot in $line.edges) {
                if ($usedRows.Count -eq $older.Count) { break }
                $slot.row = $older[$usedRows.Count].row
                $usedRows[[int]$slot.row] = $true
                $usedColumns[[int]$slot.column] = $true
            }
            $remaining = @($members | Where-Object { -not $usedRows.ContainsKey([int]$_.row) })
            $openSeats = @($line.open | Where-Object { -not $usedColumns.ContainsKey([int]$_.column) })
            for ($i = 0; $i -lt $openSeats.Count; $i++) { $openSeats[$i].row = $remaining[$i].row }
        }
    }
}

function New-SeatArrangement($People, $Previous, $Links, $Width, $Bands, [bool]$Keep, $Settings, $Pins, $OlderRows, $Table) {
    $positions = @{}
    $retained = @{}
    $valid = @{}
    foreach ($person in $People) { $valid[[int]$person.row] = $person }
    $height = 0
    $reference = @{}
    foreach ($pin in $Pins) {
        $key = Get-SeatKey $pin.line $pin.column
        $person = $pin.person
        if ($pin.column -gt $Width -or
            ($positions.ContainsKey($key) -and $positions[$key].row -ne $person.row) -or
            ($retained.ContainsKey([int]$person.row) -and $retained[[int]$person.row] -cne $key)) {
            Stop-Group 'fixed_seat_changed' @{ section = $pin.section; previous_row = $pin.previous_row; line = $pin.line; column = $pin.column }
        }
        $positions[$key] = New-SeatSlot $pin.line $pin.column $person.group $person.row $true
        $retained[[int]$person.row] = $key
        $height = [Math]::Max($height, $pin.line)
    }
    foreach ($slot in $Previous.slots) {
        if (-not $Keep -or $slot.column -gt $Width) { continue }
        $person = $Links[[int]$slot.row]
        $present = $person -and $valid.ContainsKey([int]$person.row)
        $key = Get-SeatKey $slot.line $slot.column
        if ($positions.ContainsKey($key)) { continue }
        $new = New-SeatSlot $slot.line $slot.column $slot.owner
        if ($present -and $person.group -eq $slot.owner -and -not $retained.ContainsKey([int]$person.row)) {
            $new.row = $person.row
            $retained[[int]$person.row] = $true
        }
        elseif ($slot.row -and -not $reference.ContainsKey([int]$slot.owner)) { $reference[[int]$slot.owner] = [int]$slot.line }
        $positions[$key] = $new
        $height = [Math]::Max($height, $slot.line)
    }

    $groups = @($People | Group-Object group | Sort-Object { [int]$_.Name })
    $laneStarts = @{}
    for ($g = 0; $g -lt $groups.Count; $g++) {
        $group = [int]$groups[$g].Name
        $pending = @(Get-SeatOrder @($groups[$g].Group | Where-Object { -not $retained.ContainsKey([int]$_.row) }) $Settings.order)
        if (-not $pending.Count) { continue }
        $lane = $g % $Bands.Count
        $cols = Get-SeatLane $Bands $lane
        $zone = @($positions.Values | Where-Object owner -eq $group | Sort-Object line,column)
        if ($Keep -and $zone.Count) {
            $anchor = [int]$zone[0].line
            if ($reference.ContainsKey($group)) { $anchor = $reference[$group] }
            $free = @($zone | Where-Object { -not $_.row } | Sort-Object @{Expression = { $_.line -ne $anchor }},line,column)
            $bound = [Math]::Min($free.Count, $pending.Count)
            for ($i = 0; $i -lt $bound; $i++) { $free[$i].row = $pending[$i].row }
            if ($bound -eq $pending.Count) { continue }
            $pending = @($pending[$bound..($pending.Count - 1)])
            $column = [int]$zone[0].column
            $left = 1
            for ($b = 0; $b -lt $Bands.Count; $b++) {
                if ($column -lt $left + $Bands[$b]) { $lane = $b; break }
                $left += $Bands[$b]
            }
            $cols = Get-SeatLane $Bands $lane
        }
        $line = 1
        if ($Keep -and $Previous) { $line = [int]$Previous.height + 1 }
        elseif ($laneStarts.ContainsKey($lane)) { $line = $laneStarts[$lane] }
        $placed = 0
        while ($placed -lt $pending.Count) {
            if ($line -gt 190) { Stop-Group 'too_many_people' }
            $free = @($cols | Where-Object { -not $positions.ContainsKey((Get-SeatKey $line $_)) })
            if ($pending.Count - $placed -lt $free.Count -and $lane -lt ($Bands.Count - 1) / 2) { [Array]::Reverse($free) }
            foreach ($col in $free) {
                if ($placed -ge $pending.Count) { break }
                $positions[(Get-SeatKey $line $col)] = New-SeatSlot $line $col $group $pending[$placed].row
                $placed++
            }
            $height = [Math]::Max($height, $line)
            if ($placed -eq $pending.Count) { $laneStarts[$lane] = $line }
            $line++
        }
    }
    $slots = @($positions.Values | Sort-Object line,column)
    if ($Settings.order -ceq 'gender_back_age_edge') {
        Set-SeatEdgeOrder $slots $People $retained $OlderRows (Get-SeatHallGeometry $Table) $Settings.outer_edge
    }
    return @{ slots = $slots; height = [Math]::Max(1, $height); width = $Width; bands = $Bands }
}

function Get-SeatFixedPlacements($Schedule, $Previous, $Links) {
    $halls = @{ '합반' = $Schedule.hall }
    foreach ($division in $Schedule.divisions) { $halls[$division.course] = $division.hall }
    $placements = @{}
    foreach ($old in $Previous) {
        foreach ($slot in $old.slots) {
            if (-not $slot.fixed) { continue }
            $person = $Links[[int]$slot.row]
            $destination = $old.key
            if ($old.keep_seats -and $person) { $destination = [string]$person.division }
            if (-not $person -or $halls[$destination] -cne $old.hall -or
                (-not $old.keep_seats -and $old.key -cne '합반' -and $person.division -cne $old.key)) {
                Stop-Group 'fixed_seat_changed' @{ section = $old.key; previous_row = $slot.row; line = $slot.line; column = $slot.column }
            }
            # 공유 분반은 실제 강의장만 확인합니다. 고정 좌표는 합반에서 한 번 가져옵니다.
            if ($old.keep_seats) { continue }
            $key = $old.key
            if ($old.hall -ceq $Schedule.hall) { $key = '합반' }
            $placements[$key] += @(@{ section = $old.key; line = $slot.line; column = $slot.column; previous_row = $slot.row; person = $person })
        }
    }
    return $placements
}

function Get-SeatCharts($Layouts, $Settings, $People, $Previous, $Links, [bool]$Keep, $Pins, $OlderRows) {
    $results = [Collections.Generic.List[object]]::new()
    foreach ($layout in $Layouts) {
        $base = @($Previous | Where-Object { $_.key -ceq $layout.key -and $_.hall -ceq $layout.hall })[0]
        $subset = $People
        if ($layout.key -cne '합반') { $subset = @($People | Where-Object division -ceq $layout.key) }
        $byRow = @{}
        foreach ($person in $subset) { $byRow[[int]$person.row] = $person }
        if ($layout.keep_seats) {
            $combined = $results[0]
            $arrangement = @{ width = $combined.width; height = $combined.height; bands = $combined.bands
                slots = @(foreach ($slot in $combined.slots) {
                    if ($byRow.ContainsKey([int]$slot.row)) { New-SeatSlot $slot.line $slot.column $slot.owner $slot.row $slot.fixed }
                    else { New-SeatSlot $slot.line $slot.column $slot.owner }
                }) }
        }
        else {
            if ($Keep -and -not $base -and $layout.key -ceq '합반') {
                $oldHall = @($Previous | Where-Object { $_.hall -ceq $layout.hall -and -not $_.keep_seats })
                if ($oldHall.Count -eq 1) { $base = $oldHall[0] }
            }
            $bands = @(Get-SeatBands $layout.hall_table @($subset | Group-Object group).Count)
            if ($base -and $Keep -and $base.width -eq $layout.hall_table.table.width) { $bands = $base.bands }
            $width = [int]($bands | Measure-Object -Sum).Sum
            $arrangement = New-SeatArrangement $subset $base $Links $width $bands $Keep $Settings $Pins[$layout.key] $OlderRows $layout.hall_table.table
        }
        $arrangement.key = $layout.key
        $arrangement.hall = $layout.hall
        $arrangement.keep_seats = $layout.keep_seats
        $results.Add($arrangement)
    }
    return , $results.ToArray()
}

function Get-SeatAt($Chart, $Person) {
    $match = @($Chart.slots | Where-Object row -eq $Person.row)
    if ($match.Count -ne 1) { Stop-Group 'person_not_found' @{ row = $Person.row } }
    return $match[0]
}

function Resolve-SeatPerson($People, $Reference) {
    if (-not $Reference -or (-not $Reference.row -and -not $Reference.name)) { Stop-Group 'request_invalid' }
    $match = @($People | Where-Object {
        (-not $Reference.row -or $_.row -eq $Reference.row) -and
        (-not $Reference.group -or $_.group -eq $Reference.group) -and
        (-not $Reference.name -or $_.name -ceq $Reference.name)
    })
    if (-not $match.Count) { Stop-Group 'person_not_found' }
    if ($match.Count -gt 1) { Stop-Group 'ambiguous_person' @{ rows = @($match | ForEach-Object row) } }
    return $match[0]
}

function Copy-SeatReviewCharts($Charts) {
    return , @(foreach ($chart in $Charts) {
        @{ key = $chart.key; hall = $chart.hall; height = $chart.height; width = $chart.width; bands = $chart.bands; keep_seats = $chart.keep_seats
            slots = @(foreach ($slot in $chart.slots) { New-SeatSlot $slot.line $slot.column $slot.owner $slot.row $slot.fixed }) }
    })
}

function Sync-SeatSameHall($Charts, $People) {
    $combined = $Charts[0]
    foreach ($chart in $Charts) {
        if (-not $chart.keep_seats) { continue }
        $members = @{}
        foreach ($person in $People) { if ($person.division -ceq $chart.key) { $members[[int]$person.row] = $true } }
        $chart.slots = @(foreach ($slot in $combined.slots) {
            if ($members.ContainsKey([int]$slot.row)) { New-SeatSlot $slot.line $slot.column $slot.owner $slot.row $slot.fixed }
            else { New-SeatSlot $slot.line $slot.column $slot.owner }
        })
        $chart.height = $combined.height
        $chart.width = $combined.width
        $chart.bands = $combined.bands
    }
}

function Find-SeatEdgeTarget($Chart, $Person, $Seat, $Table, [string]$Edge) {
    $hall = Get-SeatHallGeometry $Table
    $zone = @($Chart.slots | Where-Object owner -eq $Person.group | Group-Object line |
        Sort-Object { [int]$_.Name -ne $Seat.line }, { [int]$_.Name })
    foreach ($line in $zone) {
        $ends = @(Get-SeatRowEdges $line.Group $hall $Edge)
        foreach ($end in $ends) { if ($end.row -eq $Seat.row) { return $end } }
        if (-not $Seat.fixed) {
            foreach ($end in $ends) { if (-not $end.row -and -not $end.fixed) { return $end } }
        }
    }
    Stop-Group 'edge_seat_unavailable' @{ section = $Chart.key; group = $Person.group }
}

function Invoke-SeatEdits($Charts, $People, $Changes, $Layouts, [string]$OuterEdge) {
    foreach ($change in $Changes) {
        $key = $change.section
        if (-not $key) { $key = '합반' }
        $chartMatch = @($Charts | Where-Object key -ceq $key)
        if ($chartMatch.Count -ne 1) { Stop-Group 'request_invalid' }
        $chart = $chartMatch[0]
        if ($chart.keep_seats) { $chart = $Charts[0] }
        if ($change.op -ceq 'swap') {
            $person = Resolve-SeatPerson $People $change.a
            $other = Resolve-SeatPerson $People $change.b
            if ($chartMatch[0].keep_seats -and ($person.division -cne $key -or $other.division -cne $key)) { Stop-Group 'request_invalid' }
            $a = Get-SeatAt $chart $person
            $b = Get-SeatAt $chart $other
            if ($a.fixed -or $b.fixed -or $a.row -eq $b.row) { Stop-Group 'fixed_seat_changed' @{ rows = @($a.row, $b.row) } }
            $a.row = $other.row
            $a.owner = $other.group
            $b.row = $person.row
            $b.owner = $person.group
            [pscustomobject]@{ op = 'swap'; section = $chart.key; rows = @($person.row, $other.row) }
        }
        elseif ($change.op -cin @('pin','pin_edge','unpin')) {
            $person = Resolve-SeatPerson $People $change.person
            if ($chartMatch[0].keep_seats -and $person.division -cne $key) { Stop-Group 'request_invalid' }
            $seat = Get-SeatAt $chart $person
            if ($change.op -ceq 'unpin') {
                $seat.fixed = $false
                [pscustomobject]@{ op = 'unpin'; section = $chart.key; row = $person.row }
                continue
            }
            if ($change.op -ceq 'pin_edge') {
                $edge = $OuterEdge
                if ($change.PSObject.Properties['edge']) {
                    if ($change.edge -isnot [string] -or $change.edge -cnotin @('wall','aisle','both')) { Stop-Group 'request_invalid' }
                    $edge = $change.edge
                }
                if ($change.PSObject.Properties['line'] -or $change.PSObject.Properties['column']) { Stop-Group 'request_invalid' }
                $layout = @($Layouts | Where-Object key -ceq $chart.key)[0]
                $target = @(Find-SeatEdgeTarget $chart $person $seat $layout.hall_table.table $edge)
                $line = $target[0].line
                $column = $target[0].column
            }
            else {
                if ([string]$change.line -notmatch '^[1-9][0-9]{0,2}$' -or [string]$change.column -notmatch '^[1-9][0-9]?$' -or
                    [int]$change.line -gt $chart.height -or [int]$change.column -gt $chart.width) { Stop-Group 'request_invalid' }
                $line = [int]$change.line
                $column = [int]$change.column
                $target = @($chart.slots | Where-Object { $_.line -eq $line -and $_.column -eq $column })
            }
            if ($target.Count -and $target[0].row -and $target[0].row -ne $seat.row) { Stop-Group 'seat_occupied' @{ row = $target[0].row } }
            if ($seat.fixed -and ($seat.line -ne $line -or $seat.column -ne $column)) {
                Stop-Group 'fixed_seat_changed' @{ row = $person.row }
            }
            if ($seat.line -eq $line -and $seat.column -eq $column) { $seat.fixed = $true }
            else {
                if ($target.Count) {
                    $target[0].row = $person.row
                    $target[0].owner = $person.group
                    $target[0].fixed = $true
                }
                else { $chart.slots += New-SeatSlot $line $column $person.group $person.row $true }
                $seat.row = 0
                $seat.fixed = $false
            }
            [pscustomobject]@{ op = 'pin'; section = $chart.key; row = $person.row; line = $line; column = $column }
        }
        else { Stop-Group 'request_invalid' }
    }
    Sync-SeatSameHall $Charts $People
}

function Get-SeatPositionDiff($Before, $After, $Links) {
    $old = @{}
    $keys = @{}
    foreach ($chart in $Before) {
        foreach ($slot in $chart.slots) {
            if (-not $slot.row) { continue }
            $address = "$($chart.key)/$($slot.line)/$($slot.column)"
            $old[$address] = $slot
            $keys[$address] = @{ section = $chart.key; line = $slot.line; column = $slot.column }
        }
    }
    $now = @{}
    foreach ($chart in $After) {
        foreach ($slot in $chart.slots) {
            if (-not $slot.row) { continue }
            $address = "$($chart.key)/$($slot.line)/$($slot.column)"
            $now[$address] = $slot
            $keys[$address] = @{ section = $chart.key; line = $slot.line; column = $slot.column }
        }
    }
    foreach ($address in @($keys.Keys | Sort-Object { $keys[$_].section }, { $keys[$_].line }, { $keys[$_].column })) {
        $from = $old[$address]
        $to = $now[$address]
        $unchanged = $from -and $to -and $Links[[int]$from.row].row -eq $to.row -and $from.owner -eq $to.owner
        if ($unchanged -and $from.fixed -eq $to.fixed) { continue }
        $location = $keys[$address]
        [ordered]@{ section = $location.section; line = $location.line; column = $location.column
            visual_changed = (-not $unchanged); previous_row = $(if ($from) { $from.row }); row = $(if ($to) { $to.row }); previous_group = $(if ($from) { $from.owner }); group = $(if ($to) { $to.owner }) }
    }
}
