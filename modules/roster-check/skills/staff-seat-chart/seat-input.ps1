# 입력 파일은 해시를 먼저 재고, 허용한 열의 값만 사람 목록으로 옮깁니다.
function Get-SeatFileHash([string]$Path, [long]$Limit = 52428800) {
    $path = Assert-InputPath $Path
    if ($env:OS -eq 'Windows_NT' -and $path.Substring(2).Contains(':')) { Stop-Group 'unsafe_path' }
    $stream = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    try {
        if ($stream.Length -gt $Limit) { Stop-Group 'file_too_large' }
        $sha = [Security.Cryptography.SHA256]::Create()
        try { return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '') }
        finally { $sha.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Find-SeatFile($Root, [string[]]$Parts) {
    $path = $Root
    for ($index = 0; $index -lt $Parts.Count; $index++) {
        $path = Join-Path $path $Parts[$index]
        if (-not (Get-SafeItem $path ($index -lt $Parts.Count - 1) $true)) { return $null }
    }
    return $path
}

function Get-SeatChoice($Value, $Allowed) {
    if ($Value -cnotin ([string[]]$Allowed)) { Stop-Group 'config_invalid' }
    return $Value
}

function Test-SeatLabel($Value, [int]$Length = 40) {
    return ($Value -is [string] -and $Value.Length -le $Length -and $Value.Trim() -ceq $Value -and $Value -match '^[\p{L}\p{N}][\p{L}\p{N} .·()~,/:·-]*$')
}

function Get-SeatSettings($Root, $RequestedProfile) {
    $path = Find-SeatFile $Root @('기관설정','자리배치표_기준.json')
    $cfg = $null
    $hash = ''
    if ($path) {
        $file = Read-JsonFile $path 'config_invalid'
        $cfg = $file.value
        $hash = $file.hash
        if ($cfg.schema -cne 'staff-seat-chart-config/1') { Stop-Group 'config_invalid' }
    }
    $profiles = @{
        '1-2' = [pscustomobject]@{ divisions = @(
            [pscustomobject]@{ course = '1과정'; hall = '큰 강의장' },
            [pscustomobject]@{ course = '2과정'; hall = '작은 강의장' }) }
        '3-4' = [pscustomobject]@{ divisions = @(
            [pscustomobject]@{ course = '4과정'; hall = '큰 강의장' },
            [pscustomobject]@{ course = '3과정'; hall = '작은 강의장' }) }
        combined = [pscustomobject]@{ divisions = @() }
    }
    foreach ($p in $cfg.profiles.PSObject.Properties) {
        if ($p.Name -cnotmatch '^[a-z0-9][a-z0-9-]{0,19}$') { Stop-Group 'config_invalid' }
        $profiles[$p.Name] = $p.Value
    }
    $profile = $RequestedProfile
    if (-not $profile) { $profile = $cfg.default_profile }
    if (-not $profile) { $profile = '1-2' }
    if (-not $profiles.ContainsKey($profile)) { Stop-Group 'config_invalid' }
    $selection = $profiles[$profile]
    $settings = [ordered]@{
        profile = $profile; hall = '큰 강의장'; time = ''; divisions = @()
        order = 'alternate_gender'; outer_edge = 'wall'; final_file = 'standalone'
        before_confirm = 'compact'; after_confirm = 'preserve'
        print_roster = $true; division_style = 'plain'; routing_work = ''; routing_change = '자리표 확정'
        notice_keys = [pscustomobject]@{ hall = '합반 강의장'; time = '합반 시간'; division_halls = @{} }
        templates = @(); hash = $hash
    }
    foreach ($obj in @($cfg, $selection)) {
        if (-not $obj) { continue }
        foreach ($key in @($settings.Keys)) {
            if ($key -notin @('hash','profile') -and $obj.PSObject.Properties[$key]) { $settings[$key] = $obj.$key }
        }
    }
    $null = Get-SeatChoice $settings.order @('alternate_gender','roster','gender_back_age_edge')
    $null = Get-SeatChoice $settings.outer_edge @('wall','aisle','both')
    $null = Get-SeatChoice $settings.final_file @('standalone','adopt_required')
    $null = Get-SeatChoice $settings.before_confirm @('compact','preserve')
    $null = Get-SeatChoice $settings.after_confirm @('compact','preserve')
    $null = Get-SeatChoice $settings.division_style @('plain','groups','template')
    if ($settings.print_roster -isnot [bool] -or -not (Test-SeatLabel $settings.hall) -or
        ($settings.time -and -not (Test-SeatLabel $settings.time 80)) -or -not (Test-SeatLabel $settings.routing_change)) {
        Stop-Group 'config_invalid'
    }
    Assert-SeatDivisions $settings.divisions
    return $settings
}

function Assert-SeatDivisions($Values) {
    if ($null -eq $Values -or $Values -isnot [array] -or $Values.Count -gt 12) { Stop-Group 'config_invalid' }
    $seen = @{}
    foreach ($division in $Values) {
        if (-not (Test-SeatLabel $division.course) -or $division.course -match '[()]' -or $division.course -ceq '합반' -or
            -not (Test-SeatLabel $division.hall) -or $seen.ContainsKey((ConvertTo-HeaderKey $division.course))) { Stop-Group 'config_invalid' }
        $seen[(ConvertTo-HeaderKey $division.course)] = $true
    }
}

function Read-SeatSchedule($Root, $Settings, $Schedule, [string]$Session) {
    $result = [ordered]@{ hall = $Settings.hall; time = $Settings.time; divisions = $Settings.divisions; hash = ''; source = 'settings' }
    if ($Session) {
        if ($Session -cnotmatch '^[a-zA-Z0-9가-힣][a-zA-Z0-9가-힣_-]{0,79}$') { Stop-Group 'invalid_arguments' }
        $path = Find-SeatFile $Root @('지식','공지','회차확정',($Session + '.json'))
        if ($path) {
            $file = Read-JsonFile $path 'config_invalid'
            $history = $file.value
            if ($history.schema -cne 'staff-notice-confirmed-session/1' -or $history.session -cne $Session -or -not $history.revisions.Count) {
                Stop-Group 'config_invalid'
            }
            $values = $history.revisions[-1].values
            foreach ($key in @('hall','time')) {
                $label = $Settings.notice_keys.$key
                if ($label -and $values.PSObject.Properties[$label]) { $result[$key] = $values.$label }
            }
            $result.divisions = @(foreach ($division in $result.divisions) {
                $hall = $division.hall
                $label = $null
                if ($Settings.notice_keys.division_halls) { $label = $Settings.notice_keys.division_halls.PSObject.Properties[$division.course].Value }
                if ($label -and $values.PSObject.Properties[$label]) { $hall = $values.$label }
                [pscustomobject]@{ course = $division.course; hall = $hall }
            })
            $result.hash = $file.hash
            $result.source = 'confirmed_notice'
        }
    }
    if ($Schedule) {
        foreach ($key in @('hall','time','divisions')) {
            if ($Schedule.PSObject.Properties[$key]) { $result[$key] = $Schedule.$key }
        }
        $result.source = 'staff'
    }
    if (-not (Test-SeatLabel $result.hall) -or ($result.time -and -not (Test-SeatLabel $result.time 80))) { Stop-Group 'config_invalid' }
    Assert-SeatDivisions $result.divisions
    return $result
}

function Get-SeatGroupSource($Root, $RoundName) {
    $start = $script:Streams.Count
    try {
        $state = Open-RoundState $Root $RoundName $false
        if (-not $state -or $state.state.phase -cne 'confirmed') { Stop-Group 'group_not_confirmed' }
        $confirmed = Read-ConfirmedVersion $Root $RoundName $state $false
        $record = Get-StateRecord $state.state
        foreach ($path in @($record.paths.roster, $record.paths.leaders)) {
            if ($path) { $null = Assert-InputPath $path }
        }
        if (-not (Test-Basis $Root $RoundName $record $confirmed.review)) { Stop-Group 'group_basis_changed' }
        $path = Join-Path $confirmed.dir '조편성표.csv'
        if (-not $confirmed.review.division -or -not $confirmed.confirmed.receipt_sha256) {
            Stop-Group 'group_division_contract_missing'
        }
        return [ordered]@{ path = (Assert-InputPath $path); hash = $confirmed.csv_sha256; version = $confirmed.version
            digest = $confirmed.digest; receipt = $confirmed.confirmed.receipt_sha256; roster_hash = $confirmed.review.inputs.roster.sha256 }
    }
    finally {
        while ($script:Streams.Count -gt $start) {
            $last = $script:Streams.Count - 1
            $script:Streams[$last].Dispose()
            $script:Streams.RemoveAt($last)
        }
    }
}

function Get-SeatHeaders($Cells, [bool]$FromKit, [string]$Columns, $Divisions, [bool]$ReadAgeGroup) {
    $aliases = @{
        name = @('이름','성명'); gender = @('성별'); group = @('합반 조','조')
        division = @('참가자1: 과정 선택','과정 선택','분반'); leader = @('합반 조장')
    }
    if ($FromKit) {
        $aliases.group = @('조')
        $aliases.division = @('분반')
        $aliases.Remove('leader')
        $aliases.role = @('역할')
        $aliases.course = @('과정')
        $aliases.center = @('센터')
        $aliases.row = @('명단 행')
    }
    if ($ReadAgeGroup) { $aliases.age_group = @('연령그룹') }
    $custom = $null
    if ($Columns) {
        if ($FromKit -or $Columns -notmatch '^분반\s*=\s*([^;=]+)$') { Stop-Group 'invalid_arguments' }
        $custom = $Matches[1].Trim()
    }
    $result = @{}
    foreach ($key in $aliases.Keys) {
        $wanted = @($aliases[$key] | ForEach-Object { ConvertTo-HeaderKey $_ })
        $found = @($Cells.Keys | Where-Object { (ConvertTo-HeaderKey $Cells[$_]) -cin $wanted })
        if ($key -eq 'division' -and $custom) {
            if ($custom -match '^[A-Z]{1,3}$') {
                $col = Get-ColumnIndex $custom
                $found = @($Cells.Keys | Where-Object { $_ -eq $col })
            }
            else { $found = @($Cells.Keys | Where-Object { (ConvertTo-HeaderKey $Cells[$_]) -ceq (ConvertTo-HeaderKey $custom) }) }
            if ($found.Count -eq 1) {
                $title = ConvertTo-HeaderKey $Cells[$found[0]]
                if ($title -match '상담|나이|연령|호수|연락|전화|메일|주소|참고|생년|생일|출생|과정$|^(age|dob|birthdate|dateofbirth)$' -and $title -notin @('분반과정','분반선택과정')) {
                    Stop-Group 'sensitive_column'
                }
            }
        }
        if ($found.Count -gt 1) { Stop-Group 'needs_column' @{ field = $key; columns = @($found | Sort-Object | ForEach-Object { Get-ColumnLetter $_ }) } }
        if ($found.Count -eq 1) { $result[$key] = [int]$found[0] }
    }
    foreach ($key in $aliases.Keys) {
        $required = $key -in @('name','group','role','row','course','center') -or ($key -eq 'division' -and ($FromKit -or $custom -or $Divisions.Count))
        if ($required -and -not $result.ContainsKey($key)) { Stop-Group 'needs_column' @{ field = $key } }
    }
    if (@($result.Values | Group-Object | Where-Object Count -gt 1).Count) { Stop-Group 'needs_column' @{ field = 'division' } }
    return $result
}

function Read-SeatDelimited([string]$Path, $HeaderOptions) {
    $text = Read-TextFile $Path
    $delimiter = ','
    if ([IO.Path]::GetExtension($Path) -ieq '.tsv') { $delimiter = "`t" }
    $d = [regex]::Escape($delimiter)
    $pattern = [regex]::new(('\G(?:"(?<q>(?:[^"]|"")*)"|(?<p>[^"' + $d + '\r\n]*))(?<end>' + $d + '|\r\n|\n|\r|$)'), 'None', [TimeSpan]::FromSeconds(4))
    $index = 0
    $column = 0
    $row = 1
    $fields = $null
    $cells = @{}
    while ($index -lt $text.Length) {
        $match = $pattern.Match($text, $index)
        if (-not $match.Success -or -not $match.Length -or $column -ge 16384) { Stop-Group 'unreadable_file' @{ row = $row } }
        if (-not $fields -or $column -in $fields.Values) {
            $value = $match.Groups['p'].Value
            if ($match.Groups['q'].Success) { $value = $match.Groups['q'].Value.Replace('""','"') }
            if ($value.Trim()) { $cells[$column] = $value.Trim() }
        }
        $index += $match.Length
        if ($match.Groups['end'].Value -ceq $delimiter -and $index -lt $text.Length) { $column++; continue }
        if ($cells.Count) {
            if (-not $fields) { $fields = Get-SeatHeaders $cells @HeaderOptions; @{ fields = $fields } }
            else { @{ row = $row; cells = $cells } }
        }
        $column = 0
        $row++
        $cells = @{}
    }
}

function Read-SeatXlsxCell($Cell, $Shared, [int]$Row, [bool]$IsHeader) {
    if (-not $IsHeader -and ($Cell.SelectSingleNode("./*[local-name()='f']") -or $Cell.GetAttribute('t') -ceq 'e')) {
        Stop-Group 'invalid_source_row' @{ row = $Row }
    }
    if ($Cell.GetAttribute('t') -ceq 'inlineStr') { $source = $Cell }
    else {
        $v = $Cell.SelectSingleNode("./*[local-name()='v']")
        if (-not $v) { return '' }
        if ($Cell.GetAttribute('t') -cne 's') { return $v.InnerText.Trim() }
        if ($v.InnerText -notmatch '^\d{1,8}$' -or [int]$v.InnerText -ge $Shared.Count) { Stop-Group 'unreadable_file' @{ row = $Row } }
        $source = $Shared[[int]$v.InnerText]
    }
    return (($source.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]") | ForEach-Object { $_.InnerText }) -join '').Trim()
}

function Read-SeatXlsx($Path, $Sheet, $HeaderOptions) {
    $zip = Open-Zip $Path
    try {
        $workbook = Read-SeatXml $zip 'xl/workbook.xml'
        $sharedDoc = Read-SeatXml $zip 'xl/sharedStrings.xml' -Optional
        $shared = @()
        if ($sharedDoc) { $shared = $sharedDoc.DocumentElement.SelectNodes("./*[local-name()='si']") }
        $relationships = Get-SeatRelationships $zip 'xl/_rels/workbook.xml.rels' 'xl/workbook.xml'
        foreach ($item in $workbook.DocumentElement.SelectNodes("./*[local-name()='sheets']/*[local-name()='sheet']")) {
            if (($Sheet -and $item.GetAttribute('name') -cne $Sheet) -or (-not $Sheet -and $item.GetAttribute('state') -in @('hidden','veryHidden'))) { continue }
            $relation = $relationships[(Get-RelationId $item)]
            if (-not $relation -or $relation.type -notmatch '/worksheet$' -or $relation.path -cnotmatch '^xl/worksheets/[^/]+\.xml$') { Stop-Group 'unreadable_file' }
            $doc = Read-SeatXml $zip $relation.path
            $rowNumber = 0
            $fields = $null
            foreach ($row in $doc.DocumentElement.SelectNodes("./*[local-name()='sheetData']/*[local-name()='row']")) {
                $number = $row.GetAttribute('r')
                if ($number -notmatch '^\d{1,7}$' -or [int]$number -le $rowNumber -or [int]$number -gt 1048576) { Stop-Group 'unreadable_file' }
                $rowNumber = [int]$number
                $cells = @{}
                $previous = -1
                foreach ($cell in $row.SelectNodes("./*[local-name()='c']")) {
                    if ($cell.GetAttribute('r') -cnotmatch '^([A-Z]{1,3})([0-9]+)$' -or [int]$Matches[2] -ne $rowNumber) { Stop-Group 'unreadable_file' }
                    $col = Get-ColumnIndex $Matches[1]
                    if ($col -le $previous -or $col -ge 16384) { Stop-Group 'unreadable_file' }
                    $previous = $col
                    if (-not $fields -or $col -in $fields.Values) {
                        if ($fields -and $col -eq $fields.age_group -and
                            ($cell.SelectSingleNode("./*[local-name()='f']") -or $cell.GetAttribute('t') -ceq 'e')) { continue }
                        $value = Read-SeatXlsxCell $cell $shared $rowNumber (-not $fields)
                        if ($value) { $cells[$col] = $value }
                    }
                }
                if (-not $cells.Count) { continue }
                if (-not $fields) { $fields = Get-SeatHeaders $cells @HeaderOptions; @{ fields = $fields } }
                else { @{ row = $rowNumber; cells = $cells } }
            }
            if ($fields) { return }
        }
        Stop-Group 'sheet_not_found'
    }
    finally { $zip.Dispose() }
}

function Get-SeatPeople($Source, $Schedule, [bool]$ReadAgeGroup) {
    $kit = $Source.kind -ceq 'group'
    $extension = [IO.Path]::GetExtension($Source.path).ToLowerInvariant()
    if ($extension -notin @('.csv','.tsv','.xlsx','.xlsm') -or ($Source.sheet -and $extension -notin @('.xlsx','.xlsm'))) { Stop-Group 'invalid_arguments' }
    $headerOptions = @{ FromKit = $kit; Columns = $Source.columns; Divisions = $Schedule.divisions; ReadAgeGroup = $ReadAgeGroup }
    $fields = $null
    $people = [Collections.Generic.List[object]]::new()
    $excluded = 0
    $seenRows = @{}
    $olderRows = @{}
    $read = {
        if ($extension -in @('.csv','.tsv')) { Read-SeatDelimited $Source.path $headerOptions }
        else { Read-SeatXlsx $Source.path $Source.sheet $headerOptions }
    }
    . $read | ForEach-Object {
        $item = $_
        if ($item.fields) { $fields = $item.fields }
        else {
            $older = $fields.ContainsKey('age_group') -and $item.cells[$fields.age_group] -ceq '연령2'
            if ($fields.ContainsKey('age_group')) {
                $item.cells.Remove($fields.age_group)
                if (-not $item.cells.Count) { return }
            }
            $values = @{}
            foreach ($field in $fields.Keys) {
                if ($field -cne 'age_group') { $values[$field] = [string]$item.cells[$fields[$field]] }
            }
            $row = [int]$item.row
            if ($kit -and $values.role -ceq '조장') { $excluded++ }
            elseif (-not $kit -and $values.leader -ceq '조장') { $excluded++ }
            else {
                if ($kit) {
                    if ($values.role -cne '참가자' -or $values.row -notmatch '^[1-9][0-9]{0,6}$') { Stop-Group 'invalid_source_row' @{ row = $row } }
                    $row = [int]$values.row
                }
                if ($seenRows.ContainsKey($row) -or $values.name -cnotmatch "^[\p{L}][\p{L}\p{M}\p{N} .'’·-]{0,39}$" -or
                    $values.group -notmatch '^([1-9][0-9]{0,2})\s*(?:조)?$') { Stop-Group 'invalid_source_row' @{ row = $row } }
                $group = [int]$Matches[1]
                $division = ''
                if ($Schedule.divisions.Count) {
                    $allowed = @($Schedule.divisions | Where-Object { (ConvertTo-HeaderKey $_.course) -ceq (ConvertTo-HeaderKey $values.division) })
                    if ($allowed.Count -ne 1) { Stop-Group 'division_invalid' @{ row = $row; column = (Get-ColumnLetter $fields.division) } }
                    $division = $allowed[0].course
                }
                $gender = '모름'
                if ($values.gender -in @('남','남자','남성','m','male')) { $gender = '남' }
                if ($values.gender -in @('여','여자','여성','f','female')) { $gender = '여' }
                $person = [pscustomobject]@{ row = $row; name = $values.name; group = $group; division = $division; gender = $gender
                    center = [string]$values.center; course = [string]$values.course }
                $seenRows[$row] = $true
                if ($older) { $olderRows[$row] = $true }
                $people.Add($person)
                if ($people.Count -gt 500) { Stop-Group 'too_many_people' }
            }
        }
    }
    if (-not $people.Count) { Stop-Group 'no_participants' }
    if ((Get-SeatFileHash $Source.path) -cne $Source.hash) { Stop-Group 'source_changed_during_run' }
    return @{ people = $people.ToArray(); excluded = $excluded; gender_available = $fields.ContainsKey('gender'); older_rows = $olderRows }
}

function Read-SeatRouting($Root, $Settings) {
    $paths = @(@('기관설정','연쇄순서.md'), @('내설정','연쇄순서.md'))
    $warning = '알릴 곳 확인 필요. 조 배정 확정 때 인쇄 담당과 조장방 알림 초안이 이미 나왔을 수 있습니다.'
    foreach ($parts in $paths) {
        $path = Find-SeatFile $Root $parts
        if (-not $path) { continue }
        $stamp = Get-SeatFileHash $path
        $works = @(Get-RoutingWorkSections (Read-TextFile $path))
        $work = @($works | Where-Object { -not $Settings.routing_work -or $_.Groups['name'].Value.Trim() -ceq $Settings.routing_work })
        $targets = @()
        if ($work.Count -eq 1 -and $work[0].Groups['marks'].Value -ceq '##') {
            $lines = $work[0].Groups['body'].Value.Split([char]10)
            $roleHeadings = @(Find-RoutingTableHeading $lines '알릴 곳')
            $validRolesHeading = $roleHeadings.Count -eq 0 -or ($roleHeadings.Count -eq 1 -and $roleHeadings[0].valid)
            $changes = Read-RoutingTable $lines '변경 종류별 알릴 곳'
            $roles = Read-RoutingTable $lines '알릴 곳'
            if ($validRolesHeading -and $changes -and $changes.columns.ContainsKey('변경')) {
                $newKey = $changes.columns.ContainsKey('알릴 곳(차례대로)')
                $oldKey = $changes.columns.ContainsKey('알릴 곳')
                $changeNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                $validChanges = $newKey -xor $oldKey
                foreach ($entry in $changes.entries) {
                    $name = $entry[$changes.columns['변경']]
                    if (-not $name -or -not $changeNames.Add($name)) { $validChanges = $false; break }
                }
                $rows = @($changes.entries | Where-Object { $_[$changes.columns['변경']] -ceq $Settings.routing_change })
                if ($validChanges -and $rows.Count -eq 1) {
                    $orderKey = if ($newKey) { '알릴 곳(차례대로)' } else { '알릴 곳' }
                    $targetText = [string]$rows[0][$changes.columns[$orderKey]]
                    $validRoles = $roleHeadings.Count -eq 0
                    $roleNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                    if ($roles) {
                        $newRole = $roles.columns.ContainsKey('알릴 곳')
                        $oldRole = $roles.columns.ContainsKey('받는 곳')
                        $validRoles = $newRole -xor $oldRole
                        if ($validRoles) {
                            $roleKey = if ($newRole) { '알릴 곳' } else { '받는 곳' }
                            foreach ($entry in $roles.entries) {
                                $name = $entry[$roles.columns[$roleKey]]
                                if (-not $name -or -not $roleNames.Add($name)) { $validRoles = $false; break }
                            }
                        }
                    }
                    # 명시적으로 비어 있는 수신 칸만 무알림입니다. 구분 표시로 비어 보이는 칸은 오류입니다.
                    if ($validRoles -and $targetText -ceq '') { $warning = '' }
                    elseif ($validRoles -and $roles) {
                        $names = @($targetText -split '[,→]' | ForEach-Object { $_.Trim() })
                        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                        $validTargets = $true
                        foreach ($name in $names) {
                            if (-not $name -or -not $roleNames.Contains($name) -or -not $seen.Add($name)) {
                                $validTargets = $false
                                break
                            }
                        }
                        if ($validTargets -and $names.Count -gt 0) { $targets = $names; $warning = '' }
                    }
                }
            }
        }
        if ((Get-SeatFileHash $path) -cne $stamp) { Stop-Group 'source_changed_during_run' }
        return @{ targets = $targets; warning = $warning; path = $path; hash = $stamp }
    }
    return @{ targets = @(); warning = $warning; path = ''; hash = '' }
}
