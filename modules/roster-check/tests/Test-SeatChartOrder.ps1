param([string]$FixtureDir)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false) } catch { }
$engine = (Get-Process -Id $PID).Path
$tool = Join-Path (Split-Path $PSScriptRoot) 'skills/staff-seat-chart/seat-chart.ps1'
. $tool
. (Join-Path $PSScriptRoot 'New-GroupFixtures.ps1')

$checks = 0
$roundName = '16차'
$privateText = '연령그룹|연령[12]|age_group|older_rows|PRIVATE-AGE-GROUP|RAW-AGE-SENTINEL|RAW-BIRTH-SENTINEL'

function Check($Condition, [string]$Label) {
    if (-not $Condition) { throw "자리 순서 시험 실패 ($Label)" }
    $script:checks++
}

function Run-Order($Work, $Operation, $Options = @{}, [string]$Expected = '') {
    # Windows PowerShell 5.1의 native -File 인자에서는 bool 문자열을 switch로 받지 못합니다.
    $forward = @{} + $Options
    $switchArgs = @()
    if ($forward.ContainsKey('ScheduleChecked')) {
        if ($forward.ScheduleChecked) { $switchArgs += '-ScheduleChecked' }
        $forward.Remove('ScheduleChecked')
    }
    $output = & $engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $tool -Action $Operation -WorkDir $Work -Round $roundName @forward @switchArgs
    $code = $LASTEXITCODE
    $json = $output -join "`n"
    $result = $json | ConvertFrom-Json
    if ($Expected) { Check ($code -eq 2 -and $result.code -ceq $Expected) "$Operation 차단 ($Expected, 응답 $($result.code))" }
    else { Check ($code -eq 0) "$Operation 실행 (응답 $($result.code), 줄 $($result.line))" }
    Check ($json -cnotmatch "$privateText|가상[0-9]|가상동명" -and $result.delivery -ceq 'not_sent') "$Operation 표준 출력"
    return $result
}

function New-OrderWork($Name, [string]$Edge = '', [string]$Order = 'gender_back_age_edge') {
    $work = Join-Path $tempRoot $Name
    $config = [ordered]@{ schema = 'staff-seat-chart-config/1'; order = $Order }
    if ($Edge) { $config.outer_edge = $Edge }
    Write-FakeText (Join-Path $work '기관설정/자리배치표_기준.json') (ConvertTo-StableJson $config) 'utf8'
    return $work
}

function New-OrderDraft($Work, $Manual, $Template) {
    $options = @{ Manual = $Manual; Template = $Template }
    $plan = Run-Order $Work Plan $options
    $options.ManualDigest = $plan.manual_digest
    return Run-Order $Work Draft $options
}

function Read-OrderReview($Work, $Candidate) {
    return (Read-JsonFile (Join-Path (Join-Path $Work $Candidate.folder) 'review.json') 'test_invalid').value
}

function Read-OrderLine($Chart, [int]$Line, [int]$Group) {
    return (@($Chart.slots | Where-Object { $_.line -eq $Line -and $_.owner -eq $Group } | Sort-Object column).row -join ',')
}

function Assert-PrivateOutputs($Work) {
    foreach ($file in (Get-ChildItem -LiteralPath (Join-Path $Work '결과') -File -Recurse)) {
        if ($file.Extension -in @('.pptx','.xlsx')) {
            $zip = Open-Zip $file.FullName
            try {
                foreach ($entry in $zip.Entries) {
                    $reader = [IO.StreamReader]::new($entry.Open())
                    try { if ($reader.ReadToEnd() -cmatch $privateText) { throw '압축 결과에 연령 자료가 있습니다.' } }
                    finally { $reader.Dispose() }
                }
            }
            finally { $zip.Dispose() }
            Check $true "$($file.Name) 연령 자료 가림"
        }
        else { Check ([IO.File]::ReadAllText($file.FullName) -cnotmatch $privateText) "$($file.Name) 연령 자료 가림" }
    }
    foreach ($event in (Get-ChildItem -LiteralPath (Join-Path $Work '.상태') -File -Recurse -Filter '*.json')) {
        Check ([IO.File]::ReadAllText($event.FullName) -cnotmatch $privateText) '상태 기록 연령 자료 가림'
    }
}

function Invoke-OrderEdits($Work, $Candidate, $Name, $Changes, $Expected = '') {
    $path = Join-Path (Split-Path (Join-Path $Work $Candidate.folder)) "요청/$Name.json"
    Write-FakeText $path (ConvertTo-StableJson @{ changes = @($Changes) }) 'utf8'
    return Run-Order $Work Revise @{ Version = $Candidate.version; Digest = $Candidate.digest; Request = $Name } $Expected
}

function Copy-OrderDeck($Work, $Candidate, $Name) {
    $path = Join-Path $Work "$Name.pptx"
    [IO.File]::Copy((Join-Path (Join-Path $Work $Candidate.folder) "$roundName 자리배치표.pptx"), $path)
    return $path
}

$tempBase = [IO.Path]::GetTempPath()
if ($env:OS -ne 'Windows_NT') { $tempBase = & realpath $tempBase }
$tempRoot = Join-Path $tempBase ('seat-order-' + [Guid]::NewGuid().ToString('N'))
try {
    $fixtures = & (Join-Path $PSScriptRoot 'New-SeatChartFixtures.ps1') -Destination (Join-Path $tempRoot 'fixtures')
    $template = Join-Path $fixtures 'template.pptx'
    $fixtureColumns = @('이름','성별','합반 조','과정 선택','연령 그룹','나이','생년월일')
    $genders = @('여','남','여','모름','남','여','') + @('여') * 7 + @('남') * 4 + @('여') + @('') * 5
    $fixtureGroups = @(1) * 7 + @(2) * 7 + @(3) * 5 + @(4) * 5
    $rows = @(for ($i = 0; $i -lt $fixtureGroups.Count; $i++) {
        $row = @{
            이름 = '가상{0:D2}' -f ($i + 1); 성별 = $genders[$i]; '합반 조' = $fixtureGroups[$i]
            '과정 선택' = '1과정'; '연령 그룹' = '연령1'; 나이 = 'RAW-AGE-SENTINEL'; 생년월일 = 'RAW-BIRTH-SENTINEL'
        }
        if ($i -in @(0,1)) { $row.이름 = '가상동명' }
        if ($i -in @(2,3,4,8,18)) { $row['연령 그룹'] = '연령2' }
        if ($i -ge 19) { $row['연령 그룹'] = 'PRIVATE-AGE-GROUP' }
        if ($i % 4 -eq 3) { $row['과정 선택'] = '2과정' }
        $row
    })
    $manual = Join-Path $tempRoot 'age.csv'
    Write-FakeCsv $manual $rows $fixtureColumns
    Check ($rows.Count -eq 24 -and [IO.File]::ReadAllLines($manual).Count -eq 25) '합성 입력 24명'
    $sourceHash = Get-SeatFileHash $manual
    $ownerMatrix = '1,1,1,2,2,2|1,1,1,2,2,2|3,3,1,2,4,4|3,3,3,4,4,4'
    $expected = @{
        wall = @('4,2,7','5,3,8','9,11,10','6')
        aisle = @('2,7,4','3,8,5','10,9,11','6')
        both = @('4,2,7','5,8,6','10,9,11','3')
    }
    $work = New-OrderWork 'wall'
    foreach ($edge in @('wall','aisle','both')) {
        $caseWork = $work
        if ($edge -cne 'wall') { $caseWork = New-OrderWork $edge $edge }
        $candidate = New-OrderDraft $caseWork $manual $template
        $review = Read-OrderReview $caseWork $candidate
        $chart = $review.charts[0]
        $owners = @($chart.slots | Group-Object line | ForEach-Object { $_.Group.owner -join ',' }) -join '|'
        Check ($chart.width -eq 6 -and $chart.height -eq 4 -and $owners -ceq $ownerMatrix -and
            ($chart.slots | Group-Object owner).Count -eq 4 -and $candidate.issues.Count -eq 0 -and $candidate.checks.combined_seats -eq 24) (
            "$edge 4×6과 7·7·5·5 조 모양 ($($chart.width)×$($chart.height), $owners, $($candidate.checks.combined_seats)석, $($candidate.issues.code -join ','))")
        Check ((Read-OrderLine $chart 1 1) -ceq $expected[$edge][0] -and (Read-OrderLine $chart 2 1) -ceq $expected[$edge][1] -and
            (Read-OrderLine $chart 3 1) -ceq $expected[$edge][3]) "$edge 행 우선, 연령 우선, 한 칸 행"
        Check ((Read-OrderLine $chart 1 2) -ceq $expected[$edge][2] -and (Read-OrderLine $chart 3 2) -ceq '15') "$edge 남자 0명인 오른쪽 조"
        $mixedBack = '20,19'
        if ($edge -ceq 'aisle') { $mixedBack = '19,20' }
        Check ((Read-OrderLine $chart 4 3) -ceq '16,17,18' -and (Read-OrderLine $chart 3 3) -ceq $mixedBack) "$edge 남자가 많은 조"
        Check ((Read-OrderLine $chart 3 4) -ceq '21,22' -and (Read-OrderLine $chart 4 4) -ceq '23,24,25') "$edge 모두 성별 모름"
        if ($edge -ceq 'wall') { $first = $candidate }
        if ($edge -ceq 'aisle') {
            $smallPin = Invoke-OrderEdits $caseWork $candidate 'small-hall-pin' @(
                @{ op = 'pin_edge'; section = '2과정'; person = @{ row = 5; group = 1 }; edge = 'both' }
            )
            Check ($smallPin.checks.fixed.Count -eq 1 -and $smallPin.checks.fixed[0].section -ceq '2과정' -and
                $smallPin.checks.fixed[0].row -eq 5) '독립 강의장의 끝자리 고정'
        }
    }
    Check ((Get-SeatFileHash $manual) -ceq $sourceHash) '원본 유지'

    $hall = Get-SeatHallGeometry @{ width = 5; offset = 1; columns = @(99,2,2,8,2,2) }
    $spanning = @(1..5 | ForEach-Object { New-SeatSlot 1 $_ 1 })
    Check ((@(Get-SeatRowEdges $spanning $hall wall).column -join ',') -ceq '1,5' -and
        (@(Get-SeatRowEdges $spanning $hall aisle).column -join ',') -ceq '3,4' -and
        (@(Get-SeatRowEdges $spanning $hall both).column -join ',') -ceq '3,1,5,4') '중앙에 걸친 줄과 중앙 칸'
    $uneven = Get-SeatHallGeometry @{ width = 4; offset = 0; columns = @(10,2,2,2) }
    Check ((Get-SeatRowEdges $spanning[1..2] $uneven wall).column -eq 3 -and (Get-SeatRowEdges $spanning[1..2] $uneven aisle).column -eq 2) '한쪽 폭이 큰 강의장'
    Check ((@(Get-SeatRowEdges @($spanning[2]) $hall both).column -join ',') -ceq '3') '한 칸 끝자리 중복 제거'

    $leftHall = Get-SeatHallGeometry @{ width = 6; offset = 0; columns = @(1,1,1,1,1,1) }
    foreach ($gender in @('여','남')) {
        $people = @(1..6 | ForEach-Object { [pscustomobject]@{ group = 1; row = $_; gender = $gender } })
        $older = @{ 4 = $true; 5 = $true; 6 = $true }
        foreach ($edge in @('wall','aisle','both')) {
            $slots = @(foreach ($line in 1..2) {
                foreach ($column in 1..3) { New-SeatSlot $line $column 1 (($line - 1) * 3 + $column) }
            })
            Set-SeatEdgeOrder $slots $people @{} $older $leftHall $edge
            $columns = @{ wall = @(1); aisle = @(3); both = @(1,3) }[$edge]
            $ends = @($slots | Where-Object { $_.column -in $columns -and $older.ContainsKey([int]$_.row) })
            $expectedCount = 2
            if ($edge -ceq 'both') { $expectedCount = 3 }
            Check ($ends.Count -eq $expectedCount -and @($ends.line | Select-Object -Unique).Count -eq 2 -and
                (($slots.row | Sort-Object) -join ',') -ceq '1,2,3,4,5,6') "$gender $edge 두 줄에 몰린 연령2를 가능한 끝까지 배치"
        }
    }

    # 경계 줄에서 연령2 여성을 앞줄과 맞바꾸고 남성 연령2를 받아 뒤도 채웁니다.
    $mixed = @(foreach ($gender in @('여','남','모름')) {
        foreach ($row in @{ '여' = (1..4); '남' = (5..8); '모름' = @(9) }[$gender]) {
            [pscustomobject]@{ group = 1; row = $row; gender = $gender }
        }
    })
    $older = @{ 4 = $true; 5 = $true; 6 = $true; 7 = $true }
    foreach ($edge in @('wall','aisle','both')) {
        $slots = @(foreach ($line in 1..3) {
            foreach ($column in 1..3) { New-SeatSlot $line $column 1 (($line - 1) * 3 + $column) }
        })
        Set-SeatEdgeOrder $slots $mixed @{} $older $leftHall $edge
        $rowsByLine = @(foreach ($line in 1..3) { ($slots | Where-Object line -eq $line).row -join ',' })
        $expectedMixed = @{
            wall = '4,1,2|5,3,9|6,7,8'
            aisle = '1,2,4|3,9,5|7,8,6'
            both = '4,1,2|5,3,9|6,8,7'
        }
        Check (($rowsByLine -join '|') -ceq $expectedMixed[$edge]) "$edge 경계 줄의 남녀 정원과 성별 모름 자리"
    }

    $unknown = @(1..6 | ForEach-Object { [pscustomobject]@{ group = 1; row = $_; gender = '모름' } })
    $slots = @(foreach ($line in 1..2) {
        foreach ($column in 1..3) { New-SeatSlot $line $column 1 (($line - 1) * 3 + $column) }
    })
    Set-SeatEdgeOrder $slots $unknown @{} @{ 6 = $true } $leftHall 'wall'
    Check (($slots.row -join ',') -ceq '1,2,3,6,4,5') '성별 모름은 원래 줄에 두고 끝자리 우선 뒤 명단 순서 유지'

    # 고정·보존 칸과 아직 남겨 둘 빈칸은 끝 판정에 쓰되 배치 가능한 칸에서 뺍니다.
    $fixedRows = @{ 1 = '1:1'; 3 = $true; 5 = $true }
    $slots = @(
        (New-SeatSlot 1 1 1 1 $true), (New-SeatSlot 1 2 1 2), (New-SeatSlot 1 3 1 3),
        (New-SeatSlot 2 1 1 0), (New-SeatSlot 2 2 1 4), (New-SeatSlot 2 3 1 5),
        (New-SeatSlot 3 1 1 6)
    )
    $people = @(1..6 | ForEach-Object { [pscustomobject]@{ group = 1; row = $_; gender = '여' } })
    Set-SeatEdgeOrder $slots $people $fixedRows @{ 4 = $true; 5 = $true } $leftHall 'both'
    Check (($slots.row -join ',') -ceq '1,2,3,0,6,5,4' -and $slots[0].fixed) '고정과 확정 자리와 보존할 빈칸을 빼고 가능한 끝을 채움'

    $noAge = Join-Path $tempRoot 'no-age.tsv'
    Write-FakeTsv $noAge $rows @($fixtureColumns | Where-Object { $_ -cne '연령 그룹' })
    $noAgeWork = New-OrderWork 'no-age'
    $noAgeDraft = New-OrderDraft $noAgeWork $noAge $template
    $noAgeChart = (Read-OrderReview $noAgeWork $noAgeDraft).charts[0]
    Check ((Read-OrderLine $noAgeChart 1 1) -ceq '2,4,7' -and (Read-OrderLine $noAgeChart 2 1) -ceq '5,6,8' -and
        (Read-OrderLine $noAgeChart 3 1) -ceq '3') '연령그룹 없이 성별로 행 선정'
    foreach ($oldOrder in @('alternate_gender','roster')) {
        $legacyWork = New-OrderWork $oldOrder '' $oldOrder
        $legacy = New-OrderDraft $legacyWork $manual $template
        $legacyChart = (Read-OrderReview $legacyWork $legacy).charts[0]
        Check ((Read-OrderLine $legacyChart 1 1) -ceq '2,3,4' -and
            (Read-OrderLine $legacyChart 2 1) -ceq $(if ($oldOrder -ceq 'roster') { '5,6,7' } else { '6,5,7' })) "$oldOrder 기존 순서"
    }

    $xlsx = Join-Path $tempRoot 'age.xlsx'
    Write-FakeXlsx $xlsx $rows $fixtureColumns
    $xlsxWork = New-OrderWork 'xlsx-age'
    $xlsxDraft = New-OrderDraft $xlsxWork $xlsx $template
    $xlsxChart = (Read-OrderReview $xlsxWork $xlsxDraft).charts[0]
    Check ((Read-OrderLine $xlsxChart 1 1) -ceq '4,2,7') '엑셀의 연령그룹과 생년월일·나이 칸'
    $formulaPath = Join-Path $tempRoot 'age-formula.xlsx'
    [IO.File]::Copy($xlsx, $formulaPath)
    $zip = [IO.Compression.ZipArchive]::new([IO.File]::Open($formulaPath, 'Open', 'ReadWrite'), 'Update')
    try {
        $part = 'xl/worksheets/sheet1.xml'
        $doc = Read-SeatXml $zip $part
        $xml = $doc.OuterXml.Replace('<c r="E4" t="inlineStr"><is><t>연령2</t></is></c>',
            '<c r="E4" t="str"><f>F4</f><v>연령2</v></c>').Replace('<c r="F4" t="inlineStr"><is><t>RAW-AGE-SENTINEL</t></is></c>',
            '<c r="F4" t="e"><v>RAW-AGE-SENTINEL</v></c>')
        Check ($xml -cmatch '<f>F4</f>' -and $xml -cmatch 'r="F4" t="e"') '합성 엑셀 수식과 오류 준비'
        $zip.GetEntry($part).Delete()
        Add-SeatZipEntry $zip $part (ConvertTo-TextBytes $xml)
    }
    finally { $zip.Dispose() }
    $formulaWork = New-OrderWork 'xlsx-formula'
    $formulaDraft = New-OrderDraft $formulaWork $formulaPath $template
    $formulaChart = (Read-OrderReview $formulaWork $formulaDraft).charts[0]
    Check ((Read-OrderLine $formulaChart 1 1) -ceq '2,4,7') '연령그룹 수식의 캐시와 나이 오류를 읽지 않음'
    $badConfig = New-OrderWork 'bad-edge' 'center'
    $null = Run-Order $badConfig Plan @{ Manual = $manual; Template = $template } 'config_invalid'
    $null = Run-Order $xlsxWork Plan @{ Manual = $xlsx; Template = $template; Columns = '분반=G' } 'sensitive_column'

    $edgeRequest = @{ op = 'pin_edge'; section = '1과정'; person = @{ row = 2; group = 1 } }
    $null = Invoke-OrderEdits $work $first 'full-edge' @($edgeRequest) 'edge_seat_unavailable'
    Check ((Run-Order $work Status).digest -ceq $first.digest) '빈 끝자리 없을 때 버전 보존'
    $fixed = Invoke-OrderEdits $work $first 'prior-pin' @(@{ op = 'pin'; person = @{ row = 6; group = 1 }; line = 3; column = 3 })
    $null = Run-Order $work Confirm @{ Version = $fixed.version; Digest = $fixed.digest; ScheduleChecked = $true }
    $survivors = @($rows[0..1] + $rows[3..23])
    Write-FakeCsv $manual $survivors $fixtureColumns
    $refresh = New-OrderDraft $work $manual $template
    $refreshed = Read-OrderReview $work $refresh
    Check ($refresh.changes.removed -eq 1 -and $refresh.changes.added -eq 0 -and
        (Read-OrderLine $refreshed.charts[0] 1 1) -ceq '0,2,6' -and
        @($refreshed.charts[0].slots | Where-Object { $_.row -eq 5 -and $_.fixed }).Count -eq 1) '확정 후 기존 자리와 고정을 보존하고 취소 칸을 비움'
    $edited = Copy-OrderDeck $work $refresh 'keep-empty'
    $adopt = Run-Order $work Adopt @{ Version = $refresh.version; Digest = $refresh.digest; Edited = $edited }
    $null = Invoke-OrderEdits $work $adopt 'no-aisle' @(
        @{ op = 'pin_edge'; section = '1과정'; person = @{ row = 2; group = 1 }; edge = 'aisle' }
    ) 'edge_seat_unavailable'
    $null = Invoke-OrderEdits $work $adopt 'prior-fixed-conflict' @(
        @{ op = 'pin'; person = @{ row = 2 }; line = 1; column = 2 }
        $edgeRequest
    ) 'edge_seat_unavailable'
    Check ((Run-Order $work Status).digest -ceq $adopt.digest) '고정 충돌 전 요청도 발행하지 않음'
    $pin = Invoke-OrderEdits $work $adopt 'move-to-wall' @($edgeRequest)
    $pinned = Read-OrderReview $work $pin
    Check (@($pin.checks.fixed | Where-Object { $_.row -eq 2 -and $_.line -eq 1 -and $_.column -eq 1 }).Count -eq 2 -and
        $pinned.edits[-1].op -ceq 'pin' -and $pinned.edits[-1].section -ceq '합반' -and $pinned.edits[-1].row -eq 2) '채택 후 동명이인 한 명을 공유 끝자리에 고정'
    $editedAgain = Copy-OrderDeck $work $pin 'keep-pin'
    $adoptAgain = Run-Order $work Adopt @{ Version = $pin.version; Digest = $pin.digest; Edited = $editedAgain }
    Check ($adoptAgain.issues.Count -eq 0 -and @($adoptAgain.checks.fixed | Where-Object row -eq 2).Count -eq 2) '손질본에서 고정 좌표 유지'
    $null = Run-Order $work Confirm @{ Version = $adoptAgain.version; Digest = $adoptAgain.digest; ScheduleChecked = $true }
    Write-FakeCsv $manual @($survivors + @(@{ 이름 = '가상25'; 성별 = '여'; '합반 조' = 1; '과정 선택' = '1과정'; '연령 그룹' = '연령2' })) $fixtureColumns
    $growth = New-OrderDraft $work $manual $template
    $grown = Read-OrderReview $work $growth
    Check ($growth.changes.added -eq 1 -and (Read-OrderLine $grown.charts[0] 1 1) -ceq '2,25,6' -and
        @($growth.checks.fixed | Where-Object { $_.row -eq 2 -and $_.column -eq 1 }).Count -eq 2) '인원 추가 뒤 빈 중간 자리 채움과 끝자리 고정 우선'
    $null = Run-Order $work Confirm @{ Version = $growth.version; Digest = $growth.digest; ScheduleChecked = $true }
    Assert-PrivateOutputs $work
    Assert-PrivateOutputs $xlsxWork
    Assert-PrivateOutputs $formulaWork

    if ($FixtureDir) {
        $suppliedWork = New-OrderWork 'supplied'
        $supplied = New-OrderDraft $suppliedWork (Join-Path $FixtureDir '손조배정-가상.xlsx') (Join-Path $FixtureDir '지난회차-가상.pptx')
        $suppliedChart = (Read-OrderReview $suppliedWork $supplied).charts[0]
        $owners = @($suppliedChart.slots | Group-Object line | ForEach-Object { $_.Group.owner -join ',' }) -join '|'
        Check ($supplied.checks.participants -eq 24 -and $supplied.checks.excluded_leaders -eq 4 -and $supplied.issues.Count -eq 0 -and
            $suppliedChart.width -eq 6 -and $suppliedChart.height -eq 4 -and $owners -ceq $ownerMatrix) '제공 F14b 합성 파일에서 새 순서와 4×6 조 모양'
    }
    "자리 순서와 끝자리 고정 시험 ${checks}건 통과"
}
finally {
    if ([IO.Directory]::Exists($tempRoot)) { [IO.Directory]::Delete($tempRoot, $true) }
}
