param([string]$ActualHeadersDir, [string]$FixtureDir)
$ErrorActionPreference = 'Stop'
$skills = Join-Path (Split-Path -Parent $PSScriptRoot) 'skills'
$seatTool = Join-Path $skills 'staff-seat-chart/seat-chart.ps1'
$groupTool = Join-Path $skills 'staff-group-assign/group-assign.ps1'
$engine = (Get-Process -Id $PID).Path
$actualHeaders = $ActualHeadersDir
$suppliedFixtures = $FixtureDir
. $seatTool
$checksRun = 0

function Assert-SeatTest([bool]$Condition, [string]$Label) {
    if (-not $Condition) { throw "자리표 시험 실패 ($Label)" }
    $script:checksRun++
}

function New-TestWork([string]$Name) {
    $path = Join-Path $tempRoot $Name
    $null = [IO.Directory]::CreateDirectory($path)
    return $path
}

function Save-TestText($Path, $Text) {
    [IO.File]::WriteAllText($Path, $Text, [Text.UTF8Encoding]::new($false))
}

function Save-TestJson($Path, $Value) { Save-TestText $Path (ConvertTo-StableJson $Value) }

function Run-SeatTest($Root, [string]$RoundName, [string]$Operation, $Arguments = @{}, [string]$Expected = '') {
    $inputArguments = @{ Action = $Operation; WorkDir = $Root; Round = $RoundName }
    foreach ($key in $Arguments.Keys) { $inputArguments[$key] = $Arguments[$key] }
    try { $result = Invoke-SeatChart $inputArguments }
    catch {
        if (-not $Expected -or (Get-GroupCode $_.Exception) -cne $Expected) { throw }
        $script:checksRun++
        return
    }
    finally {
        foreach ($stream in $script:Streams) { $stream.Dispose() }
        $script:Streams.Clear()
    }
    if ($Expected) { throw "자리표 시험에서 차단되지 않음 ($Operation, $Expected)" }
    return $result
}

function Get-TestApproval($Candidate) { return @{ Version = $Candidate.version; Digest = $Candidate.digest } }

function Read-TestCandidate($Root, $Candidate) {
    return (Read-JsonFile (Join-Path (Join-Path $Root $Candidate.folder) 'review.json') 'test_invalid').value
}

function Save-TestRequest($Root, $Candidate, $Name, $Data) {
    $roundPath = Split-Path -Parent (Join-Path $Root $Candidate.folder)
    $folder = [IO.Directory]::CreateDirectory((Join-Path $roundPath '요청'))
    Save-TestJson (Join-Path $folder.FullName "$Name.json") $Data
    $argsForTest = Get-TestApproval $Candidate
    $argsForTest.Request = $Name
    return $argsForTest
}

function Get-TestSeat($Review, [int]$Row, [string]$Section = '합반') {
    $chart = @($Review.charts | Where-Object key -ceq $Section)[0]
    return @($chart.slots | Where-Object row -eq $Row)[0]
}

function Change-TestDeck($Source, $Target, [scriptblock]$Edit, [string]$PartPattern = '^ppt/slides/slide[0-9]+\.xml$') {
    [IO.File]::Copy($Source, $Target, $false)
    $file = [IO.File]::Open($Target, 'Open', 'ReadWrite')
    $zip = [IO.Compression.ZipArchive]::new($file, 'Update', $false)
    try {
        foreach ($entry in @($zip.Entries | Where-Object FullName -match $PartPattern)) {
            $name = $entry.FullName
            $doc = Read-SeatXml $zip $name
            if (& $Edit $doc $name) {
                $entry.Delete()
                Add-SeatZipEntry $zip $name (Write-SeatXmlBytes $doc)
            }
        }
    }
    finally { $zip.Dispose() }
}

function Run-TestGroup($Arguments) {
    $output = & $engine -NoProfile -File $groupTool @Arguments
    $parsed = ($output -join "`n") | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0) { throw "조 배정 시험 차단 ($($parsed.code))" }
    return $parsed
}

$tempBase = [IO.Path]::GetTempPath()
if ($env:OS -ne 'Windows_NT') { $tempBase = & realpath $tempBase }
$tempRoot = [IO.Path]::GetFullPath((Join-Path $tempBase ('seat-chart-' + [Guid]::NewGuid().ToString('N'))))
$null = [IO.Directory]::CreateDirectory($tempRoot)
try {
    $fixtures = & (Join-Path $PSScriptRoot 'New-SeatChartFixtures.ps1') -Destination (Join-Path $tempRoot 'fixtures')
    $manualFile = Join-Path $fixtures 'manual.csv'
    $templateFile = Join-Path $fixtures 'template.pptx'
    $lectureFile = Join-Path $fixtures 'lecture.pptx'
    $roundName = '16차'
    $root = New-TestWork 'work'
    $manualOptions = @{ Template = $templateFile; Manual = $manualFile }
    $initialHashes = @{}
    foreach ($path in @($manualFile,$templateFile,$lectureFile)) { $initialHashes[$path] = Get-SeatFileHash $path }
    $planOutput = & $engine -NoProfile -File $seatTool -Action Plan -WorkDir $root -Round $roundName -Template $templateFile -Manual $manualFile
    $plan = ($planOutput -join "`n") | ConvertFrom-Json
    Assert-SeatTest ($LASTEXITCODE -eq 0 -and $plan.state -ceq 'planned' -and $plan.checks.participants -eq 24 -and $plan.checks.excluded_leaders -eq 1) 'CLI Plan, 반복 조장 열'
    Assert-SeatTest (@(Get-ChildItem -LiteralPath $root -Force).Count -eq 0 -and $plan.checks.schedule.time -ceq '금, 토 저녁, 일') 'Plan 무쓰기와 시간'
    Run-SeatTest $root $roundName Draft $manualOptions 'manual_not_confirmed'
    $manualOptions.ManualDigest = '0' * 64
    Run-SeatTest $root $roundName Draft $manualOptions 'manual_approval_changed'
    $manualOptions.ManualDigest = $plan.manual_digest
    $candidate = Run-SeatTest $root $roundName Draft $manualOptions
    $review = Read-TestCandidate $root $candidate
    Assert-SeatTest ($candidate.issues.Count -eq 0 -and $candidate.checks.combined_seats -eq 24 -and $candidate.checks.division_seats -eq 24) '자리 누락 없음'
    $combined = $review.charts[0]
    $expected = [IO.File]::ReadAllText((Join-Path $fixtures 'expected.json')) | ConvertFrom-Json
    $expectedColors = @('bg1','accent6','accent5','accent3','accent4')
    $pptx = Join-Path (Join-Path $root $candidate.folder) "$roundName 자리배치표.pptx"
    $zip = Open-Zip $pptx
    try {
        $deck = Read-SeatDeck $zip
        $colors = Read-SeatCells $deck.slides[1]
        foreach ($slot in $combined.slots) {
            $color = @($colors | Where-Object { $_.line -eq $slot.line -and $_.column -eq $slot.column })[0].color
            if ($expected[$slot.line - 1][$slot.column - 1] -ne $slot.owner -or $color -cne ('schemeClr:' + $expectedColors[$slot.owner])) {
                throw ('4×6 조와 테마색 기대값이 다름 (줄 {0}, 칸 {1}, 조 {2}, 기대 {3}, 색 {4})' -f $slot.line,$slot.column,$slot.owner,$expected[$slot.line - 1][$slot.column - 1],$color)
            }
        }
        $groupShapes = @($deck.slides | Where-Object kind -ceq 'table' | ForEach-Object { $_.groups.Count })
        Assert-SeatTest (($groupShapes -join ',') -ceq '0,4,0,0' -and $deck.slides.Count -eq 7) '합반 중복 장과 이름표 보존'
    }
    finally { $zip.Dispose() }
    Assert-SeatTest ($combined.height -eq 4 -and $combined.width -eq 6 -and $review.charts[2].width -eq 3) '4×6과 작은 강의장'
    foreach ($slot in @($review.charts[1].slots | Where-Object row)) {
        $here = Get-TestSeat $review $slot.row
        if ($slot.line -ne $here.line -or $slot.column -ne $here.column) { throw '같은 강의장 자리 불일치' }
    }
    $printBook = Join-Path (Join-Path $root $candidate.folder) '조별 참가자 명단.xlsx'
    $workbook = Open-Zip $printBook
    try {
        $sheet = Read-SeatXml $workbook 'xl/worksheets/sheet1.xml'
        $setup = $sheet.SelectSingleNode("//*[local-name()='pageSetup']")
        Assert-SeatTest ($setup.GetAttribute('paperSize') -ceq '8' -and $setup.GetAttribute('orientation') -ceq 'portrait') 'A3 세로'
    }
    finally { $workbook.Dispose() }
    Assert-SeatTest ((ConvertTo-StableJson $candidate) -notmatch '가상\d|EXCLUDED-' -and (ConvertTo-StableJson $review) -notmatch 'EXCLUDED-' -and $candidate.checks.routing_warning) 'AI 출력 가림과 알림 안내'
    Run-SeatTest $root $roundName CompareLecture @{ Lecture = $lectureFile } 'no_confirmation'
    $approve = Get-TestApproval $candidate
    Run-SeatTest $root $roundName Confirm $approve 'schedule_check_needed'
    $pinSeat = Get-TestSeat $review 2
    $edit = Save-TestRequest $root $candidate 'pin' @{
        changes = @(@{ op = 'pin'; person = @{ row = 2; group = 1 }; line = $pinSeat.line; column = $pinSeat.column; reason = 'DO-NOT-STORE' })
        schedule = @{ time = '토 오후' }
    }
    $second = Run-SeatTest $root $roundName Revise $edit
    $secondReview = Read-TestCandidate $root $second
    Assert-SeatTest ($second.checks.fixed.Count -ge 1 -and $second.checks.schedule.time -ceq '토 오후' -and
        (ConvertTo-StableJson $secondReview) -notmatch 'DO-NOT-STORE') '시간 수정과 사유 없는 고정'
    $edit = Save-TestRequest $root $second 'swap' @{ changes = @(@{ op = 'swap'; a = @{ row = 3 }; b = @{ row = 4 } }) }
    $third = Run-SeatTest $root $roundName Revise $edit
    $thirdReview = Read-TestCandidate $root $third
    Assert-SeatTest ($third.version -ceq 'v003' -and $thirdReview.edits.Count -eq 3 -and (Get-TestSeat $thirdReview 2).fixed -and
        (Get-TestSeat $thirdReview 3).column -eq (Get-TestSeat $secondReview 4).column -and
        (Get-TestSeat $thirdReview 3).line -eq (Get-TestSeat $secondReview 4).line) '누적 맞교환'
    $approve.ScheduleChecked = $true
    Run-SeatTest $root $roundName Confirm $approve 'review_not_current'
    $approve = Get-TestApproval $third
    $approve.Digest = 'A' * 64
    $approve.ScheduleChecked = $true
    Run-SeatTest $root $roundName Confirm $approve 'review_not_current'
    $approve = Get-TestApproval $third
    $approve.ScheduleChecked = $true
    $confirmed = Run-SeatTest $root $roundName Confirm $approve
    Assert-SeatTest ($confirmed.state -ceq 'confirmed' -and $confirmed.notice_target_count -eq 0) '확정과 알림 후보'
    $compared = Run-SeatTest $root $roundName CompareLecture @{ Lecture = $lectureFile }
    Assert-SeatTest ($compared.slides.Count -eq 4 -and $compared.slides[1].hidden -and $compared.replacements[1].seat_slide -eq 3 -and
        $compared.slides[0].result -ceq '지난 회차 명단' -and (ConvertTo-StableJson $compared) -notmatch '옛자리|가상\d') '강의 장 번호, 숨김, 지난 회차'
    $activePptx = Join-Path (Join-Path $root $third.folder) "$roundName 자리배치표.pptx"
    $same = Run-SeatTest $root $roundName CompareLecture @{ Lecture = $activePptx }
    Assert-SeatTest (@($same.slides | Where-Object result -cne '같음').Count -eq 0) '확정본 자체 대조'
    $unlabelledLecture = Join-Path $tempRoot 'lecture-division-time.pptx'
    Change-TestDeck $activePptx $unlabelledLecture {
        param($Doc,$Part)
        if ($Part -cnotlike '*/slide5.xml') { return $false }
        $Doc.SelectSingleNode("//*[local-name()='t' and text()='분반(1과정)']").InnerText = '분반 안내'
        return $true
    }
    $unlabelledHash = Get-SeatFileHash $unlabelledLecture
    $compare = Run-SeatTest $root $roundName CompareLecture @{ Lecture = $unlabelledLecture }
    $page = @($compare.slides | Where-Object slide -eq 5)[0]
    Assert-SeatTest ($page.section -ceq '1과정' -and $page.result -ceq '같음' -and
        (Get-SeatFileHash $unlabelledLecture) -ceq $unlabelledHash) '합반 시간만 남아 있는 분반의 명단 대조와 원본 보존'
    $conflictingLecture = Join-Path $tempRoot 'lecture-conflicting-labels.pptx'
    Change-TestDeck $activePptx $conflictingLecture {
        param($Doc,$Part)
        if ($Part -clike '*/slide5.xml') { $oldText = '분반(1과정)' }
        elseif ($Part -clike '*/slide7.xml') { $oldText = '가상 안내 문구' }
        else { return $false }
        $Doc.SelectSingleNode("//*[local-name()='t' and text()='$oldText']").InnerText = '합반'
        return $true
    }
    $compare = Run-SeatTest $root $roundName CompareLecture @{ Lecture = $conflictingLecture }
    $conflicts = @($compare.slides | Where-Object { $_.slide -in @(5,7) })
    Assert-SeatTest ($conflicts.Count -eq 2 -and $conflicts[0].matching_section -ceq '1과정' -and
        @($conflicts | Where-Object { $_.result -ceq '확인 필요(반)' -and -not $_.replacement_slide }).Count -eq 2) '명시 합반 및 혼합 이름표 충돌'
    $editedPptx = Join-Path $tempRoot 'edited.pptx'
    Change-TestDeck $activePptx $editedPptx {
        param($Doc,$Part)
        $text = $Doc.SelectSingleNode("//*[local-name()='t' and (text()='16차 나들이' or text()='가상 안내 문구')]")
        if (-not $text) { return $false }
        $text.InnerText = $text.InnerText + ' 손질'
        $title = $Doc.SelectSingleNode("//*[local-name()='t' and text()='합반 자리배치표']")
        if ($title) { $title.InnerText = '모두 앉는 곳' }
        return $true
    }
    $brokenPptx = Join-Path $tempRoot 'merged.pptx'
    Change-TestDeck $editedPptx $brokenPptx {
        param($Doc,$Part)
        $cell = $Doc.SelectSingleNode("//*[local-name()='tc']")
        if (-not $cell) { return $false }
        $cell.SetAttribute('gridSpan','2')
        return $true
    }
    $adopt = Get-TestApproval $third
    $adopt.Edited = $brokenPptx
    Run-SeatTest $root $roundName Adopt $adopt 'table_unreadable'
    $adopt.Edited = $editedPptx
    $adoptDigest = Get-SeatFileHash $editedPptx
    $adopted = Run-SeatTest $root $roundName Adopt $adopt
    Assert-SeatTest ($adopted.issues.Count -eq 0 -and $adopted.version -ceq 'v004') '직원 수정본 받아들이기'
    $edit = Save-TestRequest $root $adopted 'time2' @{ schedule = @{ time = '일 오전' } }
    $editedAgain = Run-SeatTest $root $roundName Revise $edit
    $edit = Save-TestRequest $root $editedAgain 'swap2' @{ changes = @(@{ op = 'swap'; a = @{ row = 3 }; b = @{ row = 4 } }) }
    $editedAgain = Run-SeatTest $root $roundName Revise $edit
    $zip = Open-Zip (Join-Path (Join-Path $root $editedAgain.folder) "$roundName 자리배치표.pptx")
    try {
        $deck = Read-SeatDeck $zip
        Assert-SeatTest ('16차 나들이 손질' -cin $deck.slides[0].shapes.text -and '모두 앉는 곳' -cin $deck.slides[0].shapes.text -and '가상 안내 문구 손질' -cin $deck.slides[1].shapes.text -and
            '합반(일 오전)' -cin $deck.slides[1].times) '손질한 제목, 글상자, 시간 수정 누적'
    }
    finally { $zip.Dispose() }
    $approve = Get-TestApproval $editedAgain
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $root $roundName Confirm $approve
    $previous = Read-TestCandidate $root $editedAgain
    $changedFile = Join-Path $tempRoot 'changed.csv'
    $contents = [IO.File]::ReadAllText($manualFile)
    $contents = [regex]::Replace($contents, '(?m)^가상03,[^\r\n]+\r?\n', '')
    Save-TestText $changedFile $contents
    $nextArgs = @{ Manual = $changedFile; ManualDigest = Get-SeatFileHash $changedFile }
    $next = Run-SeatTest $root $roundName Draft $nextArgs
    $updated = Read-TestCandidate $root $next
    $pinNew = Get-TestSeat $updated 2
    Assert-SeatTest ($next.changes.removed -eq 1 -and $pinNew.fixed -and $pinNew.line -eq $pinSeat.line -and $pinNew.column -eq $pinSeat.column -and
        @($updated.charts[0].slots | Where-Object { -not $_.row }).Count -eq 1 -and $next.reprint_slides.Count -gt 0) '확정 뒤 행 밀림, 빈자리, 고정과 재인쇄'
    foreach ($person in $updated.people) {
        $oldId = @($previous.people | Where-Object name -ceq $person.name)[0].row
        $before = Get-TestSeat $previous $oldId
        $after = Get-TestSeat $updated $person.row
        if ($before.line -ne $after.line -or $before.column -ne $after.column) { throw '확정 뒤 남은 사람이 이동함' }
    }
    $null = Run-SeatTest $root $roundName Cancel (Get-TestApproval $next)
    $afterCancel = Run-SeatTest $root $roundName Status
    Assert-SeatTest ($afterCancel.state -ceq 'cancelled' -and $afterCancel.confirmed.version -ceq $editedAgain.version -and
        [IO.Directory]::Exists((Join-Path $root $next.folder))) '취소 뒤 이전 확정과 후보 보존'
    Assert-SeatTest ((Get-SeatFileHash $editedPptx) -ceq $adoptDigest) '직원 수정본 해시 보존'

    $compact = New-TestWork 'compact'
    $cfgDir = [IO.Directory]::CreateDirectory((Join-Path $compact '기관설정')).FullName
    $cfg = @{ schema = 'staff-seat-chart-config/1'; order = 'roster'; final_file = 'adopt_required'; print_roster = $false }
    Save-TestJson (Join-Path $cfgDir '자리배치표_기준.json') $cfg
    $literalRouting = @'
## 업무: 모의 행사
## 알릴 곳
| 알릴 곳 | 종류 |
| --- | --- |
| 모의 인쇄 담당 | 사람 |
## 변경 종류별 알릴 곳
| 변경 | 알릴 곳(차례대로) |
| --- | --- |
| 조 배정 확정 | 모의 인쇄 담당 |
| 앞자리표 확정 | 모의 인쇄 담당 |
| 자리표 확정 | 모의 인쇄 담당 |
'@
    Save-TestText (Join-Path $cfgDir '연쇄순서.md') $literalRouting
    $compactDraft = Run-SeatTest $compact $roundName Draft $manualOptions
    $compactReview = Read-TestCandidate $compact $compactDraft
    Assert-SeatTest (-not $compactDraft.checks.routing_warning -and -not $compactDraft.checks.print_roster -and
        (Get-TestSeat $compactReview 2).line -eq 1 -and (Get-TestSeat $compactReview 2).column -eq 1) '기관 설정과 정확한 알림 줄'
    $approve = Get-TestApproval $compactDraft
    $approve.ScheduleChecked = $true
    Run-SeatTest $compact $roundName Confirm $approve 'adopt_required'
    Save-TestText $changedFile ($contents + '가상추가가나,여,2,가상조장,2과정,EXCLUDED-NOTE,EXCLUDED-ORDER' + "`n")
    $compactMutable = Join-Path $tempRoot 'manual-mutable.csv'
    [IO.File]::Copy($manualFile,$compactMutable)
    $routePath = Join-Path $cfgDir '연쇄순서.md'
    $variedRouting = $literalRouting.Replace('## 업무: 모의 행사', "   ##`t업무: 모의 행사 ##`t")
    $variedRouting = $variedRouting.Replace('## 변경 종류별 알릴 곳', "  ###`t변경 종류별 알릴 곳 ##`t")
    $seatRouteSettings = @{ routing_work = '모의 행사'; routing_change = '자리표 확정' }
    $otherRouting = $variedRouting.Replace('업무: 모의 행사', '업무: 다른 모의 행사')
    $routeCases = @(
        @{ body = $variedRouting; valid = $true }
        @{ body = "$variedRouting`n`n$otherRouting"; valid = $true }
        @{ body = "$variedRouting`n`n<div hidden>`n$literalRouting`n</div>"; valid = $true }
        @{ body = "$variedRouting`n`n" + ($literalRouting -replace '(?m)^', '> '); valid = $true }
        @{ body = "$literalRouting`n`n$variedRouting"; valid = $false }
        @{ body = "$literalRouting`n`n  ###`t변경 종류별 알릴 곳 ##"; valid = $false }
        @{ body = "$literalRouting`n`n ####`t변경 종류별 알릴 곳 ##"; valid = $false }
    )
    foreach ($case in $routeCases) {
        Save-TestText $routePath $case.body
        $route = Read-SeatRouting $compact $seatRouteSettings
        if ($case.valid) {
            Assert-SeatTest (-not $route.warning -and $route.targets.Count -eq 1 -and
                $route.targets[0] -ceq '모의 인쇄 담당') '자리표 제목 변형과 별도 업무·숨은 예시의 구별'
        } else {
            Assert-SeatTest ($route.warning -and $route.targets.Count -eq 0) '자리표 업무·표 중복과 표 수준 오류는 확인 필요'
        }
    }
    $ambiguousRouting = @'
## 업무: 모의 행사
## 알릴 곳
| 알릴 곳 | 종류 |
| --- | --- |
| 모의 인쇄 담당 | 사람 |
## 변경 종류별 알릴 곳
| 변경 | 알릴 곳 | 알릴 곳(차례대로) |
| --- | --- | --- |
| 조 배정 확정 | | |
| 자리표 확정 | 모의 인쇄 담당 | |
'@
    $targetRow = '| 자리표 확정 | 모의 인쇄 담당 |'
    $blankRouting = $literalRouting.Replace($targetRow, '| 자리표 확정 | |')
    $semanticRoutes = @(
        @{ body = $literalRouting; warn = $false; count = 1 }
        @{ body = $blankRouting; warn = $false; count = 0 }
        @{ body = $ambiguousRouting; warn = $true; count = 0 }
        @{ body = $literalRouting.Replace('알릴 곳(차례대로)', '알릴 곳').Replace('| 알릴 곳 | 종류 |', '| 받는 곳 | 종류 |'); warn = $false; count = 1 }
        @{ body = $literalRouting.Replace($targetRow, '| 자리표 확정 | ,→ |'); warn = $true; count = 0 }
        @{ body = $literalRouting.Replace($targetRow, '| 자리표 확정 | 모의 인쇄 담당, |'); warn = $true; count = 0 }
        @{ body = "$literalRouting`n| 조 배정 확정 | |"; warn = $true; count = 0 }
        @{ body = "$literalRouting`n| | 모의 인쇄 담당 |"; warn = $true; count = 0 }
        @{ body = ($blankRouting -replace '(?ms)^## 알릴 곳\r?\n.*?(?=^## 변경 종류별 알릴 곳)', ''); warn = $false; count = 0 }
    )
    for ($caseIndex = 0; $caseIndex -lt $semanticRoutes.Count; $caseIndex++) {
        $case = $semanticRoutes[$caseIndex]
        $semanticWork = New-TestWork "seat-route-$caseIndex"
        $semanticCfg = [IO.Directory]::CreateDirectory((Join-Path $semanticWork '기관설정')).FullName
        Save-TestJson (Join-Path $semanticCfg '자리배치표_기준.json') @{ schema = 'staff-seat-chart-config/1'; order = 'roster'; print_roster = $false; routing_work = '모의 행사' }
        Save-TestText (Join-Path $semanticCfg '연쇄순서.md') $case.body
        $route = Read-SeatRouting $semanticWork $seatRouteSettings
        Assert-SeatTest (([bool]$route.warning -eq $case.warn) -and $route.targets.Count -eq $case.count) "자리표 알림 열과 행 해석 $caseIndex"
        $routeDraft = Run-SeatTest $semanticWork $roundName Draft $manualOptions
        Assert-SeatTest ([bool]$routeDraft.checks.routing_warning -eq $case.warn) "자리표 검토 안내 $caseIndex"
        $routeApproval = Get-TestApproval $routeDraft
        $routeApproval.ScheduleChecked = $true
        $routeConfirm = Run-SeatTest $semanticWork $roundName Confirm $routeApproval
        $routeNotice = Join-Path $semanticWork $routeConfirm.notice_draft
        $routeText = [IO.File]::ReadAllText($routeNotice)
        $routeReceipt = (Read-JsonFile (Join-Path (Split-Path -Parent $routeNotice) 'confirmation.json') 'test_invalid').value
        $routeStatus = Run-SeatTest $semanticWork $roundName Status
        Assert-SeatTest ($routeConfirm.notice_target_count -eq $case.count -and $routeStatus.state -ceq 'confirmed' -and
            $routeReceipt.notice_sha256 -ceq (Get-SeatFileHash $routeNotice) -and
            ([bool]($routeText -cmatch '알릴 곳 확인 필요') -eq $case.warn) -and
            ([bool]($routeText -cmatch '모의 인쇄 담당께') -eq ($case.count -eq 1))) "자리표 확정 알림과 해시 $caseIndex"
    }
    $compact2 = New-TestWork 'compact2'
    $v1 = Run-SeatTest $compact2 $roundName Draft @{ Template = $templateFile; Manual = $compactMutable; ManualDigest = Get-SeatFileHash $compactMutable }
    Save-TestText $compactMutable $contents
    Assert-SeatTest ((Run-SeatTest $compact2 $roundName Status).basis -ceq 'changed') '미확정 기준 변경 감지'
    $approve = Get-TestApproval $v1
    $approve.ScheduleChecked = $true
    Run-SeatTest $compact2 $roundName Confirm $approve 'basis_changed'
    $v2 = Run-SeatTest $compact2 $roundName Draft @{ Manual = $compactMutable; ManualDigest = Get-SeatFileHash $compactMutable }
    $v2Review = Read-TestCandidate $compact2 $v2
    Assert-SeatTest (@($v2Review.charts[0].slots | Where-Object { -not $_.row }).Count -eq 0 -and $v2.checks.participants -eq 23) '첫 확정 전 빈칸 다시 채움'

    $custom = New-TestWork 'combined'
    $only = Run-SeatTest $custom $roundName Draft @{ Template = (Join-Path $fixtures 'headings.pptx'); Profile = 'combined'
        Manual = $manualFile; ManualDigest = $manualOptions.ManualDigest }
    Assert-SeatTest ($only.checks.division_seats -eq 0 -and $only.print_slides.Count -eq 1) '합반만'
    $prod = Join-Path (Join-Path $custom $only.folder) "$roundName 자리배치표.pptx"
    $zip = Open-Zip $prod
    try {
        $deck = Read-SeatDeck $zip
        $table = $deck.slides[1].table
        Assert-SeatTest ($deck.slides.Count -eq 3 -and $table.offset -eq 1 -and
            (Get-SeatText $table.cells[0][0] $deck.slides[1].ns) -ceq '1열' -and
            (Get-SeatText $table.cells[1][0] $deck.slides[1].ns) -ceq '') '머리글과 옛 분반 장 제거'
    }
    finally { $zip.Dispose() }

    $badFile = Join-Path $tempRoot 'bad.csv'
    Save-TestText $badFile ($contents.Replace('2과정,EXCLUDED','구별안됨,EXCLUDED'))
    Run-SeatTest (New-TestWork 'bad-value') $roundName Plan @{ Template = $templateFile; Manual = $badFile } 'division_invalid'
    $unsexed = Join-Path $tempRoot 'no-gender.csv'
    Save-TestText $unsexed ($contents -replace '(?m),성별,|,(남|여|모름),', ',')
    $plan = Run-SeatTest (New-TestWork 'no-gender') $roundName Plan @{ Template = $templateFile; Manual = $unsexed }
    Assert-SeatTest (-not $plan.checks.gender_available) '성별 칸 없음'
    foreach ($file in $initialHashes.Keys) { Assert-SeatTest ((Get-SeatFileHash $file) -ceq $initialHashes[$file]) '원본 해시 유지' }

    $hallRoot = New-TestWork 'hall-change'
    $hallTemplate = Join-Path $fixtures 'hall-widths.pptx'
    $hallTemplateHash = Get-SeatFileHash $hallTemplate
    $hallDraft = Run-SeatTest $hallRoot $roundName Draft @{
        Template = $hallTemplate; Manual = $manualFile; ManualDigest = $initialHashes[$manualFile]
    }
    $hallBefore = Read-TestCandidate $hallRoot $hallDraft
    $smallSlots = @($hallBefore.charts[2].slots | Where-Object row)
    $smallPin = @($smallSlots | Where-Object {
        $before = Get-TestSeat $hallBefore $_.row
        $_.line -ne $before.line -or $_.column -ne $before.column
    })[0]
    Assert-SeatTest ([bool]$smallPin) '합반 좌표와 다른 분반 자리 재현'
    $edit = Save-TestRequest $hallRoot $hallDraft 'pin-small' @{ changes = @(@{
        op = 'pin'; section = '2과정'; person = @{ row = $smallPin.row }; line = $smallPin.line; column = $smallPin.column
    }) }
    $hallPinned = Run-SeatTest $hallRoot $roundName Revise $edit
    $approve = Get-TestApproval $hallPinned
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $hallRoot $roundName Confirm $approve
    $pinnedFile = Join-Path (Join-Path $hallRoot $hallPinned.folder) "$roundName 자리배치표.pptx"
    $pinnedHash = Get-SeatFileHash $pinnedFile
    $hallEdited = Join-Path $tempRoot 'hall-edited.pptx'
    Change-TestDeck $pinnedFile $hallEdited {
        param($Doc,$Part)
        if ($Part -cnotlike '*/slide2.xml') { return $false }
        $note = $Doc.SelectSingleNode("//*[local-name()='t' and text()='가상 안내 문구']")
        $note.InnerText = '가상 안내 손질'
        $shape = $note.SelectSingleNode("./ancestor::*[local-name()='sp']")
        $shape.SelectSingleNode(".//*[local-name()='off']").SetAttribute('x','880000')
        return $true
    }
    $hallEditedHash = Get-SeatFileHash $hallEdited
    $adopt = Get-TestApproval $hallPinned
    $adopt.Edited = $hallEdited
    $hallAdopted = Run-SeatTest $hallRoot $roundName Adopt $adopt
    $edit = Save-TestRequest $hallRoot $hallAdopted 'combine-small' @{ schedule = @{ hall = '작은 강의장' } }
    $hallMoved = Run-SeatTest $hallRoot $roundName Revise $edit
    $edit = Save-TestRequest $hallRoot $hallMoved 'small-time' @{ schedule = @{ time = '일 오전' } }
    $hallMoved = Run-SeatTest $hallRoot $roundName Revise $edit
    $movedReview = Read-TestCandidate $hallRoot $hallMoved
    Assert-SeatTest (($movedReview.charts.width -join ',') -ceq '3,6,3' -and -not $hallMoved.issues.Count) '합반 이동 시 두 강의장 자리 폭'
    foreach ($section in @('합반','2과정')) {
        $pin = Get-TestSeat $movedReview $smallPin.row $section
        Assert-SeatTest ($pin.fixed -and $pin.line -eq $smallPin.line -and $pin.column -eq $smallPin.column) '같은 강의장으로 전환해도 고정 위치 유지'
    }
    foreach ($chart in $hallBefore.charts[1..2]) {
        foreach ($slot in @($chart.slots | Where-Object row)) {
            $retained = Get-TestSeat $movedReview $slot.row $chart.key
            if ($retained.line -ne $slot.line -or $retained.column -ne $slot.column) { throw '같은 강의장 분반의 불필요한 이동' }
        }
    }
    $zip = Open-Zip (Join-Path (Join-Path $hallRoot $hallMoved.folder) "$roundName 자리배치표.pptx")
    try {
        $deck = Read-SeatDeck $zip
        $smallTable = $deck.slides[1].table
        Assert-SeatTest (($smallTable.columns -join ',') -ceq '1100000,1100000,1100000' -and
            $smallTable.frame.LastChild.GetAttribute('cx') -ceq '3300000') 'PPTX에 작은 강의장 칸과 실제 가로 폭 적용'
        $note = @($deck.slides[1].shapes | Where-Object text -ceq '가상 안내 손질')[0]
        Assert-SeatTest ($note.node.SelectSingleNode(".//*[local-name()='off']").GetAttribute('x') -ceq '880000' -and
            (Get-SeatFileHash $hallEdited) -ceq $hallEditedHash) '강의장과 시간 수정 뒤 직원 손질 및 원본 보존'
    }
    finally { $zip.Dispose() }
    $approve = Get-TestApproval $hallMoved
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $hallRoot $roundName Confirm $approve
    $returnHall = Save-TestRequest $hallRoot $hallMoved 'combine-large' @{ schedule = @{ hall = '큰 강의장' } }
    Run-SeatTest $hallRoot $roundName Revise $returnHall 'fixed_seat_changed'
    Run-SeatTest $hallRoot $roundName Confirm $approve 'review_not_current'
    $status = Run-SeatTest $hallRoot $roundName Status
    Assert-SeatTest ($status.confirmed_current -and $status.version -ceq $hallMoved.version -and
        $status.checks.fixed.Count -eq 2 -and (Get-SeatFileHash $pinnedFile) -ceq $pinnedHash) '전환 차단 후 확정과 앞 버전 보존'
    $returnHall = Save-TestRequest $hallRoot $hallMoved 'release-small' @{
        release_fixed = @(@{ section = '2과정'; row = $smallPin.row })
    }
    $returnHall.Schedule = Join-Path $tempRoot 'return-hall.json'
    Save-TestJson $returnHall.Schedule @{ hall = '큰 강의장' }
    $hallReturned = Run-SeatTest $hallRoot $roundName Draft $returnHall
    $returnedReview = Read-TestCandidate $hallRoot $hallReturned
    $returnedSeat = Get-TestSeat $returnedReview $smallPin.row '2과정'
    Assert-SeatTest (-not $hallReturned.checks.fixed.Count -and -not $returnedReview.charts[2].keep_seats -and
        ($returnedReview.charts.width -join ',') -ceq '6,6,3' -and $returnedSeat.line -eq $smallPin.line -and
        $returnedSeat.column -eq $smallPin.column) '명시 해제 후 독립 분반 전환과 자리 최소 변경'
    $approve = Get-TestApproval $hallReturned
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $hallRoot $roundName Confirm $approve
    Assert-SeatTest ((Get-SeatFileHash $hallTemplate) -ceq $hallTemplateHash -and
        (Get-SeatFileHash $manualFile) -ceq $initialHashes[$manualFile] -and
        (Get-SeatFileHash $pinnedFile) -ceq $pinnedHash) '강의장 전환 뒤 입력과 이전 확정판 해시 보존'

    $collisionRoot = New-TestWork 'colliding-pins'
    $collisionSchedule = Join-Path $tempRoot 'colliding-halls.json'
    Save-TestJson $collisionSchedule @{ divisions = @(
        @{ course = '1과정'; hall = '작은 강의장' }, @{ course = '2과정'; hall = '작은 강의장' }
    ) }
    $collision = Run-SeatTest $collisionRoot $roundName Draft @{
        Template = $hallTemplate; Manual = $manualFile; ManualDigest = $initialHashes[$manualFile]; Schedule = $collisionSchedule
    }
    $collisionReview = Read-TestCandidate $collisionRoot $collision
    $first = @($collisionReview.charts[1].slots | Where-Object row)
    $second = @($collisionReview.charts[2].slots | Where-Object row)
    $pins = @(foreach ($left in $first) {
        $right = @($second | Where-Object { $_.line -eq $left.line -and $_.column -eq $left.column })[0]
        if ($right) {
            @{ op = 'pin'; section = '1과정'; person = @{ row = $left.row }; line = $left.line; column = $left.column }
            @{ op = 'pin'; section = '2과정'; person = @{ row = $right.row }; line = $right.line; column = $right.column }
            break
        }
    })
    Assert-SeatTest ($pins.Count -eq 2) '같은 칸을 쓰는 독립 분반 재현'
    $edit = Save-TestRequest $collisionRoot $collision 'pin-both' @{ changes = $pins }
    $collision = Run-SeatTest $collisionRoot $roundName Revise $edit
    $approve = Get-TestApproval $collision
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $collisionRoot $roundName Confirm $approve
    $edit = Save-TestRequest $collisionRoot $collision 'collide' @{ schedule = @{ hall = '작은 강의장' } }
    Run-SeatTest $collisionRoot $roundName Revise $edit 'fixed_seat_changed'

    $sharedRoot = New-TestWork 'shared-division-pin'
    $sharedSchedule = Join-Path $tempRoot 'shared-hall.json'
    Save-TestJson $sharedSchedule @{ divisions = @(
        @{ course = '1과정'; hall = '큰 강의장' }, @{ course = '2과정'; hall = '큰 강의장' }
    ) }
    $shared = Run-SeatTest $sharedRoot $roundName Draft @{
        Template = $hallTemplate; Manual = $manualFile; ManualDigest = $initialHashes[$manualFile]; Schedule = $sharedSchedule
    }
    $sharedSeat = Get-TestSeat (Read-TestCandidate $sharedRoot $shared) 2
    $edit = Save-TestRequest $sharedRoot $shared 'pin-shared' @{ changes = @(@{
        op = 'pin'; section = '합반'; person = @{ row = 2 }; line = $sharedSeat.line; column = $sharedSeat.column
    }) }
    $shared = Run-SeatTest $sharedRoot $roundName Revise $edit
    $approve = Get-TestApproval $shared
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $sharedRoot $roundName Confirm $approve
    $oldChart = Join-Path (Join-Path $sharedRoot $shared.folder) "$roundName 자리배치표.pptx"
    $oldReceipt = Join-Path $sharedRoot "결과/자리배치표/$roundName/확정/$($shared.version)/confirmation.json"
    $oldChartHash = Get-SeatFileHash $oldChart
    $oldReceiptHash = Get-SeatFileHash $oldReceipt
    Assert-SeatTest ((Get-TestSeat (Read-TestCandidate $sharedRoot $shared) 2 '1과정').fixed) '이전 분반에 합반 고정 반영'
    $movedDivision = Join-Path $tempRoot 'moved-division.csv'
    Save-TestText $movedDivision ($contents.Replace('가상01,남,1,가상조장,1과정', '가상01,남,1,가상조장,2과정'))
    $plan = Run-SeatTest $sharedRoot $roundName Plan @{ Manual = $movedDivision }
    $movedOptions = @{ Manual = $movedDivision; ManualDigest = $plan.manual_digest }
    $movedOptions.Schedule = Join-Path $tempRoot 'moved-division-hall.json'
    Save-TestJson $movedOptions.Schedule @{ divisions = @(
        @{ course = '1과정'; hall = '큰 강의장' }, @{ course = '2과정'; hall = '작은 강의장' }
    ) }
    Run-SeatTest $sharedRoot $roundName Draft $movedOptions 'fixed_seat_changed'
    $removedPin = Join-Path $tempRoot 'removed-pin.csv'
    Save-TestText $removedPin ([regex]::Replace($contents, '(?m)^가상01,[^\r\n]+\r?\n', ''))
    Run-SeatTest $sharedRoot $roundName Draft @{ Manual = $removedPin; ManualDigest = Get-SeatFileHash $removedPin } 'fixed_seat_changed'
    $movedOptions.Remove('Schedule')
    $sharedMoved = Run-SeatTest $sharedRoot $roundName Draft $movedOptions
    $sharedReview = Read-TestCandidate $sharedRoot $sharedMoved
    foreach ($section in @('합반','2과정')) {
        $seat = Get-TestSeat $sharedReview 2 $section
        Assert-SeatTest ($seat.fixed -and $seat.line -eq $sharedSeat.line -and $seat.column -eq $sharedSeat.column) '같은 강의장 안에서 옮긴 분반에 합반 고정 유지'
    }
    Assert-SeatTest (-not (Get-TestSeat $sharedReview 2 '1과정') -and $sharedMoved.changes.division_changed -eq 1 -and
        (Get-SeatFileHash $oldChart) -ceq $oldChartHash -and (Get-SeatFileHash $oldReceipt) -ceq $oldReceiptHash -and
        (Get-SeatFileHash $movedDivision) -ceq $plan.manual_digest) '이전 분반의 투영 제거와 원본 및 확정 보존'
    $approve = Get-TestApproval $sharedMoved
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $sharedRoot $roundName Confirm $approve
    $independentMove = Join-Path $tempRoot 'moved-independent-division.csv'
    $independentName = '가상{0:D2}' -f ($pins[0].person.row - 1)
    $movePattern = '(?m)^(' + $independentName + ',[^\r\n]+),1과정,EXCLUDED'
    Save-TestText $independentMove ([regex]::Replace($contents, $movePattern, '$1,2과정,EXCLUDED'))
    Run-SeatTest $collisionRoot $roundName Draft @{ Manual = $independentMove; ManualDigest = Get-SeatFileHash $independentMove } 'fixed_seat_changed'

    $styleRoot = New-TestWork 'division-style'
    $styleDir = [IO.Directory]::CreateDirectory((Join-Path $styleRoot '기관설정')).FullName
    $styleConfig = Join-Path $styleDir '자리배치표_기준.json'
    $styleSettings = @{ schema = 'staff-seat-chart-config/1'; division_style = 'plain' }
    Save-TestJson $styleConfig $styleSettings
    $plain = Run-SeatTest $styleRoot $roundName Draft $manualOptions
    $approve = Get-TestApproval $plain
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $styleRoot $roundName Confirm $approve
    $plainPptx = Join-Path (Join-Path $styleRoot $plain.folder) "$roundName 자리배치표.pptx"
    $plainHash = Get-SeatFileHash $plainPptx
    $styleSettings.division_style = 'groups'
    Save-TestJson $styleConfig $styleSettings
    $groupStyle = Run-SeatTest $styleRoot $roundName Draft
    $zip = Open-Zip (Join-Path (Join-Path $styleRoot $groupStyle.folder) "$roundName 자리배치표.pptx")
    try {
        $deck = Read-SeatDeck $zip
        $divisionColors = @(Read-SeatCells $deck.slides[4] | Select-Object -ExpandProperty color -Unique)
        Assert-SeatTest ($deck.slides[4].groups.Count -gt 0 -and $divisionColors.Count -gt 1) '실제 분반 조 색과 이름표 변경'
    }
    finally { $zip.Dispose() }
    Assert-SeatTest (-not $groupStyle.changes.cells.Count -and ($groupStyle.reprint_slides -join ',') -ceq '5,7' -and
        ($groupStyle.lecture_replace_from.section -join ',') -ceq '1과정,2과정' -and (Get-SeatFileHash $plainPptx) -ceq $plainHash) '표시 방식만 변경 후 재인쇄와 교체 대상'
    $approve = Get-TestApproval $groupStyle
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $styleRoot $roundName Confirm $approve
    $groupsPptx = Join-Path (Join-Path $styleRoot $groupStyle.folder) "$roundName 자리배치표.pptx"
    $groupsHash = Get-SeatFileHash $groupsPptx
    $compare = Run-SeatTest $styleRoot $roundName CompareLecture @{ Lecture = $plainPptx }
    $changedPages = @($compare.slides | Where-Object result -ceq '표시 다름')
    Assert-SeatTest (($changedPages.slide -join ',') -ceq '5,7' -and ($compare.replacements.seat_slide -join ',') -ceq '5,7' -and
        @($compare.slides | Where-Object { $_.slide -in @(2,3) -and $_.result -ceq '같음' }).Count -eq 2 -and
        -not $changedPages.different_cells.Count) '확정된 조 표시와 이전 강의를 대조하면 해당 분반 장만 교체'
    $compare = Run-SeatTest $styleRoot $roundName CompareLecture @{ Lecture = $groupsPptx }
    Assert-SeatTest (-not $compare.replacements.Count -and @($compare.slides | Where-Object result -cne '같음').Count -eq 0) '같은 조 색과 이름표는 같은 장'

    $labelsOnly = Join-Path $tempRoot 'lecture-labels-only.pptx'
    Change-TestDeck $groupsPptx $labelsOnly {
        param($Doc,$Part)
        if ($Part -cnotmatch '/slide[57]\.xml$') { return $false }
        $label = @((Get-SeatSlideShapes @{ doc = $Doc; ns = Get-SeatNamespaces $Doc }) | Where-Object text -match '^\d+조$')[0]
        if ($Part -clike '*/slide5.xml') {
            $off = $label.node.SelectSingleNode(".//*[local-name()='off']")
            $off.SetAttribute('x', [string]([long]$off.GetAttribute('x') + 10000))
        }
        else { $label.node.SelectSingleNode(".//*[local-name()='t']").InnerText = '99조' }
        return $true
    }
    $compare = Run-SeatTest $styleRoot $roundName CompareLecture @{ Lecture = $labelsOnly }
    Assert-SeatTest (($compare.replacements.lecture_slide -join ',') -ceq '5,7' -and ($compare.replacements.seat_slide -join ',') -ceq '5,7') '조 이름표 위치와 글만 고쳐도 해당 장 교체'

    $equivalent = Join-Path $tempRoot 'lecture-equivalent-rgb.pptx'
    Change-TestDeck $groupsPptx $equivalent {
        param($Doc,$Part)
        if ($Part -cnotlike '*/slide5.xml') { return $false }
        $ns = Get-SeatNamespaces $Doc
        $scheme = $Doc.SelectSingleNode("//a:tcPr/a:solidFill/a:schemeClr[@val='accent6']", $ns)
        $direct = $Doc.CreateElement('a','srgbClr',$script:Drawing)
        $direct.SetAttribute('val','70ad47')
        $null = $scheme.ParentNode.ReplaceChild($direct,$scheme)
        return $true
    }
    $compare = Run-SeatTest $styleRoot $roundName CompareLecture @{ Lecture = $equivalent }
    Assert-SeatTest (-not $compare.replacements.Count -and @($compare.slides | Where-Object result -cne '같음').Count -eq 0) '테마 색과 같은 RGB는 같은 장'
    $differentTheme = Join-Path $tempRoot 'lecture-different-theme.pptx'
    Change-TestDeck $groupsPptx $differentTheme {
        param($Doc,$Part)
        $Doc.SelectSingleNode('//a:accent6/a:srgbClr', (Get-SeatNamespaces $Doc)).SetAttribute('val','CC0022')
        return $true
    } '^ppt/theme/theme1\.xml$'
    $compare = Run-SeatTest $styleRoot $roundName CompareLecture @{ Lecture = $differentTheme }
    $page = @($compare.slides | Where-Object slide -eq 5)[0]
    Assert-SeatTest ($page.result -ceq '표시 다름' -and $page.replacement_slide -eq 5) '슬라이드 XML이 같아도 테마에서 조 색이 달라지면 교체'
    $unclearFill = Join-Path $tempRoot 'lecture-unclear-fill.pptx'
    Change-TestDeck $groupsPptx $unclearFill {
        param($Doc,$Part)
        if ($Part -cnotlike '*/slide5.xml') { return $false }
        $ns = Get-SeatNamespaces $Doc
        $scheme = $Doc.SelectSingleNode("//a:tcPr/a:solidFill/a:schemeClr[@val='accent6']", $ns)
        $tint = $Doc.CreateElement('a','tint',$script:Drawing)
        $tint.SetAttribute('val','70000')
        $null = $scheme.AppendChild($tint)
        return $true
    }
    $unclearHash = Get-SeatFileHash $unclearFill
    $compare = Run-SeatTest $styleRoot $roundName CompareLecture @{ Lecture = $unclearFill }
    $page = @($compare.slides | Where-Object slide -eq 5)[0]
    Assert-SeatTest ($page.result -ceq '확인 필요(표시)' -and -not $page.replacement_slide -and
        (Get-SeatFileHash $unclearFill) -ceq $unclearHash -and (Get-SeatFileHash $groupsPptx) -ceq $groupsHash -and
        (Get-SeatFileHash $plainPptx) -ceq $plainHash) '해석할 수 없는 색은 확인 필요로 표시하고 PPTX 해시 보존'

    $styleSettings.print_roster = $false
    Save-TestJson $styleConfig $styleSettings
    $unchangedStyle = Run-SeatTest $styleRoot $roundName Draft
    Assert-SeatTest (-not $unchangedStyle.reprint_slides.Count -and -not $unchangedStyle.lecture_replace_from.Count) '분반 표시와 PPTX가 같으면 교체 안내 없음'

    $overflowFile = Join-Path $tempRoot 'overflow.csv'
    $added = for ($n = 1; $n -le 8; $n++) { ('가나다라마바{0},여,2,가상조장,2과정,EXCLUDED-NOTE,EXCLUDED-ORDER' -f $n) }
    Save-TestText $overflowFile ($contents + ($added -join "`n") + "`n")
    $growthRoot = New-TestWork 'growth'
    $growth = Run-SeatTest $growthRoot $roundName Draft @{ Manual = $overflowFile; ManualDigest = Get-SeatFileHash $overflowFile
        Template = (Join-Path $fixtures 'narrow.pptx') }
    $growthReview = Read-TestCandidate $growthRoot $growth
    Assert-SeatTest ($growth.checks.participants -eq 31 -and $growthReview.charts[0].height -gt 4 -and
        $growth.overflow.Count -gt 0 -and @($growth.overflow | Where-Object font_pt -lt 28).Count -gt 0) '인원 증가와 이름 폭 검사'
    $ambFile = Join-Path $tempRoot 'same-name.csv'
    Save-TestText $ambFile ($contents.Replace('가상04,남','가상01,남'))
    $ambRoot = New-TestWork 'same-name'
    $amb = Run-SeatTest $ambRoot $roundName Draft @{ Manual = $ambFile; ManualDigest = Get-SeatFileHash $ambFile; Template = $templateFile }
    Assert-SeatTest ($amb.checks.same_names.Count -eq 1 -and $amb.checks.same_names[0].rows.Count -eq 2) '동명이인 행과 위치'
    $edit = Save-TestRequest $ambRoot $amb 'ambiguous' @{ changes = @(@{ op = 'swap'; a = @{ name = '가상01' }; b = @{ row = 3 } }) }
    Run-SeatTest $ambRoot $roundName Revise $edit 'ambiguous_person'
    $approve = Get-TestApproval $amb
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $ambRoot $roundName Confirm $approve
    Run-SeatTest $ambRoot $roundName Draft @{ Manual = $manualFile; ManualDigest = Get-SeatFileHash $manualFile } 'ambiguous_roster_change'
    $ambPptx = Join-Path (Join-Path $ambRoot $amb.folder) "$roundName 자리배치표.pptx"
    $ambLecture = Join-Path $tempRoot 'lecture-duplicate-names.pptx'
    Change-TestDeck $ambPptx $ambLecture {
        param($Doc,$Part)
        if ($Part -cnotlike '*/slide2.xml') { return $false }
        $Doc.SelectSingleNode("//*[local-name()='t' and text()='합반']").InnerText = '자리 안내'
        return $true
    }
    $compare = Run-SeatTest $ambRoot $roundName CompareLecture @{ Lecture = $ambLecture }
    $page = @($compare.slides | Where-Object slide -eq 2)[0]
    Assert-SeatTest ($page.result -ceq '확인 필요(동명이인)' -and -not $page.replacement_slide) '이름만 같고 동명이인을 가를 수 없는 강의 장'

    $oneDivisionFile = Join-Path $tempRoot 'one-division.csv'
    Save-TestText $oneDivisionFile ($contents.Replace('2과정,EXCLUDED', '1과정,EXCLUDED'))
    $oneDivisionRoot = New-TestWork 'one-division'
    $oneDivision = Run-SeatTest $oneDivisionRoot $roundName Draft @{
        Template = $templateFile; Manual = $oneDivisionFile; ManualDigest = Get-SeatFileHash $oneDivisionFile
    }
    $approve = Get-TestApproval $oneDivision
    $approve.ScheduleChecked = $true
    $null = Run-SeatTest $oneDivisionRoot $roundName Confirm $approve
    $oneDivisionPptx = Join-Path (Join-Path $oneDivisionRoot $oneDivision.folder) "$roundName 자리배치표.pptx"
    $multiLecture = Join-Path $tempRoot 'lecture-multiple-matches.pptx'
    Change-TestDeck $oneDivisionPptx $multiLecture {
        param($Doc,$Part)
        if ($Part -cnotlike '*/slide5.xml') { return $false }
        $Doc.SelectSingleNode("//*[local-name()='t' and text()='분반(1과정)']").InnerText = '분반 안내'
        return $true
    }
    $compare = Run-SeatTest $oneDivisionRoot $roundName CompareLecture @{ Lecture = $multiLecture }
    $page = @($compare.slides | Where-Object slide -eq 5)[0]
    Assert-SeatTest ($page.result -ceq '확인 필요(반)' -and -not $page.replacement_slide) '명단 구성이 같은 두 반의 자동 짝 차단'

    $checkFile = Join-Path (Join-Path $growthRoot $growth.folder) '점검.md'
    [IO.File]::AppendAllText($checkFile, '변조 시험')
    $approve = Get-TestApproval $growth
    $approve.ScheduleChecked = $true
    Run-SeatTest $growthRoot $roundName Confirm $approve 'version_changed'

    if ($suppliedFixtures) {
        $sourced = New-TestWork 'supplied'
        $excel = Join-Path $suppliedFixtures '손조배정-가상.xlsx'
        $template = Join-Path $suppliedFixtures '지난회차-가상.pptx'
        $sample = Run-SeatTest $sourced $roundName Draft @{ Manual = $excel; ManualDigest = Get-SeatFileHash $excel; Template = $template }
        Assert-SeatTest ($sample.checks.participants -eq 24 -and $sample.checks.excluded_leaders -eq 4 -and -not $sample.issues.Count) '제공 합성 XLSX와 PPTX'
    }

    if ($actualHeaders) {
        foreach ($profile in @('1-2','3-4')) {
            foreach ($extension in @('csv','xlsx')) {
                $caseRoot = New-TestWork ("actual-$profile-$extension")
                $settingsDir = [IO.Directory]::CreateDirectory((Join-Path $caseRoot '기관설정')).FullName
                if ($profile -ceq '1-2') {
                    $cfgName = '조배정_기준-16차.json'
                    $groups = '1과정=2,2과정=1,3과정 이상=1,희망·행복반=1'
                    $number = 25
                    $splitValues = @('1과정','2과정')
                }
                else {
                    $cfgName = '조배정_기준-3-4검증.json'
                    $groups = '3과정=1,4과정=2,그 밖 과정·희망·행복반=1'
                    $number = 24
                    $splitValues = @('3과정','4과정')
                }
                $groupSettings = Get-StateRecord (Read-JsonFile (Join-Path $actualHeaders $cfgName) 'test_invalid').value
                $groupSettings['require_division'] = $true
                Save-TestJson (Join-Path $settingsDir '조배정_기준.json') $groupSettings
                $original = Join-Path $actualHeaders "가상최종명단-$profile.$extension"
                $roster = Join-Path $caseRoot "roster.$extension"
                [IO.File]::Copy($original,$roster)
                $leaders = Join-Path $actualHeaders '가상조장목록.csv'
                $beforeHash = Get-SeatFileHash $original
                $leaderHash = Get-SeatFileHash $leaders
                $groupDraft = Run-TestGroup @{ Action = 'Draft'; WorkDir = $caseRoot; Round = $roundName; Roster = $roster
                    Leaders = $leaders; EventDate = '2026-12-11'; Groups = $groups }
                Run-SeatTest $caseRoot $roundName Plan @{ Template = $templateFile; Profile = $profile } 'group_not_confirmed'
                $null = Run-TestGroup @{ Action = 'Confirm'; WorkDir = $caseRoot; Round = $roundName; Version = $groupDraft.version; Digest = $groupDraft.digest }
                $seatDraft = Run-SeatTest $caseRoot $roundName Draft @{ Template = $templateFile; Profile = $profile }
                $output = Read-TestCandidate $caseRoot $seatDraft
                Assert-SeatTest ($output.basis.source.version -ceq $groupDraft.version -and $output.basis.source.roster_hash -ceq $beforeHash -and
                    $seatDraft.checks.combined_seats -eq $number -and $seatDraft.checks.division_seats -eq $number -and
                    $seatDraft.checks.excluded_leaders -gt 0 -and $output.people.division -cnotcontains '' -and
                    -not (Compare-Object $splitValues @($output.people.division | Select-Object -Unique) -CaseSensitive)) "실제 머리글과 같은 합성 $profile $extension 연쇄"
                $approve = Get-TestApproval $seatDraft
                $approve.ScheduleChecked = $true
                $null = Run-SeatTest $caseRoot $roundName Confirm $approve
                Assert-SeatTest ((Get-SeatFileHash $original) -ceq $beforeHash -and (Get-SeatFileHash $leaders) -ceq $leaderHash -and
                    (Get-SeatFileHash $roster) -ceq $beforeHash) '연쇄 원본 해시 유지'

                Save-TestJson (Join-Path $settingsDir '자리배치표_기준.json') @{
                    schema = 'staff-seat-chart-config/1'; order = 'gender_back_age_edge'; after_confirm = 'compact'
                }
                $newOrder = Run-SeatTest $caseRoot $roundName Draft @{ Template = $templateFile; Profile = $profile }
                $orderedReview = Read-TestCandidate $caseRoot $newOrder
                $groupCsv = Import-Csv -LiteralPath $orderedReview.basis.source.path -Encoding UTF8
                $older = @($groupCsv | Where-Object { $_.역할 -ceq '참가자' -and $_.연령그룹 -ceq '연령2' } | ForEach-Object { [int]$_.'명단 행' })
                $read = Get-SeatPeople $orderedReview.basis.source $orderedReview.checks.schedule $true
                Assert-SeatTest ($older.Count -gt 0 -and -not (Compare-Object $older @($read.older_rows.Keys))) '확정 조편성표의 연령그룹만 읽음'
                $oldShape = @($output.charts[0].slots | ForEach-Object { "$($_.line):$($_.column):$($_.owner)" }) -join ','
                $newShape = @($orderedReview.charts[0].slots | ForEach-Object { "$($_.line):$($_.column):$($_.owner)" }) -join ','
                Assert-SeatTest ($newOrder.checks.seat_order -ceq 'gender_back_age_edge' -and $newShape -ceq $oldShape -and
                    $newOrder.checks.combined_seats -eq $number -and $newOrder.issues.Count -eq 0 -and
                    (ConvertTo-StableJson $orderedReview) -cnotmatch '연령그룹|연령[12]|older_rows|age_group') '확정 조 배정으로 새 순서를 적용하고 연령 분류를 저장하지 않음'
                $approve = Get-TestApproval $newOrder
                $approve.ScheduleChecked = $true
                $null = Run-SeatTest $caseRoot $roundName Confirm $approve
                [IO.File]::AppendAllText($roster," ")
                Assert-SeatTest ((Run-SeatTest $caseRoot $roundName Status).basis -ceq 'changed') '확정 뒤 최종 명단 변조 감지'
                Run-SeatTest $caseRoot $roundName CompareLecture @{ Lecture = $lectureFile } 'basis_changed'
                Run-SeatTest $caseRoot $roundName Draft @{ Template = $templateFile; Profile = $profile } 'group_basis_changed'
            }
        }
    }
    "자리배치표 시험 ${checksRun}건 통과"
}
finally {
    if ([IO.Directory]::Exists($tempRoot)) { [IO.Directory]::Delete($tempRoot, $true) }
}
