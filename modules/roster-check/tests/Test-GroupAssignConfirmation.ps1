param([string]$Legacy061Tool, [string]$Legacy070Tool)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false) } catch { }
. (Join-Path $PSScriptRoot 'New-GroupFixtures.ps1')
$skills = Join-Path (Split-Path -Parent $PSScriptRoot) 'skills'
$groupTool = Join-Path $skills 'staff-group-assign/group-assign.ps1'
$seatTool = Join-Path $skills 'staff-seat-chart/seat-chart.ps1'
$engine = (Get-Process -Id $PID).Path
$round = '확정시험'
$checks = 0
$noticeName = '알림초안_후보.md'

function Check($Condition, [string]$Label) {
    if (-not $Condition) { throw "확정 시험 실패 ($Label)" }
    $script:checks++
}

function Run-Workflow($Tool, $Work, $Action, $Arguments = @{}, [string]$Expected = '') {
    # Windows PowerShell 5.1의 native -File 인자에서는 bool 문자열을 switch로 받지 못합니다.
    $forward = @{} + $Arguments
    $switchArgs = @()
    if ($forward.ContainsKey('ScheduleChecked')) {
        if ($forward.ScheduleChecked) { $switchArgs += '-ScheduleChecked' }
        $forward.Remove('ScheduleChecked')
    }
    $out = & $engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $Tool -Action $Action -WorkDir $Work -Round $round @forward @switchArgs
    $code = $LASTEXITCODE
    $result = ($out -join "`n") | ConvertFrom-Json
    if ($Expected) { Check ($code -eq 2 -and $result.code -ceq $Expected) "$Action (기대 $Expected, 응답 $($result.code))" }
    else { Check ($code -eq 0 -and $result.delivery -ceq 'not_sent') "$Action (응답 $($result.code), 줄 $($result.line))" }
    return $result
}

function New-Approval($Candidate) { return @{ Version = $Candidate.version; Digest = $Candidate.digest } }
function Read-ResultJson($Path) { return [IO.File]::ReadAllText($Path) | ConvertFrom-Json }
function Get-ResultHash($Path) { return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }

function New-Work($Name, [bool]$Division = $true) {
    $work = Join-Path $tempRoot $Name
    $config = if ($Division) { '{"require_division":true}' } else { '{}' }
    Write-FakeText (Join-Path $work '기관설정/조배정_기준.json') $config 'utf8'
    Write-FakeCsv (Join-Path $work 'roster.csv') $people $columns
    return $work
}

function New-GroupOptions($Work) {
    return @{ Roster = (Join-Path $Work 'roster.csv'); EventDate = '2027-03-06'; Groups = '1' }
}

function Check-NewReceipt($Work, $Confirmation, $Draft) {
    $path = Join-Path $Work $Confirmation.confirmation
    $files = @(Get-ChildItem -LiteralPath (Split-Path -Parent $path) -Force)
    $receipt = Read-ResultJson $path
    $csv = Join-Path (Join-Path $Work $Draft.folder) '조편성표.csv'
    Check ($Confirmation.state -ceq 'confirmed' -and $Confirmation.confirmed_current -and
        $null -ne $Confirmation.PSObject.Properties['notice_draft'] -and $null -eq $Confirmation.notice_draft -and
        $Confirmation.routing.targets -is [array] -and $Confirmation.routing.targets.Count -eq 0 -and
        $Confirmation.routing.problem -ceq '') '빈 수신 행의 확정 JSON'
    Check ($files.Count -eq 1 -and $files[0].Name -ceq 'confirmation.json' -and
        $null -ne $receipt.PSObject.Properties['notice_sha256'] -and $null -eq $receipt.notice_sha256) '알림 파일 없이 확인 파일만 저장'
    Check ($receipt.digest -ceq $Draft.digest -and $receipt.csv_sha256 -ceq (Get-ResultHash $csv) -and
        $Confirmation.confirmed.receipt_sha256 -ceq (Get-ResultHash $path)) '검토, 확정, 조편성표 해시'
    $status = Run-Workflow $groupTool $Work Status
    Check ($status.confirmed_current -and $status.confirmed.version -ceq $Draft.version -and
        $status.confirmed.receipt_sha256 -ceq (Get-ResultHash $path)) 'Status가 검증한 확정 해시'
}

function Check-InvalidConfirmation($Work) {
    $status = Run-Workflow $groupTool $Work Status
    Check ($status.code -ceq 'version_changed' -and -not $status.confirmed -and -not $status.confirmed_current) '잘못된 확정은 사용 불가'
}

function Check-SeatConfirmation($Work, $Candidate) {
    $approval = New-Approval $Candidate
    $approval.ScheduleChecked = $true
    $confirmation = Run-Workflow $seatTool $Work Confirm $approval
    $draft = [IO.File]::ReadAllText((Join-Path $Work $confirmation.notice_draft))
    Check ($confirmation.notice_target_count -eq 1 -and $draft -cmatch '모의 인쇄 담당께' -and
        $draft -cnotmatch '모의 조장용 방|A3|PHONE-MARKER|ADDR-MARKER|COUNSEL-MARKER' -and
        -not [IO.Directory]::Exists((Join-Path $Work '결과/공지'))) '자리표 인쇄 담당 한 명의 후보와 별도 단톡방 경계'
}

$tempBase = [IO.Path]::GetTempPath()
if ($env:OS -ne 'Windows_NT') { $tempBase = & realpath $tempBase }
$tempRoot = Join-Path $tempBase ('group-confirm-' + [Guid]::NewGuid().ToString('N'))
$people = New-FakePeople @(@{ course = '과정생'; count = 8 })
foreach ($person in $people) { $person['분반'] = '1과정' }
$columns = $script:FakeRosterColumns + '분반'
$routing = @'
## 업무: 모의 행사

## 알릴 곳
| 알릴 곳 | 종류 |
| --- | --- |
| 모의 인쇄 담당 | 사람 |
| 모의 조장용 방 | 방 |

## 변경 종류별 알릴 곳
| 변경 | 알릴 곳(차례대로) |
| --- | --- |
| 조 배정 확정 |  |
| 자리표 확정 | 모의 인쇄 담당 |
| 별도 조장방 안내 | 모의 조장용 방 |
'@
try {
    $fixtures = & (Join-Path $PSScriptRoot 'New-SeatChartFixtures.ps1') -Destination (Join-Path $tempRoot 'fixtures')
    $seatOptions = @{ Template = (Join-Path $fixtures 'template.pptx'); Profile = '1-2' }
    $work = New-Work 'blank'
    Write-FakeText (Join-Path $work '기관설정/연쇄순서.md') $routing 'utf8'
    Write-FakeText (Join-Path $work '기관설정/자리배치표_기준.json') '{"schema":"staff-seat-chart-config/1","print_roster":false}' 'utf8'
    $groupOptions = New-GroupOptions $work
    $digest = Get-ResultHash $groupOptions.Roster
    $first = Run-Workflow $groupTool $work Draft $groupOptions
    $confirm = Run-Workflow $groupTool $work Confirm (New-Approval $first)
    Check-NewReceipt $work $confirm $first
    Check ((Get-ResultHash $groupOptions.Roster) -ceq $digest) '조 배정과 확정이 원본을 보존'

    $receiptPath = Join-Path $work $confirm.confirmation
    $noticePath = Join-Path (Split-Path -Parent $receiptPath) $noticeName
    $eventPath = Join-Path $work ".상태/roster-check/group-assign/$round/00000002.json"
    $receiptBytes = [IO.File]::ReadAllBytes($receiptPath)

    # 확인 폴더를 옮긴 직후의 중단에서 같은 확인 파일로 확정을 이어 씁니다.
    [IO.File]::Delete($eventPath)
    $retried = Run-Workflow $groupTool $work Confirm (New-Approval $first)
    Check ($retried.confirmed.receipt_sha256 -ceq $confirm.confirmed.receipt_sha256) '첫 확정의 저장 중단 뒤 같은 해시로 재개'
    $eventBytes = [IO.File]::ReadAllBytes($eventPath)

    Write-FakeText $noticePath '' 'utf8'
    try {
        Check-InvalidConfirmation $work
        $null = Run-Workflow $seatTool $work Plan $seatOptions 'version_changed'
        $null = Run-Workflow $groupTool $work Draft $groupOptions 'version_changed'
    }
    finally { [IO.File]::Delete($noticePath) }

    [IO.File]::Delete($receiptPath)
    try { Check-InvalidConfirmation $work }
    finally { [IO.File]::WriteAllBytes($receiptPath, $receiptBytes) }

    [IO.File]::AppendAllText($receiptPath, ' ')
    try { Check-InvalidConfirmation $work }
    finally { [IO.File]::WriteAllBytes($receiptPath, $receiptBytes) }

    # 고장 난 작성기가 필드를 빼고 새 해시를 기록해도 필수 필드를 확인합니다.
    $receipt = Read-ResultJson $receiptPath
    $receipt.PSObject.Properties.Remove('notice_sha256')
    Write-FakeText $receiptPath ($receipt | ConvertTo-Json -Depth 20) 'utf8'
    $evt = Read-ResultJson $eventPath
    $evt.confirmed.receipt_sha256 = Get-ResultHash $receiptPath
    Write-FakeText $eventPath ($evt | ConvertTo-Json -Depth 20) 'utf8'
    try { Check-InvalidConfirmation $work }
    finally {
        [IO.File]::WriteAllBytes($receiptPath, $receiptBytes)
        [IO.File]::WriteAllBytes($eventPath, $eventBytes)
    }

    $seat = Run-Workflow $seatTool $work Draft $seatOptions
    $seatFolder = Join-Path $work $seat.folder
    Check ($seat.checks.participants -eq 8 -and -not $seat.checks.routing_warning -and -not $seat.checks.print_roster -and
        $seat.print_slides.Count -gt 0 -and [IO.File]::Exists((Join-Path $seatFolder "$round 자리배치표.pptx")) -and
        -not @(Get-ChildItem -LiteralPath $seatFolder -Filter '*.xlsx').Count) '알림 없는 조 배정으로 자리표 PPT와 인쇄 목록을 생성'
    Check-SeatConfirmation $work $seat

    $added = (New-FakePeople @(@{ course = '과정생'; count = 1 }) 80)[0]
    $added['분반'] = '1과정'
    $people.Add($added)
    Write-FakeCsv $groupOptions.Roster $people $columns
    $nextGroup = Run-Workflow $groupTool $work Draft $groupOptions
    Check ($nextGroup.roster_change.previous_version -ceq $first.version -and $nextGroup.roster_change.added -eq 1) '알림 없이 확정한 조 배정을 이어 씀'
    $nextConfirmed = Run-Workflow $groupTool $work Confirm (New-Approval $nextGroup)
    Check-NewReceipt $work $nextConfirmed $nextGroup
    $nextSeat = Run-Workflow $seatTool $work Draft $seatOptions
    $nextFolder = Join-Path $work $nextSeat.folder
    $invalidReprints = @($nextSeat.reprint_slides | Where-Object { $_ -notin $nextSeat.print_slides })
    Check ($nextSeat.checks.participants -eq 9 -and $nextSeat.changes.added -eq 1 -and
        $nextSeat.reprint_slides.Count -gt 0 -and $invalidReprints.Count -eq 0 -and -not $nextSeat.reprint_roster -and
        [IO.File]::Exists((Join-Path $nextFolder "$round 자리배치표.pptx")) -and
        -not @(Get-ChildItem -LiteralPath $nextFolder -Filter '*.xlsx').Count) '명단 변동 뒤 PPT와 다시 인쇄할 장만 생성'
    Check-SeatConfirmation $work $nextSeat

    $modules = Split-Path -Parent (Split-Path -Parent $skills)
    $noticeTool = Join-Path $modules 'notice/skills/staff-notice-send/notice.ps1'
    $out = & $engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $noticeTool -WorkDir $work -Work '모의 행사' -Action targets -Change '조 배정 확정'
    $code = $LASTEXITCODE
    $noTargets = ($out -join "`n") | ConvertFrom-Json
    Check ($code -eq 0 -and $noTargets.targets -is [array] -and $noTargets.targets.Count -eq 0) '공지 도우미도 빈 행의 알릴 곳을 0곳으로 확인'
    $out = & $engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $noticeTool -WorkDir $work -Work '모의 행사' -Action change-start -Change '별도 조장방 안내'
    $code = $LASTEXITCODE
    $roomDraft = ($out -join "`n") | ConvertFrom-Json
    Check ($code -eq 1 -and $roomDraft.dir -and $roomDraft.items.Count -eq 1 -and
        $roomDraft.items[0].target -ceq '모의 조장용 방' -and
        -not [IO.File]::Exists((Join-Path $work '.상태/kakao-intake/sent.jsonl'))) "명시적으로 요청한 조장방 후보만 생성 (종료 $code, 응답 $($roomDraft.error))"

    $line = '| 조 배정 확정 |  |'
    $changeHeading = '## 변경 종류별 알릴 곳'
    $header = '| 변경 | 알릴 곳(차례대로) |'
    $separator = '| --- | --- |'
    $roles = $routing.Substring(0, $routing.IndexOf($changeHeading, [StringComparison]::Ordinal))
    $blankTable = "$changeHeading`n$header`n$separator`n$line"
    $threeColumnTable = "$changeHeading`n{0}`n| --- | --- | --- |`n| 조 배정 확정 | 모의 인쇄 담당 |  |"
    $workHeading = '## 업무: 모의 행사'
    $variedWork = "   ##`t업무: 모의 행사 `t####`t"
    $variedChange = "  ###`t변경 종류별 알릴 곳 `t##`t"
    $targetTable = $blankTable.Replace($line, '| 조 배정 확정 | 모의 인쇄 담당 |')
    $otherWork = $roles.Replace($workHeading, $variedWork.Replace('모의 행사', '다른 모의 업무')) +
        $targetTable.Replace($changeHeading, $variedChange)
    $hiddenExample = $roles.Replace($workHeading, $variedWork) + $targetTable.Replace($changeHeading, $variedChange)
    $cases = [ordered]@{
        targeted = $routing.Replace($line, '| 조 배정 확정 | 모의 인쇄 담당, 모의 조장용 방 |')
        missing = $routing.Replace($line, '')
        ambiguous = $routing.Replace($line, "$line`n$line")
        'blank-without-roles' = [regex]::Replace($routing, '(?ms)^## 알릴 곳\r?\n.*?(?=^## 변경 종류별 알릴 곳)', '')
        'blank-legacy-header' = $routing.Replace($header, '| 변경 | 알릴 곳 |')
        'legacy-fallback' = $routing.Replace($header, '| 변경 | 알릴 곳 |').Replace($line, '| 조배정 검토 | 모의 인쇄 담당, 모의 조장용 방 |')
        'two-target-columns' = $roles + ($threeColumnTable -f '| 변경 | 알릴 곳(차례대로) | 알릴 곳(차례대로) |')
        'blank-fallback' = $routing.Replace($line, '| 조배정 검토 | |')
        'two-target-aliases' = $roles + ($threeColumnTable -f '| 변경 | 알릴 곳 | 알릴 곳(차례대로) |')
        'malformed-duplicate' = $roles + $blankTable + "`n| 조 배정 확정 | 모의 인쇄 담당 | 추가 칸 |"
        'short-data-row' = $roles + $blankTable + "`n| 다른 변경 |"
        'mismatched-separator' = $roles + $blankTable.Replace($separator, '| --- | --- | --- |')
        'invalid-separator' = $roles + $blankTable.Replace($separator, '| --- | -- |')
        'missing-change-column' = $roles + $blankTable.Replace($header, '| 잘못된 변경 이름 | 알릴 곳(차례대로) |')
        'missing-target-column' = $roles + $blankTable.Replace($header, '| 변경 | 잘못된 머리글 |')
        'duplicate-table' = $roles + $blankTable + "`n`n#" + $blankTable.Replace($line, '| 조 배정 확정 | 모의 인쇄 담당 |')
        'heading-duplicate-trailing-space' = $roles + $blankTable + "`n`n" + $targetTable.Replace($changeHeading, "$changeHeading ")
        'heading-duplicate-closing-mark' = $roles + $blankTable + "`n`n" + $targetTable.Replace($changeHeading, "$changeHeading ##")
        'heading-duplicate-tab-indent' = $roles + $blankTable + "`n`n" + $targetTable.Replace($changeHeading, $variedChange)
        'heading-wrong-table-level' = $roles + $blankTable + "`n`n" + $targetTable.Replace($changeHeading, "  ####`t변경 종류별 알릴 곳 ##")
        'heading-wrong-single-level' = $roles + $blankTable.Replace($changeHeading, '# 변경 종류별 알릴 곳')
        'heading-duplicate-roles' = $roles + $blankTable + "`n`n  ###`t알릴 곳 ##"
        'heading-duplicate-work-trailing-space' = $routing + "`n`n" + $roles.Replace($workHeading, "$workHeading ") + $targetTable
        'heading-duplicate-work-closing-mark' = $routing + "`n`n" + $roles.Replace($workHeading, "$workHeading ##") + $targetTable
        'heading-duplicate-work-tab-indent' = $routing + "`n`n" + $roles.Replace($workHeading, $variedWork) + $targetTable
        'heading-wrong-work-level' = $routing.Replace($workHeading, " ###`t업무: 모의 행사 ##")
        'heading-single-variant' = $routing.Replace($workHeading, $variedWork).Replace($changeHeading, $variedChange)
        'heading-separate-work' = $routing + "`n`n$otherWork"
        'heading-hidden-examples' = "<div hidden>`n$hiddenExample`n</div>`n`n" + $routing + "`n`n~~~md`n$hiddenExample`n~~~"
        'duplicate-other-change' = $routing + "`n| 자리표 확정 | 모의 조장용 방 |"
        'empty-change-name' = $routing + "`n| `t | 모의 인쇄 담당 |"
    }
    foreach ($mode in $cases.Keys) {
        $work = New-Work $mode
        if ($mode -clike 'heading-*') {
            Write-FakeText (Join-Path $work '기관설정/조배정_기준.json') '{"require_division":true,"routing_work":"모의 행사"}' 'utf8'
        }
        $text = $cases[$mode]
        Write-FakeText (Join-Path $work '기관설정/연쇄순서.md') $text 'utf8'
        $candidate = Run-Workflow $groupTool $work Draft (New-GroupOptions $work)
        $confirmation = Run-Workflow $groupTool $work Confirm (New-Approval $candidate)
        if ($mode -cin @('blank-without-roles','blank-legacy-header')) { Check-NewReceipt $work $confirmation $candidate; continue }
        if ($mode -cin @('heading-single-variant','heading-separate-work','heading-hidden-examples')) {
            Check-NewReceipt $work $confirmation $candidate
            continue
        }
        Check ([bool]$confirmation.notice_draft) "$mode 알림 후보 파일 경로"
        $notice = Join-Path $work $confirmation.notice_draft
        $draft = [IO.File]::ReadAllText($notice)
        $record = Read-ResultJson (Join-Path $work $confirmation.confirmation)
        Check ($record.notice_sha256 -ceq (Get-ResultHash $notice) -and
            (Run-Workflow $groupTool $work Status).confirmed_current) "$mode 수신 행의 기존 알림 파일 해시"
        if ($mode -cin @('targeted','legacy-fallback')) {
            Check ($confirmation.routing.problem -ceq '' -and
                ($confirmation.routing.targets.name -join ',') -ceq '모의 인쇄 담당,모의 조장용 방' -and
                $draft -cmatch '## 1\. 모의 인쇄 담당 \(사람\)' -and $draft -cmatch '## 2\. 모의 조장용 방 \(방\)' -and
                $draft -cnotmatch 'PHONE-MARKER|ADDR-MARKER|COUNSEL-MARKER') '유효한 수신자와 순서 및 개인정보 가림'
        }
        else {
            Check ($confirmation.routing.problem -and $confirmation.routing.targets.Count -eq 0 -and
                $draft -cmatch '알릴 곳 확인 필요' -and $draft -cmatch '공통 초안') "$mode 행의 기존 경고와 공통 초안"
            if ($mode -ceq 'blank-fallback') {
                Check ($confirmation.routing.problem -cmatch '「조 배정 확정」 줄이 없음') '빈 폴백은 정확한 변경 이름 누락으로 안내'
            }
        }
    }

    foreach ($legacy in @(@{ version = '0.6.1'; tool = $Legacy061Tool; modern = $false },
            @{ version = '0.7.0'; tool = $Legacy070Tool; modern = $true })) {
        if (-not $legacy.tool) { continue }
        $work = New-Work ('legacy-' + $legacy.version) $legacy.modern
        $groupOptions = New-GroupOptions $work
        $candidate = Run-Workflow $legacy.tool $work Draft $groupOptions
        $previous = Run-Workflow $legacy.tool $work Confirm (New-Approval $candidate)
        $status = Run-Workflow $groupTool $work Status
        Check ($status.confirmed_current -and $status.confirmed.digest -ceq $candidate.digest) "$($legacy.version) 실제 도구 확정과 Status 호환"
        $notice = Join-Path $work $previous.notice_draft
        $saved = [IO.File]::ReadAllBytes($notice)
        if ($legacy.modern) {
            $null = Run-Workflow $seatTool $work Plan $seatOptions
            [IO.File]::AppendAllText($notice, ' ')
            try { Check-InvalidConfirmation $work }
            finally { [IO.File]::WriteAllBytes($notice, $saved) }
        }
        [IO.File]::Delete($notice)
        try { Check-InvalidConfirmation $work }
        finally { [IO.File]::WriteAllBytes($notice, $saved) }

        $csv = Join-Path (Join-Path $work $candidate.folder) '조편성표.csv'
        $saved = [IO.File]::ReadAllBytes($csv)
        [IO.File]::AppendAllText($csv, ' ')
        try { Check-InvalidConfirmation $work }
        finally { [IO.File]::WriteAllBytes($csv, $saved) }
        $continued = Run-Workflow $groupTool $work Draft $groupOptions
        Check ($continued.roster_change.previous_version -ceq $previous.version) "$($legacy.version) 확정에서 계속 배정"
    }
    "조 배정 확정과 자리표 연쇄 시험 ${checks}건 통과"
}
finally {
    if ([IO.Directory]::Exists($tempRoot)) { [IO.Directory]::Delete($tempRoot, $true) }
}
