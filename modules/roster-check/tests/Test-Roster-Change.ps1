$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false) } catch { }
$engine = (Get-Process -Id $PID).Path
$tool = Join-Path (Split-Path $PSScriptRoot) 'skills/staff-roster-check/roster-change.ps1'
$tempBase = [IO.Path]::GetTempPath()
if ($tempBase.StartsWith('/var/')) { $tempBase = '/private' + $tempBase }
$root = Join-Path $tempBase ('staff-roster-change-' + [Guid]::NewGuid().ToString('N'))
$plain = [Text.UTF8Encoding]::new($false)
$bom = [Text.UTF8Encoding]::new($true)
$script:calls = 0
$table = "id,group,status`r`nSIM-0001,1조,참가`r`nSIM-0002,1조,대기`r`nSIM-0003,3조,취소`r`n"
$assignments = "id`tgroup`tstatus`nSIM-0001`t1조`t참가`nSIM-0002`t1조`t대기"

function Assert-True($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Hash-File([string]$Path) { return (Get-FileHash -Algorithm SHA256 -LiteralPath $Path).Hash }
function Write-Json([string]$Path, $Object) {
    [IO.File]::WriteAllText($Path, ($Object | ConvertTo-Json -Depth 8), $plain)
}
function Invoke-Tool([string]$Action, [int]$ExitCode, [string]$Code, [string[]]$Options = @(), [string]$Folder = $root) {
    $script:calls++
    $output = & $engine -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $tool -Action $Action -WorkDir $Folder -Case demo @Options 2>&1
    Assert-True ($LASTEXITCODE -eq $ExitCode) "$Action 종료 코드: $LASTEXITCODE / 기대값: $ExitCode / $output"
    $result = ($output -join "`n") | ConvertFrom-Json
    if ($Code) { Assert-True ($result.code -ceq $Code) "$Action 막힘 코드: $($result.code) / 기대값: $Code" }
    return $result
}
function New-Patch([string]$File, [string]$Before, [string]$After, [string]$Column = 'group', [string]$Id = 'SIM-0001') {
    return @{ file = $File; id = $Id; column = $Column; before = $Before; after = $After }
}
function New-Request([array]$Patches, [string]$Change = 'group', [string]$Routing = (Hash-File $chain), [array]$Targets = $roles,
    [string]$RoutingWork = '연습 행사', [string]$RoutingChange = '조 변경') {
    $request = [Guid]::NewGuid().ToString('N')
    $data = @{
        change = $Change; routing_sha256 = $Routing; targets = $Targets; patches = $Patches
    }
    if ($RoutingWork) {
        $data.routing_work = $RoutingWork
        $data.routing_change = $RoutingChange
    }
    Write-Json (Join-Path $requestFolder ($request + '.json')) $data
    return $request
}
function Remove-TestLink([string]$Path) {
    if ($env:OS -eq 'Windows_NT') { [IO.Directory]::Delete($Path) }
    else { [IO.File]::Delete($Path) }
}
function Get-Choice($Review) { return @('-Candidate', $Review.candidate, '-Digest', $Review.digest) }
function Get-ReviewFile($Review, [string]$Name) { return Join-Path (Join-Path $root $Review.folder) $Name }

try {
    $inputParent = Join-Path $root '지식/명단변경연습'
    $inputFolder = Join-Path $inputParent 'demo'
    $configFolder = Join-Path $root '내설정/명단변경연습'
    $requestFolder = Join-Path $root '결과/변경영향/요청/demo'
    $chainFolder = Join-Path $root '기관설정'
    foreach ($dir in @($inputFolder, $configFolder, $requestFolder, $chainFolder)) { $null = [IO.Directory]::CreateDirectory($dir) }

    $config = Join-Path $configFolder 'demo.json'
    $chain = Join-Path $chainFolder '연쇄순서.md'
    $rosterFile = Join-Path $inputFolder 'roster.csv'
    $assignFile = Join-Path $inputFolder 'groups.tsv'
    $badgeFile = Join-Path $inputFolder 'badges.csv'
    $caseFolder = Join-Path $root '결과/변경영향/후보/demo'
    $journal = Join-Path $root '.상태/roster-check/change-loop/demo'
    $chainText = @'
## 업무: 연습 행사
## 알릴 곳
| 알릴 곳 | 종류 | 언제 | 넣을 내용 | 넣지 않을 것 |
|---|---|---|---|---|
| 조장방 | 방 | 조가 바뀐 때 | 조별 인원 | 이름 |
| 운영 담당 | 사람 | 인원이 바뀐 때 | 전체 인원 | 사유 |
## 변경 종류별 알릴 곳
| 변경 | 알릴 곳(차례대로) |
|---|---|
| 조 변경 | 조장방, 운영 담당 |
| 참가 취소 | 운영 담당 |
'@
    [IO.File]::WriteAllText($chain, $chainText, $plain)
    [IO.File]::WriteAllText($rosterFile, $table, $bom)
    [IO.File]::WriteAllText($assignFile, $assignments, $plain)
    [IO.File]::WriteAllText($badgeFile, "id,group,status`nSIM-0003,3조,취소`n", $plain)
    $sourceHash = Hash-File $rosterFile
    $assignmentHash = Hash-File $assignFile
    $badgeHash = Hash-File $badgeFile
    $roles = @(
        @{ role = '조장방'; kind = 'room'; reason = 'group-count' },
        @{ role = '운영 담당'; kind = 'person'; reason = 'headcount' }
    )
    $scope = @{
        scope = 'synthetic-only'; routing_source = 'institution'
        files = @(
            @{ id = 'roster'; kind = 'csv' }, @{ id = 'groups'; kind = 'tsv' }, @{ id = 'badges'; kind = 'csv' },
            @{ id = 'slides'; kind = 'unsupported' }, @{ id = 'printouts'; kind = 'print' },
            @{ id = 'shared-sheet'; kind = 'read-only' }, @{ id = 'consultation'; kind = 'unverified' },
            @{ id = 'lodging'; kind = 'not-applicable' }
        )
    }
    $initialRequest = New-Request @(
        (New-Patch 'roster' '1조' '2조'), (New-Patch 'groups' '1조' '2조')
    )
    $null = Invoke-Tool 'Propose' 2 'scope_missing' @('-Request',$initialRequest)
    Assert-True (-not (Test-Path -LiteralPath $journal)) '허용 파일이 없는데 상태를 썼습니다.'
    Write-Json $config $scope

    $inspect = Invoke-Tool 'Inspect' 0 '' @('-Target','SIM-0001')
    Assert-True ($inspect.scope -ceq 'synthetic-only' -and $inspect.target_id -ceq 'SIM-0001' -and
        $inspect.files[0].row.group -ceq '1조' -and $inspect.files[0].row.number -eq 2 -and
        $inspect.files[2].status -ceq 'target_missing') '대상과 실제 행 정보가 다릅니다.'
    $mixed = New-Request @((New-Patch 'roster' '1조' '2조'), (New-Patch 'groups' '1조' '2조' 'group' 'SIM-0002'))
    $blocked = Invoke-Tool 'Propose' 2 'target_mismatch' @('-Request',$mixed)
    Assert-True (-not $blocked.candidate_created -and -not (Test-Path -LiteralPath $caseFolder)) '다른 합성 번호로 후보를 만들었습니다.'
    $first = Invoke-Tool 'Propose' 0 '' @('-Request',$initialRequest)
    $f1Roster = Get-ReviewFile $first 'roster.csv'
    $f1Groups = Get-ReviewFile $first 'groups.tsv'
    $f1Badge = Get-ReviewFile $first 'badges.csv'
    $oldHash = Hash-File $f1Roster
    Assert-True ($first.state -ceq 'pending' -and $first.choices.Count -eq 3 -and @(Get-ChildItem -LiteralPath $journal -Filter '*.json').Count -eq 1) '후보를 먼저 검토해야 합니다.'
    Assert-True ((Hash-File (Get-ReviewFile $first 'review.json')) -ceq $first.digest) '검토본 식별값이 실제 보고서와 다릅니다.'
    $expectedBytes = [byte[]]($bom.GetPreamble() + $plain.GetBytes($table.Replace('SIM-0001,1조','SIM-0001,2조')))
    Assert-True ([Convert]::ToBase64String([IO.File]::ReadAllBytes($f1Roster)) -ceq [Convert]::ToBase64String($expectedBytes)) 'CSV의 바뀐 칸 외 바이트가 달라졌습니다.'
    $expectTsv = $assignments.Replace("SIM-0001`t1조","SIM-0001`t2조")
    Assert-True ([Convert]::ToBase64String([IO.File]::ReadAllBytes($f1Groups)) -ceq [Convert]::ToBase64String($plain.GetBytes($expectTsv))) 'TSV에서 줄끝, BOM 또는 다른 값이 바뀌었습니다.'
    Assert-True ((Hash-File $f1Badge) -ceq $badgeHash -and ($first.review.files.status -join ',') -ceq 'changed,changed,target_missing,unsupported,print,read-only,unverified,not-applicable') '파일별 실제 변경 및 미처리 이유가 다릅니다.'
    Assert-True ((Get-ChildItem -LiteralPath (Join-Path $root $first.folder) -Force).Count -eq 4 -and
        $first.review.files[2].candidate_created -and $first.review.files[2].reason -and
        -not $first.review.files[4].candidate_created -and $first.review.files[4].reason) '복사한 표와 생성하지 않은 항목을 구분해야 합니다.'
    $fileReview = $first.review.files[0]
    Assert-True ($fileReview.source_sha256 -ceq $sourceHash -and $fileReview.candidate_sha256 -ceq $oldHash -and
        $first.review.scope -ceq 'synthetic-only' -and $first.review.target_id -ceq 'SIM-0001' -and
        $fileReview.changes_from_base[0].id -ceq 'SIM-0001' -and $fileReview.changes_from_base[0].row -eq 2 -and $fileReview.changes_from_base[0].before -ceq '1조' -and
        $fileReview.candidate_counts.active -eq 1 -and $fileReview.candidate_counts.active_by_group.'2조' -eq 1) '파일 차이, 합계 또는 검증 해시가 다릅니다.'
    Assert-True (($first.review.routing.targets.role -join ',') -ceq '조장방,운영 담당' -and $first.review.routing.targets[0].reason -match '조별' -and
        $first.review.routing.state -ceq 'verified' -and $first.review.routing.delivery -ceq 'not_sent' -and
        $first.review.routing.approval -ceq 'separate') '알릴 곳 또는 발송 분리가 다릅니다.'
    Assert-True ((Invoke-Tool 'Status' 0 '').digest -ceq $first.digest) '미확정 상태에서 검토 파일이 바뀌었습니다.'

    $secondRequest = New-Request @((New-Patch 'groups' '2조' '4조'), (New-Patch 'roster' '2조' '4조'))
    $null = Invoke-Tool 'Propose' 2 'review_pending' @('-Request',$secondRequest)
    $other = New-Request @((New-Patch 'groups' '1조' '4조' 'group' 'SIM-0002'))
    $null = Invoke-Tool 'Revise' 2 'target_mismatch' ((Get-Choice $first) + @('-Request',$other))
    $null = Invoke-Tool 'Confirm' 2 'review_not_current' @('-Candidate',$first.candidate,'-Digest',('B' * 64))
    $second = Invoke-Tool 'Revise' 0 '' ((Get-Choice $first) + @('-Request',$secondRequest))
    Assert-True ($second.candidate -cne $first.candidate -and $second.review.previous_candidate -ceq $first.candidate -and
        $second.review.files[0].previous_sha256 -ceq $oldHash -and $second.review.files[0].changes_from_previous[0].before -ceq '2조' -and
        $second.review.files[0].changes_from_base[0].before -ceq '1조' -and (Hash-File $f1Roster) -ceq $oldHash) '수정 의견 반영과 이전 후보 보존이 다릅니다.'
    $null = Invoke-Tool 'Confirm' 2 'review_not_current' (Get-Choice $first)
    $null = Invoke-Tool 'Revise' 2 'review_not_current' ((Get-Choice $first) + @('-Request',$secondRequest))
    $confirmed = Invoke-Tool 'Confirm' 0 '' (Get-Choice $second)
    Assert-True ($confirmed.state -ceq 'confirmed' -and $confirmed.digest -ceq $second.digest -and $confirmed.delivery -ceq 'not_sent') '본 후보와 같은 파일이 확정 기록되어야 합니다.'
    $null = Invoke-Tool 'Confirm' 2 'review_not_current' (Get-Choice $second)
    Assert-True ((Invoke-Tool 'Status' 0 '').state -ceq 'confirmed') '확정 기록을 읽을 수 없습니다.'

    $same = New-Request @((New-Patch 'roster' '4조' '4조'))
    $third = Invoke-Tool 'Propose' 0 '' @('-Request',$same)
    Assert-True ($third.review.base_candidate -ceq $second.candidate -and $third.review.files[0].status -ceq 'unchanged' -and
        $third.review.files[0].changes_from_base.Count -eq 0) '직전 확정 기준에서 변경이 없음을 기록하지 못했습니다.'
    [IO.File]::WriteAllText((Get-ReviewFile $third 'groups.tsv'), '합성 변경', $plain)
    $cancelled = Invoke-Tool 'Cancel' 0 '' (Get-Choice $third)
    Assert-True ($cancelled.state -ceq 'cancelled' -and (Test-Path -LiteralPath (Get-ReviewFile $third 'review.json'))) '취소 후보를 보존하지 않았습니다.'
    $null = Invoke-Tool 'Confirm' 2 'review_not_current' (Get-Choice $third)
    $afterCancel = Invoke-Tool 'Status' 0 ''
    Assert-True ($afterCancel.state -ceq 'cancelled' -and $afterCancel.candidate -ceq $third.candidate -and
        $afterCancel.accepted.state -ceq 'confirmed' -and $afterCancel.accepted.candidate -ceq $second.candidate -and
        $afterCancel.accepted.digest -ceq $second.digest -and $afterCancel.accepted.review.files[0].changes_from_base[0].after -ceq '4조') '취소 상태에서 직전 확정본을 볼 수 없습니다.'
    Assert-True ((Invoke-Tool 'Inspect' 0 '' @('-Target','SIM-0001')).files[1].row.group -ceq '4조') '취소 뒤 확정 값이 사라졌습니다.'

    $status = New-Request @((New-Patch 'roster' '참가' '취소' 'status'), (New-Patch 'groups' '참가' '취소' 'status')) 'status' (Hash-File $chain) @($roles[1]) '연습 행사' '참가 취소'
    $fourth = Invoke-Tool 'Propose' 0 '' @('-Request',$status)
    Assert-True ($fourth.review.base_candidate -ceq $second.candidate -and $fourth.review.files[0].candidate_counts.active -eq 0) '취소 인원 합계 또는 확정 기준 재사용 오류입니다.'
    $latestFile = Get-ReviewFile $fourth 'roster.csv'
    [IO.File]::WriteAllText($latestFile, '합성 변경', $plain)
    $null = Invoke-Tool 'Confirm' 2 'candidate_changed' (Get-Choice $fourth)
    $null = Invoke-Tool 'Confirm' 2 'review_not_current' (Get-Choice $fourth)
    $invalidated = Invoke-Tool 'Status' 0 ''
    Assert-True ($invalidated.state -ceq 'invalidated' -and $invalidated.accepted.candidate -ceq $second.candidate -and
        $invalidated.accepted.review.target_id -ceq 'SIM-0001') '무효 후보와 앞선 확정본을 함께 찾을 수 없습니다.'
    $afterTamper = Invoke-Tool 'Inspect' 0 '' @('-Target','SIM-0001')
    Assert-True ($afterTamper.basis_candidate -ceq $second.candidate -and $afterTamper.files[0].row.group -ceq '4조') '무효화 뒤 원래 값으로 되돌아갔습니다.'
    $recovered = Invoke-Tool 'Propose' 0 '' @('-Request',$status,'-UseFreshSources')
    foreach ($name in @('roster.csv','groups.tsv')) {
        Assert-True ([IO.File]::ReadAllText((Get-ReviewFile $recovered $name)).Contains('4조')) '새 후보가 앞서 확정한 조를 되돌렸습니다.'
    }
    Assert-True ($recovered.review.base_candidate -ceq $second.candidate -and
        $recovered.review.files[1].changes_from_base[0].column -ceq 'status') '확정 값에서 상태만 바뀌어야 합니다.'
    $null = Invoke-Tool 'Cancel' 0 '' (Get-Choice $recovered)

    $waiting = Invoke-Tool 'Propose' 0 '' @('-Request',$status)
    $sourceOriginal = [IO.File]::ReadAllBytes($rosterFile)
    [IO.File]::WriteAllText($rosterFile, $table.Replace('1조','5조'), $bom)
    $null = Invoke-Tool 'Confirm' 2 'basis_changed' (Get-Choice $waiting)
    [IO.File]::WriteAllBytes($rosterFile, $sourceOriginal)
    $null = Invoke-Tool 'Confirm' 2 'review_not_current' (Get-Choice $waiting)

    $fromNew = Invoke-Tool 'Propose' 0 '' @('-Request',$status)
    [IO.File]::AppendAllText($chain, "`n연습 지침 갱신", $plain)
    $null = Invoke-Tool 'Confirm' 2 'basis_changed' (Get-Choice $fromNew)
    $null = Invoke-Tool 'Revise' 2 'review_not_current' ((Get-Choice $fromNew) + @('-Request',$secondRequest))
    [IO.File]::WriteAllText($chain, $chainText, $plain)

    $scopeReview = Invoke-Tool 'Propose' 0 '' @('-Request',$status)
    [IO.File]::AppendAllText($config, "`n", $plain)
    $null = Invoke-Tool 'Confirm' 2 'basis_changed' (Get-Choice $scopeReview)
    Write-Json $config $scope

    $manifestReview = Invoke-Tool 'Propose' 0 '' @('-Request',$status)
    [IO.File]::AppendAllText((Get-ReviewFile $manifestReview 'review.json'), "`n", $plain)
    $null = Invoke-Tool 'Confirm' 2 'candidate_changed' (Get-Choice $manifestReview)

    $unknownScope = $scope.Clone()
    $unknownScope.routing_source = 'unverified'
    Write-Json $config $unknownScope
    $unverifiedRequest = New-Request @((New-Patch 'roster' '1조' '2조')) 'group' '' @()
    $unknown = Invoke-Tool 'Propose' 0 '' @('-Request',$unverifiedRequest,'-UseFreshSources')
    Assert-True ($unknown.review.routing.source -ceq 'unverified' -and $unknown.review.routing.targets.Count -eq 0 -and
        $unknown.review.routing.state -ceq 'needs_confirmation' -and $unknown.review.routing.delivery -ceq 'not_sent' -and
        -not $unknown.review.base_candidate) '새 기준과 확인하지 못한 알릴 곳의 처리가 다릅니다.'
    $null = Invoke-Tool 'Cancel' 0 '' (Get-Choice $unknown)
    $forbiddenRecipients = New-Request @((New-Patch 'roster' '1조' '2조')) 'group' '' $roles
    $null = Invoke-Tool 'Propose' 2 'request_invalid' @('-Request',$forbiddenRecipients,'-UseFreshSources')
    # 이후 검증은 승인 범위가 달라진 별도 기준에서 실행합니다.
    $scope.files = @($scope.files | Where-Object { $_.id -cne 'lodging' })
    Write-Json $config $scope

    $uncheckedRoutes = @(
        @{ targets = @(@{ role = '가상 역할'; kind = 'room'; reason = 'group-count' }); work = '연습 행사'; change = '조 변경' },
        @{ targets = @(($roles[0] + @{}), $roles[1]); work = '연습 행사'; change = '조 변경' },
        @{ targets = @($roles[1], $roles[0]); work = '연습 행사'; change = '조 변경' },
        @{ targets = $roles; work = '연습 행사'; change = '참가 취소' },
        @{ targets = $roles; work = '가상 행사'; change = '조 변경' },
        @{ targets = $roles; work = ''; change = '' }
    )
    $uncheckedRoutes[1].targets[0].kind = 'person'
    foreach ($route in $uncheckedRoutes) {
        $request = New-Request @((New-Patch 'roster' '1조' '2조')) 'group' (Hash-File $chain) $route.targets $route.work $route.change
        $unchecked = Invoke-Tool 'Propose' 0 '' @('-Request',$request,'-UseFreshSources')
        Assert-True ($unchecked.review.routing.state -ceq 'needs_confirmation' -and
            $unchecked.review.routing.targets.Count -eq 0) '근거와 다른 알릴 곳이 검토 기록에 기록됐습니다.'
        $null = Invoke-Tool 'Cancel' 0 '' (Get-Choice $unchecked)
    }
    [IO.File]::WriteAllText($chain, ($chainText + "`n" + $chainText), $plain)
    $ambiguousRoute = New-Request @((New-Patch 'roster' '1조' '2조'))
    $unchecked = Invoke-Tool 'Propose' 0 '' @('-Request',$ambiguousRoute,'-UseFreshSources')
    Assert-True ($unchecked.review.routing.state -ceq 'needs_confirmation' -and $unchecked.review.routing.targets.Count -eq 0) '같은 이름의 업무가 두 개 있는데 알릴 곳을 확정했습니다.'
    $null = Invoke-Tool 'Cancel' 0 '' (Get-Choice $unchecked)
    [IO.File]::WriteAllText($chain, $chainText, $plain)

    $exampleFolder = Join-Path $root '지식/양식'
    $null = [IO.Directory]::CreateDirectory($exampleFolder)
    $example = Join-Path $exampleFolder '연쇄순서_예시.md'
    $personal = Join-Path (Join-Path $root '내설정') '연쇄순서.md'
    [IO.File]::WriteAllText($example, $chainText, $plain)
    $exampleRequest = New-Request @((New-Patch 'roster' '1조' '2조')) 'group' (Hash-File $example)
    $exampleScope = $scope.Clone()
    $exampleScope.routing_source = 'example'
    Write-Json $config $exampleScope
    $null = Invoke-Tool 'Propose' 2 'routing_basis_changed' @('-Request',$exampleRequest,'-UseFreshSources')
    [IO.File]::Delete($chain)
    $exampleCandidate = Invoke-Tool 'Propose' 0 '' @('-Request',$exampleRequest,'-UseFreshSources')
    Assert-True ($exampleCandidate.review.routing.state -ceq 'verified') '예시 표의 확인 경로가 작동하지 않습니다.'
    $newChain = $chainText.Replace('조장방', '가상 진행방')
    [IO.File]::WriteAllText($chain, $newChain, $plain)
    $null = Invoke-Tool 'Confirm' 2 'routing_basis_changed' (Get-Choice $exampleCandidate)
    $null = Invoke-Tool 'Confirm' 2 'review_not_current' (Get-Choice $exampleCandidate)
    Write-Json $config $scope
    $newRoles = @(@{ role = '가상 진행방'; kind = 'room'; reason = 'group-count' }, $roles[1])
    $newRequest = New-Request @((New-Patch 'roster' '1조' '2조')) 'group' (Hash-File $chain) $newRoles
    $newCandidate = Invoke-Tool 'Propose' 0 '' @('-Request',$newRequest,'-UseFreshSources')
    Assert-True ($newCandidate.review.routing.source -ceq 'institution' -and $newCandidate.review.routing.state -ceq 'verified' -and
        $newCandidate.review.routing.targets[0].role -ceq '가상 진행방') '새 우선순위로 알릴 곳을 다시 검토하지 않았습니다.'
    $newApproval = Invoke-Tool 'Confirm' 0 '' (Get-Choice $newCandidate)
    Assert-True ($newApproval.candidate -ceq $newCandidate.candidate -and $newApproval.state -ceq 'confirmed') '바뀐 기준을 검토한 새 후보를 확정하지 못했습니다.'
    [IO.File]::Delete($chain)
    Write-Json $config $exampleScope
    $exampleCandidate = Invoke-Tool 'Propose' 0 '' @('-Request',$exampleRequest,'-UseFreshSources')
    [IO.File]::WriteAllText($personal, $chainText, $plain)
    $null = Invoke-Tool 'Confirm' 2 'routing_basis_changed' (Get-Choice $exampleCandidate)
    $personalScope = $scope.Clone()
    $personalScope.routing_source = 'personal'
    Write-Json $config $personalScope
    $personalCandidate = Invoke-Tool 'Propose' 0 '' @('-Request',$exampleRequest,'-UseFreshSources')
    Assert-True ($personalCandidate.review.routing.source -ceq 'personal') '개인 연쇄 순서가 선택되지 않았습니다.'
    [IO.File]::WriteAllText($chain, $chainText, $plain)
    $null = Invoke-Tool 'Confirm' 2 'routing_basis_changed' (Get-Choice $personalCandidate)
    [IO.File]::Delete($personal)
    $scope.files = @($scope.files | Where-Object { $_.id -cne 'consultation' })
    Write-Json $config $scope

    $proposalCount = @(Get-ChildItem -LiteralPath $caseFolder -Directory).Count
    $attempts = @(
        @{ code = 'value_changed'; patches = @((New-Patch 'roster' '8조' '3조')) },
        @{ code = 'target_missing'; patches = @((New-Patch 'roster' '1조' '3조' 'group' 'SIM-0099')) },
        @{ code = 'ambiguous_patch'; patches = @((New-Patch 'roster' '1조' '2조'), (New-Patch 'roster' '1조' '3조')) },
        @{ code = 'request_invalid'; patches = @((New-Patch '..\roster' '1조' '3조')) },
        @{ code = 'request_invalid'; patches = @((New-Patch 'slides' '1조' '3조')) },
        @{ code = 'request_invalid'; patches = @((New-Patch 'roster' '1조' '=3+1')) },
        @{ code = 'request_invalid'; patches = @((New-Patch 'roster' '1조' '3조' 'group' '가상 이름')) },
        @{ code = 'request_invalid'; patches = @((New-Patch 'unapproved' '1조' '3조')) }
    )
    foreach ($invalid in $attempts) {
        $badRequest = New-Request $invalid.patches
        $blocked = Invoke-Tool 'Propose' 2 $invalid.code @('-Request',$badRequest,'-UseFreshSources')
        Assert-True (-not ($blocked | ConvertTo-Json -Depth 8 -Compress).Contains('가상 이름')) '잘못 넘긴 값이 노출됐습니다.'
        if ($invalid.code -ceq 'target_missing') {
            Assert-True (-not $blocked.candidate_created -and $blocked.files[0].status -ceq 'target_missing' -and
                $blocked.files[0].reason) '대상이 없어서 후보를 만들지 못한 이유가 빠졌습니다.'
        }
    }
    $null = Invoke-Tool 'Propose' 2 'invalid_arguments' @('-Request','../anything','-UseFreshSources')
    $null = Invoke-Tool 'Propose' 2 'unsafe_path' @('-Request',$initialRequest) (Join-Path $root '../outside')
    $routingUnknown = New-Request @((New-Patch 'roster' '1조' '2조')) 'group' ('A' * 64)
    $null = Invoke-Tool 'Propose' 2 'request_invalid' @('-Request',$routingUnknown,'-UseFreshSources')
    $realScope = $scope.Clone()
    $realScope.scope = 'originals'
    Write-Json $config $realScope
    $null = Invoke-Tool 'Propose' 2 'scope_invalid' @('-Request',$initialRequest,'-UseFreshSources')
    Write-Json $config $scope
    [IO.File]::AppendAllText($rosterFile, "SIM-0001,1조,참가`r`n", $plain)
    $null = Invoke-Tool 'Propose' 2 'ambiguous_target' @('-Request',$initialRequest,'-UseFreshSources')
    [IO.File]::WriteAllText($rosterFile, "id,group,status,연락처`nSIM-0001,1조,참가,비공개표식", $plain)
    $private = Invoke-Tool 'Propose' 2 'unsupported_table' @('-Request',$initialRequest,'-UseFreshSources')
    Assert-True (-not ($private | ConvertTo-Json -Depth 8 -Compress).Contains('비공개표식')) '지원하지 않는 표의 값이 출력됐습니다.'
    [IO.File]::WriteAllBytes($rosterFile, [byte[]](255,254,0,0))
    $null = Invoke-Tool 'Propose' 2 'invalid_utf8' @('-Request',$initialRequest,'-UseFreshSources')
    [IO.File]::WriteAllBytes($rosterFile, $sourceOriginal)
    [IO.File]::WriteAllText($assignFile, "id`tgroup`tstatus`nSIM-0001`t1조`t가상 오류", $plain)
    $invalidTsv = Invoke-Tool 'Propose' 2 'unsupported_table' @('-Request',$initialRequest,'-UseFreshSources')
    Assert-True (-not $invalidTsv.candidate_created -and $invalidTsv.files[0].status -ceq 'not_created' -and
        $invalidTsv.files[1].id -ceq 'groups' -and $invalidTsv.files[1].status -ceq 'format_failed' -and
        $invalidTsv.files[1].reason -and $invalidTsv.files[2].status -ceq 'target_missing') 'TSV 형식 실패와 다른 파일의 후보 미생성 사유를 구분해야 합니다.'
    $invalidInspect = Invoke-Tool 'Inspect' 0 '' @('-Target','SIM-0001','-UseFreshSources')
    Assert-True ($invalidInspect.files[0].found -and $invalidInspect.files[1].status -ceq 'format_failed') '읽기 전용 확인에서 정상 표와 형식 실패를 구분해야 합니다.'
    [IO.File]::Delete($badgeFile)
    foreach ($action in @('Propose', 'Inspect')) {
        $options = @('-Request', $initialRequest, '-UseFreshSources')
        if ($action -ceq 'Inspect') { $options = @('-Target', 'SIM-0001', '-UseFreshSources') }
        $mixedErrors = Invoke-Tool $action 2 'approved_source_missing' $options
        Assert-True (($mixedErrors.files.id -join ',') -ceq ($scope.files.id -join ',') -and
            ($mixedErrors.files.status -join ',') -ceq 'not_created,format_failed,source_unavailable,unsupported,print,read-only' -and
            ($mixedErrors.files[0..2].name -join ',') -ceq 'roster.csv,groups.tsv,badges.csv' -and
            $mixedErrors.files[1].code -ceq 'unsupported_table' -and $mixedErrors.files[2].code -ceq 'approved_source_missing' -and
            @($mixedErrors.files | Where-Object { -not $_.reason -or $_.candidate_created }).Count -eq 0) "$action 혼합 오류에 파일별 사유가 빠졌습니다."
    }
    [IO.File]::Delete($assignFile)
    foreach ($action in @('Propose', 'Inspect')) {
        $options = @('-Request', $initialRequest, '-UseFreshSources')
        if ($action -ceq 'Inspect') { $options = @('-Target', 'SIM-0001', '-UseFreshSources') }
        $missing = Invoke-Tool $action 2 'approved_source_missing' $options
        Assert-True (($missing.files.id -join ',') -ceq ($scope.files.id -join ',') -and
            $missing.files[0].status -ceq 'not_created' -and
            ($missing.files[1..2].code -join ',') -ceq 'approved_source_missing,approved_source_missing' -and
            @($missing.files | Where-Object { -not $_.reason -or $_.candidate_created }).Count -eq 0) "$action 입력 두 개가 누락된 경우 파일별 사유가 빠졌습니다."
    }
    [IO.File]::WriteAllText($assignFile, $assignments, $plain)
    [IO.File]::WriteAllText($badgeFile, "id,group,status`nSIM-0003,3조,취소`n", $plain)
    $lock = [IO.File]::Open($rosterFile, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try { $null = Invoke-Tool 'Propose' 2 'file_busy_or_unreadable' @('-Request',$initialRequest,'-UseFreshSources') }
    finally { $lock.Dispose() }
    $lock = [IO.File]::Open((Join-Path $journal 'write.lock'), [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try { $null = Invoke-Tool 'Propose' 2 'case_busy' @('-Request',$initialRequest,'-UseFreshSources') }
    finally { $lock.Dispose() }

    [IO.Directory]::Move($inputFolder, (Join-Path $root 'moved'))
    $linkType = 'SymbolicLink'
    if ($env:OS -eq 'Windows_NT') { $linkType = 'Junction' }
    $null = New-Item -ItemType $linkType -Path $inputFolder -Target (Join-Path $root 'moved')
    try { $null = Invoke-Tool 'Propose' 2 'unsafe_path' @('-Request',$initialRequest,'-UseFreshSources') }
    finally { Remove-TestLink $inputFolder }
    [IO.Directory]::Move((Join-Path $root 'moved'), $inputFolder)

    [IO.Directory]::Move($caseFolder, (Join-Path $root 'moved-output'))
    $null = New-Item -ItemType $linkType -Path $caseFolder -Target (Join-Path $root 'moved-output')
    try { $null = Invoke-Tool 'Propose' 2 'unsafe_path' @('-Request',$initialRequest,'-UseFreshSources') }
    finally { Remove-TestLink $caseFolder }
    [IO.Directory]::Move((Join-Path $root 'moved-output'), $caseFolder)
    Assert-True (@(Get-ChildItem -LiteralPath $caseFolder -Directory).Count -eq $proposalCount) '차단된 요청이 후보를 새로 만들었습니다.'
    Assert-True ((Hash-File $rosterFile) -ceq $sourceHash -and (Hash-File $assignFile) -ceq $assignmentHash -and
        (Hash-File $badgeFile) -ceq $badgeHash -and (Hash-File $f1Roster) -ceq $oldHash) '원본이나 이전 후보가 달라졌습니다.'

    $rolesIndented = $chainText -replace '(?m)^\| (조장방|운영 담당)', '    | $1'
    $orderIndented = $chainText -replace '(?m)^\| 조 변경', "`t| 조 변경"
    $wrongKind = $chainText.Replace('| 조장방 | 방 |', '| 조장방 | 사람 |')
    $wrongOrder = $chainText.Replace('조장방, 운영 담당', '운영 담당, 조장방')
    $routingCases = @(
        @{ label = '닫힌 주석'; body = "<!--`n$chainText`n-->"; verify = $false }
        @{ label = '열린 주석'; body = "<!--`n$chainText"; verify = $false }
        @{ label = '주석이 닫히는 줄'; body = ("<!--`n--> " + $chainText); verify = $false }
        @{ label = '정상 본문 앞뒤 주석'; body = "<!--`n$chainText`n-->`n$chainText`n<!--`n$chainText"; verify = $true }
        @{ label = '한 줄 주석 뒤 정상 본문'; body = "<!-- 예시 -->`n$chainText"; verify = $true }
        @{ label = '한 줄 주석 뒤 다시 연 주석'; body = "<!-- 첫 안내 --> <!-- 예시`n$chainText`n-->"; verify = $false }
        @{ label = '여러 줄 주석을 닫자마자 다시 연 주석'; body = "<!--`n첫 안내`n--> <!-- 예시`n$chainText`n-->"; verify = $false }
        @{ label = '연속 주석 뒤 실제 본문'; body = "<!-- 시작 --> <!-- 중간 --> <!-- 예시`n$chainText`n-->`n$chainText"; verify = $true }
        @{ label = '백틱 울타리'; body = ('```markdown' + "`n$chainText`n" + '```'); verify = $false }
        @{ label = '물결표 울타리'; body = "   ~~~~ markdown`n$chainText`n~~~~"; verify = $false }
        @{ label = '닫히지 않은 울타리'; body = ('```markdown' + "`n$chainText"); verify = $false }
        @{ label = '울타리 길이와 문자 및 닫는 줄'; body = ('````markdown' + "`n~~~`n" + '```' + "`n" + '```` 아직 예시' + "`n$chainText"); verify = $false }
        @{ label = '울타리 내부 주석 표식과 닫힌 뒤 본문'; body = "~~~markdown`n<!--`n$chainText`n~~~~`n$chainText"; verify = $true }
        @{ label = '주석 내부 울타리와 닫힌 뒤 본문'; body = ('<!--' + "`n" + '```' + "`n$chainText`n-->`n$chainText"); verify = $true }
        @{ label = '인용'; body = ($chainText -replace '(?m)^', '> '); verify = $false }
        @{ label = '인용 안 열린 주석 뒤 정상 본문'; body = "> <!--`n> 예시`n`n$chainText"; verify = $true }
        @{ label = '들여쓴 대상'; body = $rolesIndented; verify = $false }
        @{ label = '탭으로 들여쓴 순서'; body = $orderIndented; verify = $false }
        @{ label = '원시 HTML 블록'; body = "<pre>`n`n$chainText`n</pre>"; verify = $false }
        @{ label = '빈 줄이 든 숨은 블록'; body = "<div hidden>`n`n$chainText`n</div>"; verify = $false }
        @{ label = 'HTML 다음 실제 본문'; body = "<div hidden>`n`n$chainText`n</div>`n`n$chainText"; verify = $true }
        @{ label = '주석 속 닫는 태그'; body = "<div hidden>`n<!-- </div> -->`n`n$chainText`n</div>"; verify = $false }
        @{ label = '인라인에서 시작한 숨은 블록'; body = "안내 <div hidden>`n`n$chainText`n</div>"; verify = $false }
        @{ label = '속성 속 닫는 태그'; body = "<div hidden>`n<span title='</div>'>`n`n$chainText`n</span></div>"; verify = $false }
        @{ label = 'HTML 예시와 실제 자료가 같은 이름'; body = "<samp>`n`n$chainText`n</samp>`n`n$chainText"; verify = $true }
        @{ label = '빈 줄 없이 닫힌 HTML'; body = "<div>예시</div>`n$chainText"; verify = $false }
        @{ label = '같은 줄에서 닫고 연 HTML'; body = "<div>첫 예시</div><div hidden>`n`n$chainText`n</div>"; verify = $false }
        @{ label = '숨은 HTML 태그 앞의 역슬래시'; body = "<div hidden>\<div>예시</div>`n`n$chainText`n</div>"; verify = $false }
        @{ label = '닫힌 HTML 뒤 역슬래시와 숨은 블록'; body = "<div>첫 예시</div>\<div hidden>`n`n$chainText`n</div>"; verify = $false }
        @{ label = '닫힌 HTML 뒤 인라인 표식과 숨은 블록'; body = ('<div>첫 예시</div> `<div hidden>`' + "`n`n$chainText`n</div>"); verify = $false }
        @{ label = '주석 뒤 역슬래시와 숨은 블록'; body = "<!-- 예시 --> \<div hidden>`n`n$chainText`n</div>"; verify = $false }
        @{ label = '이어지는 예시 블록 뒤 정상 표'; body = "<div>첫 예시</div>`n<div>둘째 예시</div>`n`n$chainText"; verify = $true }
        @{ label = '예시 블록과 주석 뒤 정상 표'; body = "<div>예시</div>`n<!-- 주석 -->`n`n$chainText"; verify = $true }
        @{ label = '중첩 블록 뒤 정상 표'; body = "<div><p>예시</p></div>`n`n$chainText"; verify = $true }
        @{ label = '여러 줄 주석이 든 블록 뒤 정상 표'; body = "<div><!-- 예시`n</div> -->`n</div>`n`n$chainText"; verify = $true }
        @{ label = '인라인 HTML 설명과 정상 표'; body = "<samp>예시</samp>`n$chainText"; verify = $true }
        @{ label = '인라인 서식과 정상 표'; body = $chainText.Replace('## 알릴 곳', "단순 <em><strong>강조</strong></em>입니다.`n`n## 알릴 곳"); verify = $true }
        @{ label = '종류는 실제 본문과 대조'; body = "$wrongKind`n<!--`n$chainText`n-->"; verify = $false }
        @{ label = '순서는 실제 본문과 대조'; body = "$wrongOrder`n~~~`n$chainText`n~~~"; verify = $false }
        @{ label = '인용 안내 아래 정상 표'; body = $chainText.Replace('## 알릴 곳', "## 알릴 곳`n`n> 참고 안내`n"); verify = $true }
        @{ label = '본문에 인용한 주석 표식'; body = $chainText.Replace('## 알릴 곳', ('`<!--`는 예시 표식입니다.' + "`n`n## 알릴 곳")); verify = $true }
    )
    $variedRouting = $chainText.Replace('## 업무: 연습 행사', "   ##`t업무: 연습 행사 ##`t")
    $variedRouting = $variedRouting.Replace('## 변경 종류별 알릴 곳', '  ### 변경 종류별 알릴 곳 #')
    $routingCases += @(
        @{ label = '업무와 표 제목의 Markdown 변형'; body = $variedRouting; verify = $true }
        @{ label = '제목 변형의 중복 업무'; body = "$chainText`n`n$variedRouting"; verify = $false }
        @{ label = '제목 변형의 중복 표'; body = "$chainText`n`n  ###`t변경 종류별 알릴 곳 ##"; verify = $false }
    )
    foreach ($scenario in $routingCases) {
        [IO.File]::WriteAllText($chain, $scenario.body, $plain)
        $request = New-Request @((New-Patch 'roster' '1조' '2조'))
        $proposal = Invoke-Tool 'Propose' 0 '' @('-Request', $request, '-UseFreshSources')
        $routing = $proposal.review.routing
        if ($scenario.verify) {
            Assert-True ($routing.state -ceq 'verified' -and ($routing.targets.role -join ',') -ceq '조장방,운영 담당' -and
                ($routing.targets.kind -join ',') -ceq 'room,person') "$($scenario.label)에서 실제 본문 근거를 확인하지 못했습니다."
        }
        else {
            Assert-True ($routing.state -ceq 'needs_confirmation' -and $routing.targets.Count -eq 0) "$($scenario.label)을 알림 근거로 사용했습니다."
        }
        $null = Invoke-Tool 'Cancel' 0 '' (Get-Choice $proposal)
    }
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $root '결과/공지'))) '공지 관련 결과가 생겼습니다.'
    Write-Output "명단 변경 연습 시험 통과 (도구 호출 $script:calls 건)."
}
finally {
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
}
