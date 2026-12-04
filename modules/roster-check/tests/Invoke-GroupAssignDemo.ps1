# 조 배정 한 바퀴 시운전: 연습 자료 → Plan → Draft → Revise(맞바꾸기) → Status → Confirm.
# 지어낸 연습 자료만 씁니다. Windows PowerShell 5.1 에서 이렇게 실행합니다.
#   powershell -NoProfile -ExecutionPolicy Bypass -File modules\roster-check\tests\Invoke-GroupAssignDemo.ps1
# -Keep 을 붙이면 결과 폴더를 지우지 않고 위치를 알려 줍니다.
param([switch]$Keep)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
$tool = Join-Path (Split-Path $PSScriptRoot) 'skills/staff-group-assign/group-assign.ps1'
$engine = (Get-Process -Id $PID).Path
$tempBase = [IO.Path]::GetTempPath()
if ($tempBase.StartsWith('/var/')) { $tempBase = '/private' + $tempBase }
$work = Join-Path $tempBase ('조배정시운전-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$null = [IO.Directory]::CreateDirectory($work)

function Step([string]$Action, [string[]]$Options = @()) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $output = & $engine -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $tool -Action $Action -WorkDir $work @Options 2>&1
    $code = $LASTEXITCODE
    $watch.Stop()
    $text = (@($output) | ForEach-Object { [string]$_ }) -join "`n"
    if ($code -ne 0) { throw ("{0} 실패(종료 코드 {1}): {2}" -f $Action, $code, $text) }
    Write-Host ('[{0}] {1:N1}초' -f $Action, $watch.Elapsed.TotalSeconds)
    return ($text | ConvertFrom-Json)
}

$ok = $false
try {
    $sample = Step 'Sample'
    $common = @('-Round', '연습', '-Roster', $sample.roster, '-Leaders', $sample.leaders, '-EventDate', $sample.event_date)
    $plan = Step 'Plan' $common
    Write-Output ('  참가 {0}명, 제외 {1}명, 추천 조 수 {2}' -f $plan.roster.participants, $plan.roster.excluded, $plan.recommendation.groups)
    $draft = Step 'Draft' ($common + @('-Groups', $plan.recommendation.groups))
    Write-Output ('  {0}: 조 {1}개, 기준 어긋남 {2}줄(피할 수 없음 {3})' -f $draft.version, @($draft.groups).Count, @($draft.violations).Count, @($draft.violations | Where-Object { $_.kind -eq 'unavoidable' }).Count)
    # 1조의 첫 사람과 2조의 첫 사람을 맞바꿉니다.
    $first = @($draft.groups | Where-Object { $_.group -eq 1 })[0]
    $second = @($draft.groups | Where-Object { $_.group -eq 2 })[0]
    $a = ($first.members[0] -replace '\(.*\z', '')
    $b = ($second.members[0] -replace '\(.*\z', '')
    $requestDir = Join-Path (Join-Path (Join-Path (Join-Path $work '결과') '조배정') '연습') '요청'
    $null = [IO.Directory]::CreateDirectory($requestDir)
    $json = '{{"changes":[{{"op":"swap","a":{{"group":1,"name":"{0}"}},"b":{{"group":2,"name":"{1}"}}}}]}}' -f $a, $b
    [IO.File]::WriteAllText((Join-Path $requestDir 'swap-1.json'), $json, (New-Object Text.UTF8Encoding($false)))
    $revise = Step 'Revise' @('-Round', '연습', '-Version', $draft.version, '-Digest', $draft.digest, '-Request', 'swap-1')
    Write-Output ('  {0}: 옮긴 사람 {1}명, 생긴 어긋남 {2}줄, 없어진 어긋남 {3}줄' -f $revise.version, @($revise.changes.moved).Count, @($revise.changes.new_violations).Count, @($revise.changes.resolved_violations).Count)
    $status = Step 'Status' @('-Round', '연습')
    Write-Output ('  상태 {0}, 버전 {1}, 기준 파일 {2}' -f $status.state, $status.version, $status.basis)
    $confirm = Step 'Confirm' @('-Round', '연습', '-Version', $revise.version, '-Digest', $revise.digest)
    Write-Output ('  확정 {0}, 알림 초안 후보 {1}, 보낸 것 없음({2})' -f $confirm.version, $confirm.notice_draft, $confirm.delivery)
    $ok = $true
    Write-Output '조 배정 시운전 통과.'
}
finally {
    if ($Keep -or -not $ok) { Write-Output ('결과 폴더: ' + $work) }
    else { Remove-Item -LiteralPath $work -Recurse -Force }
}
