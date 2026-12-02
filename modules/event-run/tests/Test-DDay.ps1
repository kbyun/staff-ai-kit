$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
$engine = (Get-Process -Id $PID).Path
$tool = Join-Path (Split-Path $PSScriptRoot) 'skills/staff-event-prep/dday.ps1'

function Assert-True($Condition, $Message) { if (!$Condition) { throw $Message } }
function Invoke-DDay($Expected, [string[]]$Arguments) {
    $output = & $engine -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $tool @Arguments 2>&1
    if ($LASTEXITCODE -ne $Expected) { throw "행사 날짜 시험 종료 코드가 다릅니다: $LASTEXITCODE`n$($output -join "`n")" }
    return $output -join "`n"
}

$report = Invoke-DDay 0 @('-Start', '2027-01-08', '-End', '2027-01-10', '-Offsets', 'D-14,D0,끝+3,D+1')
Assert-True ($report -match '\| D-14 \| 2026-12-25 \| 금 \|') '해를 넘는 D-14 날짜가 다릅니다.'
Assert-True ($report -match '\| D0 \| 2027-01-08 \| 금 \|') '행사 첫날 날짜가 다릅니다.'
Assert-True ($report -match '\| 끝\+3 \| 2027-01-13 \| 수 \|') '행사 마지막 날 기준 계산이 다릅니다.'
Assert-True ($report -match '\| D\+1 \| 2027-01-09 \| 토 \| 주말') '주말을 표시하지 못했습니다.'
$leap = Invoke-DDay 0 @('-Start', '2028-03-01', '-Offsets', 'D-1,끝')
Assert-True ($leap -match '\| D-1 \| 2028-02-29 \| 화 \|' -and $leap -match '\| 끝 \| 2028-03-01') '윤년 또는 마지막 날 기본값이 다릅니다.'
$today = (Get-Date).Date
$pastDay = $today.AddDays(-1).ToString('yyyy-MM-dd')
$past = Invoke-DDay 0 @('-Start', $pastDay, '-Offsets', 'D0,D+1')
Assert-True ($past -match '\| D0 \|[^\r\n]*지난 날짜' -and $past -match '\| D\+1 \|[^\r\n]*오늘') '지난 날짜와 오늘 표시가 다릅니다.'
$invalid = Invoke-DDay 2 @('-Start', '2027-02-30', '-Offsets', 'D0')
Assert-True ($invalid -match '날짜를 읽지 못했습니다') '잘못된 날짜를 막지 못했습니다.'
$reversed = Invoke-DDay 2 @('-Start', '2027-01-10', '-End', '2027-01-08', '-Offsets', 'D0')
Assert-True ($reversed -match '마지막 날이 첫날보다 앞섭니다') '끝이 시작보다 이른 날짜를 막지 못했습니다.'
$badOffset = Invoke-DDay 1 @('-Start', '2027-01-08', '-Offsets', 'D0,다음달')
Assert-True ($badOffset -match '읽지 못한 시점: 다음달') '알 수 없는 시점을 알리지 않았습니다.'
$empty = Invoke-DDay 2 @('-Start', '2027-01-08', '-Offsets', ',,')
Assert-True ($empty -match '계산할 시점이 없습니다' -and $empty -notmatch '\| 시점 \|') '빈 시점 목록을 오류로 처리하지 않았습니다.'
$allBad = Invoke-DDay 2 @('-Start', '2027-01-08', '-Offsets', '다음달,아침')
Assert-True ($allBad -match '계산할 시점이 없습니다' -and $allBad -match '읽지 못한 시점: 다음달, 아침') '모두 잘못된 시점을 오류로 처리하지 않았습니다.'
$module = Get-Content -LiteralPath (Join-Path (Split-Path $PSScriptRoot) 'module.json') -Raw -Encoding UTF8 | ConvertFrom-Json
Assert-True ($module.org_files -contains '체크리스트/') '행사 모듈의 기관 체크리스트 폴더 표기가 빠졌습니다.'
Write-Host '행사 날짜 도구: 연도 경계, 첫날과 마지막 날, 주말, 윤년, 오늘과 지난 날짜, 시점 0건 오류, 체크리스트 폴더 시험 통과.'
