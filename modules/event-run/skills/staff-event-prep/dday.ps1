# 행사 D-날짜를 달력 날짜와 요일로 바꿔 줍니다. 파일은 바꾸지 않습니다.
# 예: powershell -NoProfile -ExecutionPolicy Bypass -File dday.ps1 -Start 2027-01-08 -End 2027-01-10 -Offsets "D-14,D0,끝+3"
param(
    [Parameter(Mandatory = $true)][string]$Start,
    [string]$End,
    [Parameter(Mandatory = $true)][string]$Offsets
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }

function ConvertTo-Day([string]$Text) {
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $result = [datetime]::MinValue
    $ok = [datetime]::TryParseExact($Text.Trim(), 'yyyy-MM-dd', $culture, [System.Globalization.DateTimeStyles]::None, [ref]$result)
    if (-not $ok) {
        Write-Output ("날짜를 읽지 못했습니다: {0} (예: 2027-01-08)" -f $Text)
        exit 2
    }
    return $result
}

$weekdays = @('일', '월', '화', '수', '목', '금', '토')
$first = ConvertTo-Day $Start
if ($End) { $last = ConvertTo-Day $End } else { $last = $first }
if ($last -lt $first) {
    Write-Output '마지막 날이 첫날보다 앞섭니다.'
    exit 2
}

$today = (Get-Date).Date
$rows = @()
$bad = @()
foreach ($raw in ($Offsets -split '[,|]')) {
    $item = ($raw -replace '\s', '')
    if (-not $item) { continue }
    if ($item -match '^[Dd]([+-]\d+)?$') {
        $n = 0
        if ($Matches[1]) { $n = [int]$Matches[1] }
        $day = $first.AddDays($n)
    }
    elseif ($item -match '^[Dd]-?0$') {
        $day = $first
    }
    elseif ($item -match '^끝([+-]\d+)?$') {
        $n = 0
        if ($Matches[1]) { $n = [int]$Matches[1] }
        $day = $last.AddDays($n)
    }
    else {
        $bad += $item
        continue
    }
    $marks = @()
    if ($day.DayOfWeek -eq [DayOfWeek]::Saturday -or $day.DayOfWeek -eq [DayOfWeek]::Sunday) { $marks += '주말' }
    if ($day -lt $today) { $marks += '지난 날짜' }
    elseif ($day -eq $today) { $marks += '오늘' }
    $rows += [pscustomobject]@{ Item = $item; Day = $day; Marks = ($marks -join ', ') }
}

if ($rows.Count -eq 0) {
    Write-Output '계산할 시점이 없습니다. D-7, D0, 끝+3처럼 적어 주세요.'
    if ($bad.Count -gt 0) { Write-Output ("읽지 못한 시점: {0}" -f ($bad -join ', ')) }
    exit 2
}

Write-Output ("오늘: {0} ({1})" -f $today.ToString('yyyy-MM-dd'), $weekdays[[int]$today.DayOfWeek])
Write-Output ("첫날: {0} ({1}) / 마지막 날: {2} ({3})" -f $first.ToString('yyyy-MM-dd'), $weekdays[[int]$first.DayOfWeek], $last.ToString('yyyy-MM-dd'), $weekdays[[int]$last.DayOfWeek])
Write-Output ''
Write-Output '| 시점 | 날짜 | 요일 | 표시 |'
Write-Output '|---|---|---|---|'

foreach ($r in ($rows | Sort-Object Day, Item -Unique)) {
    Write-Output ("| {0} | {1} | {2} | {3} |" -f $r.Item, $r.Day.ToString('yyyy-MM-dd'), $weekdays[[int]$r.Day.DayOfWeek], $r.Marks)
}

if ($bad.Count -gt 0) {
    Write-Output ''
    Write-Output ("읽지 못한 시점: {0}" -f ($bad -join ', '))
    exit 1
}
exit 0
