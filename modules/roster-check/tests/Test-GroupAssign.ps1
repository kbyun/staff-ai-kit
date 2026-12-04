# 조 배정 도구(group-assign.ps1) 자동 시험. 지어낸 자료만 씁니다.
# 맥 pwsh 와 Windows PowerShell 5.1 에서 돌게 썼습니다. 끝나면 임시 폴더를 지웁니다.
$ErrorActionPreference = 'Stop'
$testsDir = $PSScriptRoot
$toolPath = Join-Path (Split-Path $testsDir) 'skills/staff-group-assign/group-assign.ps1'
. (Join-Path $testsDir 'New-GroupFixtures.ps1')
# 검사 함수를 직접 부르려고 도구를 불러옵니다(도구는 불러올 때 실행하지 않고 멈춥니다).
. $toolPath
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }

$engine = (Get-Process -Id $PID).Path
$tempBase = [IO.Path]::GetTempPath()
if ($tempBase.StartsWith('/var/')) { $tempBase = '/private' + $tempBase }
$base = Join-Path $tempBase ('staff-group-assign-' + [Guid]::NewGuid().ToString('N'))
$script:calls = 0
$script:allOutput = New-Object System.Collections.Generic.List[string]
$script:passed = New-Object System.Collections.Generic.List[string]
$script:timings = [ordered]@{}

function Assert-True($Condition, [string]$Message) { if (-not $Condition) { throw ('시험 실패: ' + $Message) } }
function Pass([string]$Name) { $script:passed.Add($Name) }

$configJson = @'
{
  "courses": [
    {"name": "과정생", "match": ["과정"]},
    {"name": "희망반", "match": ["희망"]},
    {"name": "행복반", "match": ["행복"]}
  ],
  "center_groups": {"가람센터": ["가람센터", "가람지부", "가람모임"]},
  "exclude_status": ["취소", "대기"],
  "age_split": "median",
  "default_group_size": 8,
  "routing_work": "연습 나들이",
  "routing_change": "조 배정 확정"
}
'@

$routingText = @'
# 연쇄 순서 (시험용)

## 업무: 연습 나들이

## 고치는 순서

| 순서 | 파일·대상 | 어디 있나 | 이름이 들어가는 곳 | 고치는 사람 | 앞 단계에서 가져오는 것 |
|---|---|---|---|---|---|
| 1 | 최종명단 | 시트 | 이름 | 담당 | — |
| 2 | 조 편성표 | 결과 폴더 | 조 | 담당 | 1 |
| 3 | 자리표 | PPT | 자리 | 담당 | 2 |
| 4 | 명찰 | 출력 | 이름, 조 | 인쇄 담당 | 2 |

## 변경 종류별로 보는 곳

| 변경 | 보는 순서 | 사람이 정할 것 |
|---|---|---|
| 조 배정 확정 | 3, 4 | 다시 뽑을 것 |

## 알릴 곳

| 알릴 곳 | 종류 | 언제 | 넣을 내용 | 넣지 않을 것 |
|---|---|---|---|---|
| 조장방 | 방 | 조가 정해진 때 | 조 수, 조당 인원 | 연락처 |
| 인쇄 담당 | 사람 | 명찰을 뽑을 때 | 조 수와 수량 | 개인 사정 |

## 변경 종류별 알릴 곳

| 변경 | 알릴 곳(차례대로) |
|---|---|
| 조 배정 확정 | 인쇄 담당, 조장방 |
'@

function New-Work([string]$Name, [bool]$WithRouting = $false) {
    $dir = Join-Path $base $Name
    $null = [IO.Directory]::CreateDirectory((Join-Path $dir '기관설정'))
    Write-FakeText (Join-Path (Join-Path $dir '기관설정') '조배정_기준.json') $configJson 'utf8'
    if ($WithRouting) { Write-FakeText (Join-Path (Join-Path $dir '기관설정') '연쇄순서.md') $routingText 'utf8' }
    return $dir
}

function Invoke-Tool([string]$Work, [string]$Action, [int]$Exit, [string[]]$Options = @()) {
    $script:calls++
    $output = & $engine -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $toolPath -Action $Action -WorkDir $Work @Options 2>&1
    $code = $LASTEXITCODE
    $text = (@($output) | ForEach-Object { [string]$_ }) -join "`n"
    $script:allOutput.Add($text)
    Assert-True ($code -eq $Exit) ("{0} 종료 코드 {1}, 기대 {2}: {3}" -f $Action, $code, $Exit, $text)
    return ($text | ConvertFrom-Json)
}

function Get-Csv([string]$Path) {
    $text = [IO.File]::ReadAllText($Path, (New-Object Text.UTF8Encoding($false)))
    if ($text.Length -gt 0 -and [int]$text[0] -eq 0xFEFF) { $text = $text.Substring(1) }
    $lines = @($text -split "`r`n" | Where-Object { $_ -ne '' })
    $header = $lines[0].Split(',')
    $rows = New-Object System.Collections.Generic.List[object]
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $cells = $lines[$i].Split(',')
        $row = @{}
        for ($c = 0; $c -lt $header.Count; $c++) { $row[$header[$c]] = $cells[$c] }
        $rows.Add($row)
    }
    return , $rows
}

function Get-Assignments([string]$Work, [string]$Round, [string]$VersionName) {
    $path = Join-Path (Join-Path (Join-Path (Join-Path (Join-Path $Work '결과') '조배정') $Round) $VersionName) '조편성표.csv'
    return Get-Csv $path
}

function Get-VersionDir([string]$Work, [string]$Round, [string]$VersionName) {
    return Join-Path (Join-Path (Join-Path (Join-Path $Work '결과') '조배정') $Round) $VersionName
}

function Get-FolderHashes([string]$Dir) {
    $map = @{}
    foreach ($file in (Get-ChildItem -LiteralPath $Dir -File)) { $map[$file.Name] = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash }
    return $map
}

function Write-Request([string]$Work, [string]$Round, [string]$Id, [string]$Json) {
    $dir = Join-Path (Join-Path (Join-Path (Join-Path $Work '결과') '조배정') $Round) '요청'
    if (-not [IO.Directory]::Exists($dir)) { $null = [IO.Directory]::CreateDirectory($dir) }
    Write-FakeText (Join-Path $dir ($Id + '.json')) $Json 'utf8'
}

function Get-Rows($Result, [string]$Criterion) { return @($Result.violations | Where-Object { $_.criterion -eq $Criterion }) }

# 제품 검사와 별도로 현재 자리와 조장 목록으로 직접 채울 수 있는 두 줄을 찾습니다.
function Get-DirectLeaderFits($Model) {
    $fits = @{}
    for ($i = 0; $i -lt $Model.Leaders.Count; $i++) {
        if ($Model.LeaderGroup[$i] -gt 0) { continue }
        $leader = $Model.Leaders[$i]
        foreach ($group in $Model.Groups) {
            if ($group.No -in $Model.LeaderGroup) { continue }
            $matchesFixed = ($leader.Fixed -le 0 -or $leader.Fixed -eq $group.No)
            $matchesCourse = ($leader.Course -lt 0 -or $leader.Course -eq $group.Course)
            if ($matchesFixed -and $matchesCourse) {
                $fits[('5|none|{0}' -f $group.No)] = $true
                $fits[('5|spare|{0}' -f $leader.Row)] = $true
            }
        }
    }
    return $fits
}

function Test-VacancyUnavoidable($Fits, $Rows, [string]$Label) {
    foreach ($row in $Rows) {
        if ($row.kind -ceq 'unavoidable') {
            Assert-True (-not $Fits.ContainsKey([string]$row.signature)) ('{0}: 직접 채울 수 있는 줄 {1}은 피할 수 없음이 아님' -f $Label, $row.signature)
        }
    }
}

$sourceHashes = @{}
function Remember-Source([string]$Path) { $sourceHashes[$Path] = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }

try {
    $null = [IO.Directory]::CreateDirectory($base)
    $inputs = Join-Path $base '받은자료'

    # ---------- 1. 정상 ----------
    $w1 = New-Work 'normal' $true
    $normalPeople = New-FakePeople @(@{ course = '과정생'; count = 48; centers = 12 }, @{ course = '희망반'; count = 16; centers = 8 }, @{ course = '행복반'; count = 16; centers = 8 })
    $normalRoster = Join-Path $inputs '정상_최종명단.csv'
    Write-FakeCsv $normalRoster $normalPeople $script:FakeRosterColumns
    $normalLeaders = Join-Path $inputs '정상_조장.csv'
    $leaderSpec = @(
        @{ course = '과정생'; center = '가람센터' }, @{ course = '과정생'; center = '나래센터' }, @{ course = '과정생'; center = '다온센터' },
        @{ course = '과정생'; center = '라온센터' }, @{ course = '과정생'; center = '마루센터' }, @{ course = '과정생'; center = '바른센터' },
        @{ course = '희망반'; center = '새길센터' }, @{ course = '희망반'; center = '한빛센터' },
        @{ course = '행복반'; center = '새길센터' }, @{ course = '행복반'; center = '한빛센터' })
    Write-FakeCsv $normalLeaders (New-FakeLeaders $leaderSpec) $script:FakeLeaderColumns
    Remember-Source $normalRoster
    Remember-Source $normalLeaders
    $common1 = @('-Round', '3차', '-Roster', $normalRoster, '-Leaders', $normalLeaders, '-EventDate', '2027-03-06')
    $plan = Invoke-Tool $w1 'Plan' 0 $common1
    Assert-True ($plan.recommendation.groups -ceq '과정생=6,희망반=2,행복반=2') "추천 조 수: $($plan.recommendation.groups)"
    Assert-True ($plan.roster.participants -eq 80 -and $plan.roster.unread_columns -eq 3) '정상 명단 인원·읽지 않은 칸 수'
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $w1 '결과'))) 'Plan 이 파일을 만들었습니다.'
    $draft1 = Invoke-Tool $w1 'Draft' 0 ($common1 + @('-Groups', '과정생=6,희망반=2,행복반=2'))
    Assert-True ($draft1.version -ceq 'v001' -and $draft1.digest -cmatch '\A[A-F0-9]{64}\z') '정상 초안 버전'
    Assert-True (@($draft1.violations).Count -eq 0) ("정상 자료에서 어긋남이 나왔습니다: " + ((@($draft1.violations) | ForEach-Object { $_.group + ' ' + $_.criterion + ' ' + $_.what }) -join ' / '))
    $model1 = (Get-Inputs $w1 '3차' @{ roster = $normalRoster; leaders = $normalLeaders } '2027-03-06').model
    $review1 = (Get-Content -LiteralPath (Join-Path (Get-VersionDir $w1 '3차' 'v001') 'review.json') -Raw -Encoding UTF8) | ConvertFrom-Json
    Restore-Layout $model1 $review1
    Read-VersionAssignment $model1 $review1
    $independent = Test-GroupCriteria $model1
    Assert-True ($independent.rows.Count -eq 0) '저장된 배정을 다시 검사했더니 어긋남이 있습니다.'
    foreach ($group in $draft1.groups) { Assert-True ($group.male -eq 4 -and $group.female -eq 4 -and $group.size -eq 8) "정상 자료 $($group.group)조 남녀·인원" }
    Pass '1 정상: 어긋남 0, 다시 검사 0'

    # ---------- 2. 과정 인원이 안 맞음 ----------
    $w2 = New-Work 'uneven'
    $unevenPeople = New-FakePeople @(@{ course = '과정생'; count = 30; centers = 10 }, @{ course = '희망반'; count = 11; centers = 6 }, @{ course = '행복반'; count = 3; centers = 3 })
    $unevenRoster = Join-Path $inputs '인원_최종명단.tsv'
    Write-FakeTsv $unevenRoster $unevenPeople $script:FakeRosterColumns
    Remember-Source $unevenRoster
    $draft2 = Invoke-Tool $w2 'Draft' 0 @('-Round', '3차', '-Roster', $unevenRoster, '-EventDate', '2027-03-06', '-GroupSize', '8')
    $courseOf = @{}
    foreach ($item in $draft2.decision.by_course) { }
    $groupCourse = @{}
    foreach ($group in $draft2.groups) { $groupCourse[[string]$group.group] = $group.course }
    $rows2 = Get-Assignments $w2 '3차' 'v001'
    foreach ($row in $rows2) {
        if ($row['역할'] -ne '참가자' -or -not $groupCourse.ContainsKey($row['조'])) { continue }
        Assert-True ($row['과정'] -ceq $groupCourse[$row['조']]) "과정이 섞였습니다: $($row['이름'])"
    }
    foreach ($course in @('과정생', '희망반', '행복반')) {
        $sizes = @($draft2.groups | Where-Object { $_.course -ceq $course } | ForEach-Object { [int]$_.size })
        $spread = ($sizes | Measure-Object -Maximum).Maximum - ($sizes | Measure-Object -Minimum).Minimum
        Assert-True ($spread -le 1) "$course 조 인원 차이가 1을 넘습니다."
    }
    Assert-True (@($draft2.groups | Where-Object { $_.course -ceq '행복반' }).Count -eq 1) '행복반 3명은 한 조'
    Assert-True (@(Get-Rows $draft2 '1').Count -eq 0) '과정 섞임 어긋남'
    Assert-True (@($draft2.violations | Where-Object { $_.criterion -eq '5' }).Count -eq 0 -and $draft2.leader_list -eq $false) '조장 목록이 없으면 조마다 「조장 없음」 줄을 만들지 않음'
    $md2 = [IO.File]::ReadAllText((Join-Path (Get-VersionDir $w2 '3차' 'v001') '초안.md'), [Text.Encoding]::UTF8)
    Assert-True ($md2.Contains('조장 목록 없음 — 기준 5는 검사하지 않음')) '조장 목록 없음 한 줄'
    Pass '2 과정 인원 안 맞음: 과정 안 섞임, 조 인원 차 1 이하, 조장 목록 없음 한 줄(L3)'

    # ---------- 3·4·5. 남녀 쏠림, 같은 센터 다수, 조장과 같은 센터 ----------
    $w3 = New-Work 'hard'
    $pigeon = { param($i) if ($i -lt 7) { '가람센터' } else { @('나래센터', '다온센터', '라온센터', '마루센터', '바른센터', '사랑센터')[$i % 6] } }
    $leaderCase = { param($i) if ($i -lt 4) { '나래센터' } else { @('아라센터', '자람센터', '카라센터', '타래센터')[$i % 4] } }
    $hardPeople = New-FakePeople @(
        @{ course = '과정생'; count = 24; center_of = $pigeon },
        @{ course = '희망반'; count = 16; men = 2; centers = 8 },
        @{ course = '행복반'; count = 8; center_of = $leaderCase })
    $hardRoster = Join-Path $inputs '어려운_최종명단.csv'
    Write-FakeCsv $hardRoster $hardPeople $script:FakeRosterColumns
    $hardLeaders = Join-Path $inputs '어려운_조장.csv'
    Write-FakeCsv $hardLeaders (New-FakeLeaders @(
        @{ course = '과정생'; center = '새길센터' }, @{ course = '과정생'; center = '한빛센터' }, @{ course = '과정생'; center = '푸른센터' },
        @{ course = '희망반'; center = '새길센터' }, @{ course = '희망반'; center = '한빛센터' },
        @{ course = '행복반'; center = '나래센터' }, @{ course = '행복반'; center = '새길센터' }) 600) $script:FakeLeaderColumns
    Remember-Source $hardRoster
    Remember-Source $hardLeaders
    $draft3 = Invoke-Tool $w3 'Draft' 0 @('-Round', '3차', '-Roster', $hardRoster, '-Leaders', $hardLeaders, '-EventDate', '2027-03-06', '-Groups', '과정생=3,희망반=2,행복반=2')
    $hopeGroups = @($draft3.groups | Where-Object { $_.course -ceq '희망반' })
    $genderRows = @(Get-Rows $draft3 '3')
    Assert-True (@($genderRows | Where-Object { $_.kind -cne 'unavoidable' }).Count -eq 0) '남녀 쏠림에서 피할 수 있었다는 줄이 나왔습니다.'
    foreach ($group in $hopeGroups) {
        Assert-True ($group.male -eq 1 -and $group.female -eq 7) "희망반 $($group.group)조 남녀가 가능한 최소보다 나쁩니다."
        Assert-True (@($genderRows | Where-Object { $_.group -ceq ('{0}조' -f $group.group) -and $_.kind -ceq 'unavoidable' }).Count -eq 1) "희망반 $($group.group)조 남녀 쏠림이 보고되지 않았습니다."
    }
    $review3 = (Get-Content -LiteralPath (Join-Path (Get-VersionDir $w3 '3차' 'v001') 'review.json') -Raw -Encoding UTF8) | ConvertFrom-Json
    # 가람 7명→3개 조(조장 없음): 7-3=4. 행복반 나래 4명→2개 조, 나래 조장이 한 조: 조장을 첫 사람으로 세면 4-(2-1)=3.
    Assert-True ($review3.center_excess.center_excess_minimum -eq 7) "비둘기집 최소 위반 수: $($review3.center_excess.center_excess_minimum)"
    Assert-True ($review3.center_excess.center_excess_total -eq $review3.center_excess.center_excess_minimum) '보고한 센터 겹침 수가 최소와 다릅니다.'
    $centerRows = @(Get-Rows $draft3 '4' | Where-Object { $_.what -notmatch '센터 모름' })
    Assert-True (@($centerRows | Where-Object { $_.kind -cne 'unavoidable' }).Count -eq 0) '피할 수 있는 센터 겹침이 남았습니다.'
    Assert-True (@($centerRows | Where-Object { $_.what -match '가람' }).Count -eq 3) '가람 센터 겹침 조 수'
    $leaderRows = @(Get-Rows $draft3 '5' | Where-Object { $_.what -match '같은 센터' })
    $happyGroups = @($draft3.groups | Where-Object { $_.course -ceq '행복반' })
    Assert-True ($leaderRows.Count -eq 1 -and $leaderRows[0].kind -ceq 'unavoidable' -and $leaderRows[0].why -match '기준 4와 5가 맞섬') ('조장과 같은 센터(피할 수 없음, 4와 5가 맞섬) 줄: ' + ($leaderRows | ForEach-Object { $_.group + ' ' + $_.what + ' ' + $_.kind }) -join ' / ')
    Assert-True ($leaderRows[0].what -match (Get-FakeName 605) -and $leaderRows[0].what -match '참가자 [12]명') '조장과 같은 센터 줄의 조장·인원(조장을 첫 사람으로 세면 1명이나 2명이 가장 고름)'
    Assert-True (@($draft3.violations | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) '어려운 자료에서 「프로그램이 못 찾음」이 나왔습니다.'
    $leaderGroupOf = @($happyGroups | Where-Object { $_.leader -ceq (Get-FakeName 605) })
    Assert-True ($leaderGroupOf.Count -eq 1 -and $leaderRows[0].group -ceq ('{0}조' -f $leaderGroupOf[0].group)) '조장과 같은 센터 줄의 조 번호'
    Assert-True (@($draft1.violations | Where-Object { $_.criterion -eq '5' }).Count -eq 0) '정상 자료에서 피할 수 있는 조장 센터 겹침이 남았습니다.'
    Pass '3 남녀 쏠림: 피할 수 없음으로 조마다 보고, 최소보다 나쁜 조 없음'
    Pass '4 같은 센터 다수: 비둘기집 최소 7(4+3) = 보고 7, 피할 수 있는 겹침 0'
    Pass '5 조장과 같은 센터: 피할 수 있으면 0, 못 피하면 그 조·사유'

    # ---------- 6. 빈칸·이상값·형식 ----------
    $w6 = New-Work 'edge'
    $edgeRows = New-Object System.Collections.Generic.List[object]
    $edgeData = @(
        @('홍길동', '남', '1965-03-02', '과정생', '가람센터', '참가'),
        @('홍길동', '여', '1970.5.6', '과정생', '나래센터', '참가'),
        @('김빈칸', '', '19650302', '과정생', '다온센터', '참가'),
        @('이미래', '남', '2030-01-01', '과정생', '라온센터', '참가'),
        @('박글자', '여', 'abc', '과정생', '마루센터', '참가'),
        @('최옛날', '남', '1890', '과정생', '바른센터', '참가'),
        @('정과정', '여', '650302', '', '사랑센터', '참가'),
        @('강모름', '남', '1966-04-03', '심화반', '아라센터', '참가'),
        @('조센터', '여', '23803', '과정생', '', '참가'),
        @('윤취소', '남', '1967-05-04', '과정생', '자람센터', '참가 취소'),
        @('장성별', 'X', '1968-06-05', '과정생', '차오름센터', '참가'),
        @('임하나', '여', '1971-07-06', '과정생', '카라센터', '참가'),
        @('한둘', '남', '1980-08-07', '과정생', '타래센터', '참가'),
        @('오셋', '여', '1990-09-08', '과정생', '파랑센터', '참가'))
    foreach ($item in $edgeData) {
        $edgeRows.Add([ordered]@{ '이름' = $item[0]; '성별' = $item[1]; '생년월일' = $item[2]; '연락처' = 'PHONE-MARKER-E'; '주소' = 'ADDR-MARKER-E'; '과정' = $item[3]; '센터' = $item[4]; '상태' = $item[5]; '상담메모' = 'COUNSEL-MARKER-E' })
    }
    $edgeCsv = Join-Path $inputs '빈칸_최종명단.csv'
    Write-FakeCsv $edgeCsv $edgeRows $script:FakeRosterColumns 'utf8' ("2027 연습 나들이 최종명단`r`n작성 연습,,`r`n")
    Remember-Source $edgeCsv
    $plan6 = Invoke-Tool $w6 'Plan' 0 @('-Round', '연습', '-Roster', $edgeCsv, '-EventDate', '2027-03-06')
    Assert-True ($plan6.roster.header_row -eq 3) "머리글 줄: $($plan6.roster.header_row)"
    Assert-True ($plan6.roster.excluded -eq 1) '취소 줄 제외'
    $unassigned = @($plan6.roster.unassigned)
    Assert-True ($unassigned.Count -eq 2 -and @($unassigned | Where-Object { $_.reason -ceq '과정 빈칸' }).Count -eq 1 -and @($unassigned | Where-Object { $_.reason -match '심화반' }).Count -eq 1) '과정 빈칸·모르는 값은 배정 못 함'
    $needs = @($plan6.needs_check)
    $ageNeeds = @($needs | Where-Object { $_.what -ceq '연령 확인 필요' })
    Assert-True ($ageNeeds.Count -eq 3) "연령 확인 필요 수: $($ageNeeds.Count)"
    Assert-True (@($ageNeeds | Where-Object { $_.name -ceq '이미래' -and $_.reason -match '뒤의 날짜' }).Count -eq 1) '미래 생년월일'
    Assert-True (@($ageNeeds | Where-Object { $_.name -ceq '박글자' -and $_.reason -ceq '해석할 수 없음' }).Count -eq 1) '해석 못 하는 생년월일'
    Assert-True (@($ageNeeds | Where-Object { $_.name -ceq '최옛날' -and $_.reason -match '120세' }).Count -eq 1) '120세 넘음'
    Assert-True (@($needs | Where-Object { $_.what -ceq '성별 확인 필요' -and $_.name -ceq '김빈칸' -and $_.reason -ceq '성별 빈칸' }).Count -eq 1) '성별 빈칸'
    Assert-True (@($needs | Where-Object { $_.what -ceq '성별 확인 필요' -and $_.name -ceq '장성별' -and $_.reason -match '알아보지' }).Count -eq 1) '성별 이상값'
    Assert-True (@($needs | Where-Object { $_.what -ceq '센터 확인 필요' -and $_.name -ceq '조센터' }).Count -eq 1) '센터 빈칸'
    Assert-True (@($needs | Where-Object { $_.what -ceq '동명이인' }).Count -eq 1) '동명이인 표시'
    $edgeCourse = @($plan6.courses | Where-Object { $_.course -ceq '과정생' })[0]
    Assert-True ($edgeCourse.people -eq 11 -and $edgeCourse.age_unknown -eq 3 -and $edgeCourse.gender_unknown -eq 2) '빈칸 자료의 과정 집계(엑셀 일련번호·6자리·8자리·점 날짜는 나이로 읽음)'
    $draft6 = Invoke-Tool $w6 'Draft' 0 @('-Round', '연습', '-Roster', $edgeCsv, '-EventDate', '2027-03-06', '-GroupSize', '6')
    $edgeAssign = Get-Assignments $w6 '연습' 'v001'
    Assert-True (@($edgeAssign | Where-Object { $_['조'] -ceq '배정 못 함' }).Count -eq 2) '조편성표의 배정 못 함'
    $dupNames = @($draft6.groups | ForEach-Object { $_.members } | Where-Object { $_ -match '\A홍길동\((4|5)행\)' })
    Assert-True ($dupNames.Count -eq 2) '동명이인을 행 번호로 구별'
    Assert-True (@($draft6.violations | Where-Object { $_.kind -ceq 'missing_data' -and $_.criterion -eq '4' -and $_.what -match '센터 모름' }).Count -eq 1) '센터 모름 → 자료 부족'
    # CP949 CSV, XLSX(엑셀 날짜 일련번호), 나이 칸
    $cpCsv = Join-Path $inputs '빈칸_최종명단_cp949.csv'
    Write-FakeCsv $cpCsv $edgeRows $script:FakeRosterColumns 'cp949' ("2027 연습 나들이 최종명단`r`n작성 연습,,`r`n")
    $plan6b = Invoke-Tool $w6 'Plan' 0 @('-Round', '연습', '-Roster', $cpCsv, '-EventDate', '2027-03-06')
    Assert-True ($plan6b.roster.participants -eq $plan6.roster.participants -and $plan6b.roster.header_row -eq 3) 'CP949 CSV 를 같게 읽음'
    $xlsxRows = New-Object System.Collections.Generic.List[object]
    foreach ($person in $normalPeople) {
        $copy = [ordered]@{}
        foreach ($key in $person.Keys) { $copy[$key] = $person[$key] }
        $date = [datetime]::ParseExact($person['생년월일'], 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
        $copy['생년월일'] = [string][int]($date - (New-Object DateTime(1899, 12, 30))).TotalDays
        $xlsxRows.Add($copy)
    }
    $xlsx = Join-Path $inputs '엑셀_최종명단.xlsx'
    Write-FakeXlsx $xlsx $xlsxRows $script:FakeRosterColumns @('생년월일')
    Remember-Source $xlsx
    $plan6c = Invoke-Tool $w6 'Plan' 0 @('-Round', '연습', '-Roster', $xlsx, '-EventDate', '2027-03-06')
    Assert-True ($plan6c.roster.participants -eq 80 -and @($plan6c.courses | Where-Object { $_.age_unknown -gt 0 }).Count -eq 0) 'XLSX 와 엑셀 날짜 일련번호'
    Assert-True ($plan6c.roster.sheet -ceq '최종명단') 'XLSX 시트 이름'
    $ageRows = New-Object System.Collections.Generic.List[object]
    $k = 0
    foreach ($person in $normalPeople) { $k++; $ageRows.Add([ordered]@{ '성명' = $person['이름']; '성별' = $person['성별']; '나이' = [string](20 + ($k % 50)); '과정' = $person['과정']; '소속' = $person['센터'] }) }
    $ageCsv = Join-Path $inputs '나이_최종명단.csv'
    Write-FakeCsv $ageCsv $ageRows @('성명', '성별', '나이', '과정', '소속')
    $plan6d = Invoke-Tool $w6 'Plan' 0 @('-Round', '연습', '-Roster', $ageCsv, '-EventDate', '2027-03-06')
    Assert-True ($plan6d.roster.columns.'나이'.column -ceq 'C' -and @($plan6d.courses | Where-Object { $_.age_unknown -gt 0 }).Count -eq 0) '나이 칸'
    # 칸을 못 찾으면 needs_column, 열 위치로 지정하면 읽음
    $oddCsv = Join-Path $inputs '칸이름_다른명단.csv'
    $oddRows = New-Object System.Collections.Generic.List[object]
    foreach ($person in $normalPeople) { $oddRows.Add([ordered]@{ '참석자 성함 입력' = $person['이름']; '남/녀' = $person['성별']; '과정' = $person['과정'] }) }
    Write-FakeCsv $oddCsv $oddRows @('참석자 성함 입력', '남/녀', '과정')
    $blocked = Invoke-Tool $w6 'Plan' 2 @('-Round', '연습', '-Roster', $oddCsv)
    Assert-True ($blocked.code -ceq 'needs_column' -and $blocked.detail.header_found -eq $false -and $blocked.detail.column_count -eq 3 -and @($blocked.detail.columns).Count -eq 3) 'needs_column 과 열 문자·칸 수'
    Assert-True (-not ($blocked | ConvertTo-Json -Depth 6).Contains((Get-FakeName 0))) 'needs_column 에 셀 값이 나왔습니다.'
    $plan6e = Invoke-Tool $w6 'Plan' 0 @('-Round', '연습', '-Roster', $oddCsv, '-Columns', '이름=A;성별=B')
    Assert-True ($plan6e.roster.participants -eq 80 -and $plan6e.roster.columns.'성별'.column -ceq 'B') '열 위치로 지정'
    Pass '6 빈칸·이상값·3행 머리글·엑셀 일련번호·CP949·XLSX·나이 칸·칸 지정'

    # ---------- 6b. 칸 지정(C1)·머리글 없는 파일(C1-b)·출생연도 칸(M2)·경로(M3) ----------
    # C1 한글 머리글: 「참석자」는 이름 후보에 없음. 이름=A 는 A열(참석자)이어야 하고, 메일 칸을 이름으로 지정하면 멈춤.
    $c1Rows = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt 12; $i++) {
        $c1Rows.Add([ordered]@{ '참석자' = (Get-FakeName (300 + $i)); '성별' = @('남', '여')[$i % 2]; '생년월일' = ('{0}-03-0{1}' -f (1950 + $i * 3), (1 + $i % 9))
            '연락처' = ('010-5555-PHN{0:D2}' -f $i); 'E-mail' = ('p{0}.MAILMARK@example.com' -f $i); '소속' = @('가람센터', '나래센터', '다온센터')[$i % 3]; '과정' = '과정생' })
    }
    $c1Csv = Join-Path $inputs 'C1_한글머리글.csv'
    Write-FakeCsv $c1Csv $c1Rows @('참석자', '성별', '생년월일', '연락처', 'E-mail', '소속', '과정')
    $wC1 = New-Work 'c1'
    $c1 = Invoke-Tool $wC1 'Draft' 0 @('-Round', 't2', '-Roster', $c1Csv, '-Columns', '이름=A', '-GroupSize', '6', '-EventDate', '2027-01-01')
    Assert-True ($c1.groups[0].members[0] -notmatch 'MAILMARK|PHN' -and @($c1.groups | ForEach-Object { $_.members } | Where-Object { $_ -match (Get-FakeName 300) }).Count -eq 1) 'C1: 이름=A 가 A열(참석자)을 읽음'
    $c1mail = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't3', '-Roster', $c1Csv, '-Columns', '이름=E')
    Assert-True ($c1mail.code -ceq 'sensitive_column') 'C1: 메일 칸을 이름으로 지정하면 멈춤'
    $c1birth = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't3', '-Roster', $c1Csv, '-Columns', '이름=생년월일')
    Assert-True ($c1birth.code -ceq 'sensitive_column') 'C1: 생년월일 칸을 이름으로 지정하면 멈춤'
    $c1title = Invoke-Tool $wC1 'Plan' 0 @('-Round', 't3', '-Roster', $c1Csv, '-Columns', '이름=참석자')
    Assert-True ($c1title.roster.columns.'이름'.column -ceq 'A') 'C1: 머리글 이름을 똑같이 지정'
    $c1part = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't3', '-Roster', $c1Csv, '-Columns', '이름=참석')
    Assert-True ($c1part.code -ceq 'needs_column' -and $c1part.detail.header_found -eq $true) 'C1: 머리글 이름 일부만 맞으면 고르지 않음'
    # C1 영어 머리글: 열 문자 넷
    $enRows = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt 12; $i++) {
        $enRows.Add([ordered]@{ 'Name' = (Get-FakeName (330 + $i)); 'Sex' = @('M', 'F')[$i % 2]; 'Birthday' = ('19{0}{1:D2}0{2}' -f (50 + $i * 3), (1 + $i % 12), (1 + $i % 9))
            'Phone' = ('010-5555-PHN{0:D2}' -f (40 + $i)); 'Address' = ('ADDRMARK {0} 행복로 {0}' -f $i); 'Branch' = @('가람센터', '나래센터', '다온센터')[$i % 3]; 'Track' = '과정생' })
    }
    $enCsv = Join-Path $inputs 'C1_영어머리글.csv'
    Write-FakeCsv $enCsv $enRows @('Name', 'Sex', 'Birthday', 'Phone', 'Address', 'Branch', 'Track')
    $en = Invoke-Tool $wC1 'Plan' 0 @('-Round', 't4', '-Roster', $enCsv, '-Columns', '이름=A;성별=B;생년월일=C;센터=F;과정=G', '-EventDate', '2027-01-01')
    Assert-True ($en.roster.columns.'성별'.column -ceq 'B' -and $en.roster.columns.'생년월일'.column -ceq 'C' -and $en.roster.columns.'센터'.column -ceq 'F') 'C1: 영어 머리글 열 문자'
    Assert-True ($en.courses[0].gender_unknown -eq 0 -and $en.courses[0].age_unknown -eq 0 -and $en.courses[0].centers -eq 3) 'C1: 영어 머리글 값 읽기'
    Assert-True ($en.roster.header_row -eq 1 -and $en.roster.confirm_columns -match '첫 줄을 제목 줄로 보고 건너뛰었습니다' -and $en.roster.confirm_columns -match 'A열이 이름') 'N-M3: 영어 머리글 첫 줄을 제목으로 짐작하고 확인 질문'
    # 성별·생년월일 칸을 주지 않으면 첫 줄이 제목인지 알 수 없어 묻습니다(값은 내보내지 않음).
    $enPhone = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't4', '-Roster', $enCsv, '-Columns', '이름=A;센터=D')
    Assert-True ($enPhone.code -ceq 'header_unclear' -and $enPhone.detail.column_count -eq 7) 'N-M3: 첫 줄 모호 → header_unclear'
    $enPhone = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't4', '-Roster', $enCsv, '-Columns', '이름=A;센터=D;머리글=1')
    Assert-True ($enPhone.code -ceq 'sensitive_column') 'C1: Phone 칸을 센터로 지정하면 멈춤(머리글=1)'
    $enPhone = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't4', '-Roster', $enCsv, '-Columns', '이름=A;센터=D;머리글=0')
    Assert-True ($enPhone.code -ceq 'sensitive_column') 'C1: Phone 칸을 센터로 지정하면 멈춤(머리글=0, 값 모양)'
    # C1-b 머리글 없는 CSV: 셀 값이 하나도 나가지 않음
    $rawLines = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt 10; $i++) {
        $rawLines.Add(('{0},{1},196{2}-02-0{3},010-5555-PHN9{2},ADDRMARK9{2},COUNSELMARK9{2},{4},과정생' -f (Get-FakeName (360 + $i)), @('남', '여')[$i % 2], $i, (1 + $i % 9), @('가람센터', '나래센터')[$i % 2]))
    }
    $rawCsv = Join-Path $inputs 'C1b_머리글없음.csv'
    Write-FakeText $rawCsv (($rawLines.ToArray() -join "`r`n") + "`r`n") 'utf8bom'
    $raw = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't5', '-Roster', $rawCsv)
    $rawText = $script:allOutput[$script:allOutput.Count - 1]
    Assert-True ($raw.code -ceq 'needs_column' -and $raw.detail.header_found -eq $false -and $raw.detail.column_count -eq 8) 'C1-b: 머리글 없음 → 열 문자와 칸 수만'
    foreach ($marker in @('PHN', 'ADDRMARK', 'COUNSELMARK', '1960-02', (Get-FakeName 360))) { Assert-True (-not $rawText.Contains($marker)) "C1-b: needs_column 에 셀 값($marker)이 나옴" }
    # 열 문자로 지정하면 머리글 없는 파일도 읽음(첫 줄부터 사람)
    $rawPlan = Invoke-Tool $wC1 'Plan' 0 @('-Round', 't5', '-Roster', $rawCsv, '-Columns', '이름=A;성별=B;생년월일=C;센터=G;과정=H', '-EventDate', '2027-01-01')
    Assert-True ($rawPlan.roster.participants -eq 10 -and $rawPlan.roster.header_row -eq 0 -and $rawPlan.courses[0].age_unknown -eq 0) 'C1-b: 머리글 없는 파일을 열 문자로 읽음'
    Assert-True ($rawPlan.roster.confirm_columns -match '머리글\(제목 줄\) 없이 첫 줄부터' -and $rawPlan.roster.confirm_columns -match 'G열이 센터') 'L-d: 머리글 없이 읽으면 칸 확인 질문'
    $rawPhone = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't5', '-Roster', $rawCsv, '-Columns', '이름=D')
    $rawText = $script:allOutput[$script:allOutput.Count - 1]
    Assert-True ($rawPhone.code -ceq 'header_unclear') 'N-M3: 이름만 열 문자로 주면 첫 줄이 제목인지 물음'
    foreach ($marker in @('PHN', 'ADDRMARK', 'COUNSELMARK', '1960-02', (Get-FakeName 360))) { Assert-True (-not $rawText.Contains($marker)) "N-M3: header_unclear 에 셀 값($marker)이 나옴" }
    $rawPhone = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't5', '-Roster', $rawCsv, '-Columns', '이름=D;머리글=0')
    Assert-True ($rawPhone.code -ceq 'sensitive_column') 'C1-b: 전화번호 모양 값의 칸을 이름으로 지정하면 멈춤'
    # 머리글 줄은 찾았는데 이름 칸이 없고 머리글 칸 글자가 값처럼 보이면 가림
    $oddHeader = Join-Path $inputs 'C1b_값같은머리글.csv'
    Write-FakeText $oddHeader ("과정,센터,010-7777-PHN88,1961-02-03,ADDRMARK 행복로 12`r`n과정생,가람센터,x,x,x`r`n") 'utf8bom'
    $odd = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't6', '-Roster', $oddHeader)
    $oddText = $script:allOutput[$script:allOutput.Count - 1]
    Assert-True ($odd.code -ceq 'needs_column' -and $odd.detail.header_found -eq $true) 'C1-b: 이름 칸만 없음'
    foreach ($marker in @('PHN88', '1961-02-03', 'ADDRMARK')) { Assert-True (-not $oddText.Contains($marker)) "C1-b: 값처럼 보이는 머리글($marker)을 가리지 않음" }
    # M2: 출생연도 칸에 날짜 전체
    $byRows = New-Object System.Collections.Generic.List[object]
    $byValues = @('1968.4.5', '680405', '1970', '1971-02-03', '19720304', '68')
    for ($i = 0; $i -lt $byValues.Count; $i++) { $byRows.Add([ordered]@{ '이름' = (Get-FakeName (380 + $i)); '성별' = @('남', '여')[$i % 2]; '출생연도' = $byValues[$i]; '과정' = '과정생'; '센터' = ('{0}센터' -f $script:FakeCenters[$i]) }) }
    $byCsv = Join-Path $inputs 'M2_출생연도.csv'
    Write-FakeCsv $byCsv $byRows @('이름', '성별', '출생연도', '과정', '센터')
    $by = Invoke-Tool $wC1 'Plan' 0 @('-Round', 't7', '-Roster', $byCsv, '-EventDate', '2027-01-01')
    $byNeeds = @($by.needs_check | Where-Object { $_.what -ceq '연령 확인 필요' })
    Assert-True ($byNeeds.Count -eq 1 -and $byNeeds[0].name -ceq (Get-FakeName 385)) ('M2: 출생연도 칸의 날짜는 읽고 두 자리 숫자만 확인 필요: ' + (($byNeeds | ForEach-Object { $_.name }) -join ','))
    # N3-C1(검수 r3): 머리글 없는 명단을 열 문자로 지정했는데 첫 사람의 생년월일이 「60년생」, 「3/5/1960」, 「1960년 3월」 꼴이면
    # 예전에는 첫 줄을 제목으로 짐작해 그 사람의 이름·생년월일 값이 칸 제목으로 나가고 그 사람이 빠졌습니다.
    # 이제 이 꼴을 읽으므로 첫 줄부터 사람이고, 칸 제목은 비우며, 값은 어디에도 나가지 않습니다.
    $n3Forms = @(@('60년생', '71년생', '82년생', '90년생'), @('3/5/1960', '4/6/1971', '5/7/1982', '6/8/1990'), @('1960년 3월', '1971년 4월', '1982년 5월', '1990년 6월'), @('1960년3월5일생', '1971년4월6일생', '1982년5월7일생', '1990년6월8일생'))
    $n3Index = 0
    foreach ($form in $n3Forms) {
        $n3Index++
        $wN3 = New-Work ('n3c1-' + $n3Index)
        $n3Lines = @()
        for ($i = 0; $i -lt 4; $i++) { $n3Lines += ('{0},{1},{2}센터,과정생,010-1111-PHN7{3}' -f (Get-FakeName (3900 + $n3Index * 10 + $i)), $form[$i], $script:FakeCenters[$i], $i) }
        $n3Csv = Join-Path $inputs ('N3C1_{0}.csv' -f $n3Index)
        Write-FakeText $n3Csv (($n3Lines -join "`r`n") + "`r`n") 'utf8bom'
        $firstOut = $script:allOutput.Count
        $n3Plan = Invoke-Tool $wN3 'Plan' 0 @('-Round', 't1', '-Roster', $n3Csv, '-Columns', '이름=A;생년월일=B;센터=C;과정=D', '-EventDate', '2027-03-06')
        Assert-True ($n3Plan.roster.participants -eq 4 -and $n3Plan.roster.header_row -eq 0 -and $n3Plan.courses[0].age_unknown -eq 0) ('N3-C1: 첫 사람이 빠지지 않고 생년월일을 읽음: ' + ($form -join ' / ') + ' / 인원 ' + $n3Plan.roster.participants + ' / 머리글 ' + $n3Plan.roster.header_row)
        foreach ($label in @('이름', '생년월일', '센터')) { Assert-True (-not $n3Plan.roster.columns.$label.title) "N3-C1: 머리글 없이 읽은 칸 제목($label)이 비어 있지 않음" }
        Assert-True ($n3Plan.roster.confirm_columns -match '첫 줄부터 사람으로') 'N3-C1: 머리글 없이 읽었다고 확인 질문'
        $n3Draft = Invoke-Tool $wN3 'Draft' 0 @('-Round', 't1', '-Roster', $n3Csv, '-Columns', '이름=A;생년월일=B;센터=C;과정=D', '-EventDate', '2027-03-06', '-Groups', '2')
        $n3Rows = Get-Csv (Join-Path (Get-VersionDir $wN3 't1' 'v001') '조편성표.csv')
        Assert-True (@($n3Rows | Where-Object { $_['이름'] -ceq (Get-FakeName (3900 + $n3Index * 10)) }).Count -eq 1) 'N3-C1: 첫 사람이 조편성표에 있음'
        $n3Texts = New-Object System.Collections.Generic.List[string]
        for ($o = $firstOut; $o -lt $script:allOutput.Count; $o++) { $n3Texts.Add($script:allOutput[$o]) }
        foreach ($folder in @('결과', '.상태')) { foreach ($file in (Get-ChildItem -LiteralPath (Join-Path $wN3 $folder) -Recurse -File)) { if ($file.Name -ne 'write.lock') { $n3Texts.Add([IO.File]::ReadAllText($file.FullName, [Text.Encoding]::UTF8)) } } }
        foreach ($text in $n3Texts) { foreach ($value in ($form + @('PHN7'))) { Assert-True (-not $text.Contains($value)) "N3-C1: 출력·결과에 생년월일·연락처 값($value)이 나옴" } }
    }
    # 숫자가 든 값을 해석하지 못하면 첫 줄이 제목이라고 짐작하지 않고 묻습니다(값은 내보내지 않음).
    $n3Unclear = Join-Path $inputs 'N3C1_모호.csv'
    Write-FakeText $n3Unclear ("{0},3월5일,가람센터,과정생`r`n{1},4월6일,나래센터,과정생`r`n" -f (Get-FakeName 3990), (Get-FakeName 3991)) 'utf8bom'
    $n3u = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't9', '-Roster', $n3Unclear, '-Columns', '이름=A;생년월일=B;센터=C;과정=D')
    $n3uText = $script:allOutput[$script:allOutput.Count - 1]
    Assert-True ($n3u.code -ceq 'header_unclear') 'N3-C1: 숫자가 든 값이면 첫 줄이 제목인지 물음'
    foreach ($marker in @('3월5일', (Get-FakeName 3990), '가람센터')) { Assert-True (-not $n3uText.Contains($marker)) "N3-C1: header_unclear 에 셀 값($marker)이 나옴" }
    # 숫자 없는 첫 줄(모르는 제목 글자)은 제목으로 짐작하고, 짐작한 줄이든 직원이 머리글=N 으로 준 줄이든 칸 제목을 비웁니다.
    $n3Guess = Join-Path $inputs 'N3C1_제목짐작.csv'
    Write-FakeText $n3Guess ("참석자명단,출생일자(양력),소속지부명,수강과정`r`n{0},60년생,가람센터,과정생`r`n{1},71년생,나래센터,과정생`r`n" -f (Get-FakeName 3992), (Get-FakeName 3993)) 'utf8bom'
    $n3g = Invoke-Tool $wC1 'Plan' 0 @('-Round', 't9', '-Roster', $n3Guess, '-Columns', '이름=A;생년월일=B;센터=C;과정=D', '-EventDate', '2027-03-06')
    Assert-True ($n3g.roster.participants -eq 2 -and $n3g.roster.header_row -eq 1 -and $n3g.roster.confirm_columns -match '첫 줄을 제목 줄로 보고') 'N3-C1: 숫자 없는 첫 줄은 제목으로 짐작'
    foreach ($label in @('이름', '생년월일', '센터')) { Assert-True (-not $n3g.roster.columns.$label.title) "N3-C1: 짐작한 머리글 줄의 칸 제목($label)을 내보냄" }
    $n3h = Invoke-Tool $wC1 'Plan' 0 @('-Round', 't9', '-Roster', $n3Guess, '-Columns', '이름=A;생년월일=B;센터=C;머리글=1', '-EventDate', '2027-03-06')
    foreach ($label in @('이름', '생년월일', '센터')) { Assert-True (-not $n3h.roster.columns.$label.title) "N3-C1: 머리글=1 로 준 줄의 칸 제목($label)을 내보냄" }
    # 생년월일 해석(명세 3-1): 연도만 쓰는 꼴과 두 자리 연도
    $ageEvent = New-Object DateTime(2027, 3, 6)
    foreach ($pair in @(@('60년생', 67), @('1960년 3월', 67), @('1960년 4월', 66), @('3/5/1960', 67), @('25/12/1960', 67), @('1960년3월5일생', 67), @('60년 3월 7일', 66), @('05년생', 22), @('1960년생', 67), @('13/14/1960', -1), @('3월5일', -1))) {
        $got = (Get-AgeInfo @{ birth = $pair[0] } $ageEvent).age
        Assert-True ($got -eq $pair[1]) ('생년월일 해석 {0}: {1}세, 기대 {2}' -f $pair[0], $got, $pair[1])
    }
    Assert-True ((Get-AgeInfo @{ birth_year = '60' } $ageEvent).age -eq -1 -and (Get-AgeInfo @{ birth_year = '60년생' } $ageEvent).age -eq 67) '출생연도 칸: 「60」은 읽지 않고 「60년생」은 읽음'
    # M3: 상대 경로·네트워크 경로·링크는 막음
    $relative = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't8', '-Roster', 'C1_한글머리글.csv')
    Assert-True ($relative.code -ceq 'unsafe_path') 'M3: 상대 경로'
    $unc = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't8', '-Roster', ('//' + 'server' + '/share/명단.csv'))
    Assert-True ($unc.code -ceq 'unsafe_path') 'M3: 네트워크 경로(//)'
    $dots = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't8', '-Roster', (Join-Path (Join-Path $inputs '..') (Join-Path '받은자료' 'C1_한글머리글.csv')))
    Assert-True ($dots.code -ceq 'unsafe_path') 'M3: .. 이 든 경로'
    $linkMade = $false
    try {
        $linkFile = Join-Path $inputs 'C1_링크.csv'
        $null = New-Item -ItemType SymbolicLink -Path $linkFile -Target $c1Csv -ErrorAction Stop
        $linkDir = Join-Path $base '링크폴더'
        $null = New-Item -ItemType SymbolicLink -Path $linkDir -Target $inputs -ErrorAction Stop
        $linkMade = $true
    }
    catch { $linkMade = $false }
    if ($linkMade) {
        $viaLink = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't8', '-Roster', $linkFile, '-Columns', '이름=A')
        Assert-True ($viaLink.code -ceq 'unsafe_path') 'M3: 심볼릭 링크 파일'
        $viaDir = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't8', '-Roster', (Join-Path $linkDir 'C1_한글머리글.csv'), '-Columns', '이름=A')
        Assert-True ($viaDir.code -ceq 'unsafe_path') 'M3: 링크 폴더 안의 파일'
        $script:timings['링크 막힘 시험'] = '실행함'
    }
    else { $script:timings['링크 막힘 시험'] = '이 PC 에서 링크를 만들 권한이 없어 건너뜀' }
    # N-M2: 「동·로·리·면 + 숫자」 꼴 센터 이름은 주소로 보지 않음(머리글이 센터 후보와 같거나 값이 센터·지부·모임으로 끝남)
    $nm2Sets = @(@('강동1센터', '강동2센터', '성동2센터'), @('서면1센터', '구리2센터', '부평로3센터'), @('역삼동 1센터', '역삼동 2센터', '대치동 3모임'))
    for ($set = 0; $set -lt $nm2Sets.Count; $set++) {
        foreach ($title in @('센터', '소속지부')) {
            $nm2Rows = New-Object System.Collections.Generic.List[object]
            for ($i = 0; $i -lt 10; $i++) {
                $center = @('가람센터', '나래센터', '다온센터')[$i % 3]
                if ($i -lt 3) { $center = $nm2Sets[$set][$i] }
                $nm2Rows.Add([ordered]@{ '이름' = (Get-FakeName (380 + $i)); '성별' = @('남', '여')[$i % 2]; '생년월일' = ('{0}-04-0{1}' -f (1952 + $i * 3), (1 + $i % 9)); $title = $center; '과정' = '과정생' })
            }
            $nm2Csv = Join-Path $inputs ('NM2_{0}_{1}.csv' -f $set, $title)
            Write-FakeCsv $nm2Csv $nm2Rows @('이름', '성별', '생년월일', $title, '과정')
            $nm2Options = @('-Round', 't9', '-Roster', $nm2Csv, '-EventDate', '2027-01-01')
            if ($title -cne '센터') { $nm2Options += @('-Columns', ('센터={0}' -f $title)) }
            $nm2 = Invoke-Tool $wC1 'Plan' 0 $nm2Options
            Assert-True ($nm2.roster.columns.'센터'.column -ceq 'D' -and $nm2.courses[0].centers -eq 6) ("N-M2: 센터 이름 {0}({1})" -f ($nm2Sets[$set] -join ', '), $title)
        }
    }
    # N-M3: 머리글을 못 알아본 파일(참석자·구분·출생·소속지부)에서 열 문자로만 지정 → 첫 줄을 제목으로 보고 건너뜀
    $nm3Lines = New-Object System.Collections.Generic.List[string]
    $nm3Lines.Add('참석자,구분,출생,소속지부,연락처,수강')
    for ($i = 0; $i -lt 4; $i++) { $nm3Lines.Add(('{0},{1},19{2}-05-0{3},{4},010-5555-PHN7{2},과정생' -f (Get-FakeName (390 + $i)), @('남', '여')[$i % 2], (55 + $i * 6), (1 + $i), @('가람센터', '나래센터')[$i % 2])) }
    $nm3Csv = Join-Path $inputs 'NM3_머리글못찾음.csv'
    Write-FakeText $nm3Csv (($nm3Lines.ToArray() -join "`r`n") + "`r`n") 'utf8bom'
    $nm3 = Invoke-Tool $wC1 'Draft' 0 @('-Round', 't10', '-Roster', $nm3Csv, '-Columns', '이름=A;성별=B;생년월일=C;센터=D;과정=F', '-Groups', '과정생=2', '-EventDate', '2027-01-01')
    $nm3Members = @($nm3.groups | ForEach-Object { $_.members } | ForEach-Object { $_ })
    Assert-True ($nm3.counts.participants -eq 4 -and @($nm3Members | Where-Object { $_ -match '참석자' }).Count -eq 0 -and @($nm3.needs_check).Count -eq 0) 'N-M3: 머리글 줄이 참가자로 들어가지 않음'
    Assert-True (@($nm3.confirm_columns).Count -eq 1 -and @($nm3.confirm_columns)[0] -match '첫 줄을 제목 줄로 보고 건너뛰었습니다') 'N-M3: 결과에 칸 확인 질문'
    $nm3Phone = Invoke-Tool $wC1 'Plan' 2 @('-Round', 't10', '-Roster', $nm3Csv, '-Columns', '이름=A;성별=B;생년월일=C;센터=E;과정=F')
    Assert-True ($nm3Phone.code -ceq 'sensitive_column') 'N-M3: 제목 줄로 본 뒤 「연락처」 칸 지정은 멈춤'
    $nm3Zero = Invoke-Tool $wC1 'Plan' 0 @('-Round', 't10', '-Roster', $nm3Csv, '-Columns', '이름=A;성별=B;생년월일=C;센터=D;과정=F;머리글=1', '-EventDate', '2027-01-01')
    Assert-True ($nm3Zero.roster.participants -eq 4 -and $nm3Zero.roster.header_row -eq 1 -and -not $nm3Zero.roster.confirm_columns) 'N-M3: 머리글=1 로 직접 지정'
    Pass '6b 칸 지정(열 문자 먼저·같은 이름만·민감 칸 멈춤)·머리글 없는 파일·값처럼 보이는 머리글 가림·출생연도 날짜·경로 막힘·센터 이름 주소 오인(N-M2)·머리글 줄 짐작과 확인(N-M3)·짐작·지정한 머리글 줄 값 가림과 「60년생」 같은 생년월일 꼴(N3-C1)'

    # ---------- 7. 산하단체 묶음, 따로 둘 묶음 칸, 따로둘사람.csv ----------
    $w7 = New-Work 'apart'
    $apartRows = New-Object System.Collections.Generic.List[object]
    $apartData = @(
        @('가람지부', ''), @('가람모임', ''), @('나래센터', '가족1'), @('다온센터', '가족1'), @('라온센터', ''), @('마루센터', ''),
        @('바른센터', ''), @('사랑센터', '가족2'))
    $n = 0
    foreach ($item in $apartData) {
        $n++
        $apartRows.Add([ordered]@{ '이름' = (Get-FakeName (700 + $n)); '성별' = @('남', '여')[$n % 2]; '생년월일' = ('{0}-01-01' -f (1950 + $n * 5)); '과정' = '행복반'; '센터' = $item[0]; '따로둘묶음' = $item[1] })
    }
    $apartCsv = Join-Path $inputs '묶음_최종명단.csv'
    Write-FakeCsv $apartCsv $apartRows @('이름', '성별', '생년월일', '과정', '센터', '따로둘묶음')
    $apartFile = Join-Path (Join-Path (Join-Path (Join-Path $w7 '지식') '조배정') '3차') '따로둘사람.csv'
    # M1: 조장도 따로 둘 묶음에 넣을 수 있습니다(조장 목록의 「따로둘묶음」 칸, 따로둘사람.csv 의 「조장:이름」).
    Write-FakeText $apartFile ("# 함께 두지 않을 사람`r`n{0},{1}`r`n조장:{2},{3}`r`n" -f (Get-FakeName 705), (Get-FakeName 706), (Get-FakeName 761), (Get-FakeName 707)) 'utf8bom'
    $apartLeaders = Join-Path $inputs '묶음_조장.csv'
    $apartLeaderRows = New-Object System.Collections.Generic.List[object]
    $apartLeaderRows.Add([ordered]@{ '이름' = (Get-FakeName 760); '센터' = '하람센터'; '과정' = '행복반'; '따로둘묶음' = '가족2'; '조' = '' })
    $apartLeaderRows.Add([ordered]@{ '이름' = (Get-FakeName 761); '센터' = '고운센터'; '과정' = '행복반'; '따로둘묶음' = ''; '조' = '' })
    Write-FakeCsv $apartLeaders $apartLeaderRows @('이름', '센터', '과정', '따로둘묶음', '조')
    $draft7 = Invoke-Tool $w7 'Draft' 0 @('-Round', '3차', '-Roster', $apartCsv, '-Leaders', $apartLeaders, '-EventDate', '2027-03-06', '-Groups', '2')
    $assign7 = Get-Assignments $w7 '3차' 'v001'
    $groupOf = @{}
    foreach ($row in $assign7) { $groupOf[$row['이름']] = $row['조'] }
    Assert-True ($groupOf[(Get-FakeName 701)] -cne $groupOf[(Get-FakeName 702)]) '산하단체 묶음(가람지부·가람모임)이 같은 조'
    Assert-True ($groupOf[(Get-FakeName 703)] -cne $groupOf[(Get-FakeName 704)]) '따로 둘 묶음 칸이 같은 조'
    Assert-True ($groupOf[(Get-FakeName 705)] -cne $groupOf[(Get-FakeName 706)]) '따로둘사람.csv 가 같은 조'
    Assert-True ($groupOf[(Get-FakeName 760)] -cne $groupOf[(Get-FakeName 708)]) '조장 목록의 따로둘묶음 칸(조장과 참가자)이 같은 조'
    Assert-True ($groupOf[(Get-FakeName 761)] -cne $groupOf[(Get-FakeName 707)]) '따로둘사람.csv 의 「조장:이름」이 같은 조'
    Assert-True (@(Get-Rows $draft7 '4').Count -eq 0) '묶음 자료의 기준 4 어긋남'
    Assert-True (@($draft7.needs_check | Where-Object { $_.what -match '따로 둘 사람' }).Count -eq 0) '따로둘사람.csv 의 조장 이름을 찾음'
    # 같은 조로 옮기면 걸리는지(묶음이 검사에도 쓰이는지)
    $model7 = (Get-Inputs $w7 '3차' @{ roster = $apartCsv } '2027-03-06').model
    $model7.Groups = New-Object System.Collections.Generic.List[object]
    $model7.Groups.Add(@{ No = 1; Course = 2; Cap = 4 }); $model7.Groups.Add(@{ No = 2; Course = 2; Cap = 4 })
    $model7.Assign = New-Object int[] $model7.People.Count
    $model7.LeaderGroup = New-Object int[] 0
    for ($p = 0; $p -lt $model7.People.Count; $p++) {
        $name = $model7.People[$p].Name
        if ($name -ceq (Get-FakeName 701) -or $name -ceq (Get-FakeName 702) -or $name -ceq (Get-FakeName 703) -or $name -ceq (Get-FakeName 704)) { $model7.Assign[$p] = 1 } else { $model7.Assign[$p] = 2 }
    }
    $check7 = Test-GroupCriteria $model7
    Assert-True (@($check7.rows | Where-Object { $_.criterion -eq '4' -and $_.what -match '가람' -and $_.kind -ceq 'not_found' }).Count -eq 1) '산하단체 묶음 검사'
    Assert-True (@($check7.rows | Where-Object { $_.criterion -eq '4' -and $_.what -match '따로 둘 묶음 「가족1」' }).Count -eq 1) '따로 둘 묶음 검사'
    Assert-True (@($check7.rows | Where-Object { $_.criterion -eq '4' -and $_.what -match '따로둘사람.csv' }).Count -eq 1) '따로둘사람.csv 검사'
    # 조장과 같은 따로 둘 묶음 참가자를 같은 조에 넣으면 기준 4로 걸림
    $model7b = (Get-Inputs $w7 '3차' @{ roster = $apartCsv; leaders = $apartLeaders } '2027-03-06').model
    $model7b.Groups = New-Object System.Collections.Generic.List[object]
    $model7b.Groups.Add(@{ No = 1; Course = 2; Cap = 4 }); $model7b.Groups.Add(@{ No = 2; Course = 2; Cap = 4 })
    $model7b.Assign = New-Object int[] $model7b.People.Count
    $model7b.LeaderGroup = New-Object int[] $model7b.Leaders.Count
    for ($l = 0; $l -lt $model7b.Leaders.Count; $l++) { if ($model7b.Leaders[$l].Name -ceq (Get-FakeName 760)) { $model7b.LeaderGroup[$l] = 1 } else { $model7b.LeaderGroup[$l] = 2 } }
    $firstFour = @((Get-FakeName 708), (Get-FakeName 701), (Get-FakeName 703), (Get-FakeName 705))
    for ($p = 0; $p -lt $model7b.People.Count; $p++) { if ($firstFour -ccontains $model7b.People[$p].Name) { $model7b.Assign[$p] = 1 } else { $model7b.Assign[$p] = 2 } }
    $check7b = Test-GroupCriteria $model7b
    Assert-True (@($check7b.rows | Where-Object { $_.criterion -eq '4' -and $_.group -ceq '1조' -and $_.what -match '가족2' -and $_.what -match (Get-FakeName 760) -and $_.kind -ceq 'not_found' }).Count -eq 1) '조장과 같은 따로 둘 묶음 검사'
    Pass '7 산하단체 묶음·따로 둘 묶음 칸·따로둘사람.csv·조장의 가족·지인(M1)'

    # ---------- 8. 반대 시험: 일부러 어긴 배정 ----------
    $model8 = (Get-Inputs $w1 '3차' @{ roster = $normalRoster; leaders = $normalLeaders } '2027-03-06').model
    Restore-Layout $model8 $review1
    Read-VersionAssignment $model8 $review1
    $good = [int[]]$model8.Assign.Clone()
    $goodLeaders = [int[]]$model8.LeaderGroup.Clone()
    function Get-GroupPeople($Model, [int]$No) { $list = @(); for ($p = 0; $p -lt $Model.People.Count; $p++) { if ($Model.Assign[$p] -eq $No) { $list += $p } }; return $list }
    # (가) 과정 섞기: 1조 사람과 희망반 조 사람을 맞바꿈
    $hopeNo = @($model8.Groups | Where-Object { $_.Course -eq 1 })[0].No
    $x = @(Get-GroupPeople $model8 1)[0]; $y = @(Get-GroupPeople $model8 $hopeNo)[0]
    $model8.Assign[$x] = $hopeNo; $model8.Assign[$y] = 1
    $rows8 = (Test-GroupCriteria $model8).rows
    Assert-True (@($rows8 | Where-Object { $_.criterion -eq '1' -and $_.kind -ceq 'not_found' }).Count -eq 2) '과정 섞기를 못 잡음'
    # (나) 같은 센터 둘
    $model8.Assign = [int[]]$good.Clone()
    $g1 = @(Get-GroupPeople $model8 1)
    $target = $model8.People[$g1[0]].Center
    $sameCenter = @(0..($model8.People.Count - 1) | Where-Object { $model8.People[$_].Center -eq $target -and $model8.Assign[$_] -ne 1 -and $model8.People[$_].Course -eq 0 })
    $swapOut = @($g1 | Where-Object { $model8.People[$_].Center -ne $target })[0]
    Assert-True ($sameCenter.Count -ge 1) '시험 준비: 같은 센터 사람 찾기'
    $other = $model8.Assign[$sameCenter[0]]
    $model8.Assign[$sameCenter[0]] = 1; $model8.Assign[$swapOut] = $other
    $rows8 = (Test-GroupCriteria $model8).rows
    Assert-True (@($rows8 | Where-Object { $_.criterion -eq '4' -and $_.kind -ceq 'not_found' }).Count -ge 1) '같은 센터 둘을 못 잡음'
    # (다) 남녀 0:8 — 1조 남자를 2조 여자와 모두 맞바꿈
    $model8.Assign = [int[]]$good.Clone()
    $men1 = @(Get-GroupPeople $model8 1 | Where-Object { $model8.People[$_].Gender -eq 0 })
    $women2 = @(Get-GroupPeople $model8 2 | Where-Object { $model8.People[$_].Gender -eq 1 })
    for ($i = 0; $i -lt $men1.Count; $i++) { $model8.Assign[$men1[$i]] = 2; $model8.Assign[$women2[$i]] = 1 }
    $rows8 = (Test-GroupCriteria $model8).rows
    Assert-True (@($rows8 | Where-Object { $_.criterion -eq '3' -and $_.group -ceq '1조' -and $_.kind -ceq 'not_found' -and $_.what -ceq '남 0·여 8' }).Count -eq 1) '남녀 0:8 을 못 잡음'
    # (라) 연령 한쪽
    $model8.Assign = [int[]]$good.Clone()
    $young1 = @(Get-GroupPeople $model8 1 | Where-Object { $model8.People[$_].AgeGroup -eq 0 })
    $old2 = @(Get-GroupPeople $model8 2 | Where-Object { $model8.People[$_].AgeGroup -eq 1 })
    for ($i = 0; $i -lt [Math]::Min($young1.Count, $old2.Count); $i++) { $model8.Assign[$young1[$i]] = 2; $model8.Assign[$old2[$i]] = 1 }
    $rows8 = (Test-GroupCriteria $model8).rows
    Assert-True (@($rows8 | Where-Object { $_.criterion -eq '2' -and $_.group -ceq '1조' -and $_.kind -ceq 'not_found' }).Count -eq 1) '연령 한쪽을 못 잡음'
    # (마) 조장과 같은 센터
    $model8.Assign = [int[]]$good.Clone()
    $leaderAt = [Array]::IndexOf($model8.LeaderGroup, 1)
    $leaderCenter = $model8.Leaders[$leaderAt].Center
    $sameAsLeader = @(0..($model8.People.Count - 1) | Where-Object { $model8.People[$_].Center -eq $leaderCenter -and $model8.Assign[$_] -ne 1 })[0]
    $back = @(Get-GroupPeople $model8 1)[0]
    $was = $model8.Assign[$sameAsLeader]
    $model8.Assign[$sameAsLeader] = 1; $model8.Assign[$back] = $was
    $rows8 = (Test-GroupCriteria $model8).rows
    Assert-True (@($rows8 | Where-Object { $_.criterion -eq '5' -and $_.group -ceq '1조' -and $_.kind -ceq 'not_found' }).Count -eq 1) '조장과 같은 센터를 못 잡음'
    # (바) 기준을 끈 배정: 이름순으로 과정 안에서 차례로 나눔, 그리고 고정 수열로 섞어 나눔
    foreach ($splitMode in @('name', 'shuffle')) {
        $model8.Assign = New-Object int[] $model8.People.Count
        for ($c = 0; $c -lt 3; $c++) {
            $nos = @($model8.Groups | Where-Object { $_.Course -eq $c } | ForEach-Object { $_.No })
            $members = @(0..($model8.People.Count - 1) | Where-Object { $model8.People[$_].Course -eq $c })
            $keys = [string[]]@($members | ForEach-Object { if ($splitMode -eq 'name') { $model8.People[$_].Key } else { '{0:D6}' -f ((($_ + 3) * 7919) % 1009) } })
            $arr = [int[]]$members
            [Array]::Sort([Array]$keys, [Array]$arr, [Collections.IComparer][StringComparer]::Ordinal)
            $per = [int]($arr.Count / $nos.Count)
            for ($i = 0; $i -lt $arr.Count; $i++) { $model8.Assign[$arr[$i]] = $nos[[Math]::Min($nos.Count - 1, [int][Math]::Floor($i / $per))] }
        }
        $rows8 = (Test-GroupCriteria $model8).rows
        Assert-True (@($rows8 | Where-Object { $_.kind -ceq 'not_found' }).Count -gt 0) "기준을 끈 배정($splitMode)이 검사를 통과했습니다."
    }
    Pass '8 반대 시험: 과정 섞기·같은 센터·남녀 0:8·연령 한쪽·조장 같은 센터·이름순·섞어 나눔 모두 걸림'

    # ---------- 9. 결정성 ----------
    $w9 = New-Work 'again' $true
    $null = Invoke-Tool $w9 'Draft' 0 ($common1 + @('-Groups', '과정생=6,희망반=2,행복반=2'))
    $h1 = Get-FolderHashes (Get-VersionDir $w1 '3차' 'v001')
    $h9 = Get-FolderHashes (Get-VersionDir $w9 '3차' 'v001')
    foreach ($name in $h1.Keys) { Assert-True ($h1[$name] -ceq $h9[$name]) "같은 입력인데 $name 바이트가 다릅니다." }
    Assert-True ($h1.Count -eq 5) '버전 폴더 파일 수'
    $shuffled = New-Object System.Collections.Generic.List[object]
    for ($i = $normalPeople.Count - 1; $i -ge 0; $i--) { $shuffled.Add($normalPeople[(($i * 37) % $normalPeople.Count)]) }
    $shuffledRoster = Join-Path $inputs '섞은_최종명단.csv'
    Write-FakeCsv $shuffledRoster $shuffled $script:FakeRosterColumns
    $w9b = New-Work 'shuffled'
    $null = Invoke-Tool $w9b 'Draft' 0 @('-Round', '3차', '-Roster', $shuffledRoster, '-Leaders', $normalLeaders, '-EventDate', '2027-03-06', '-Groups', '과정생=6,희망반=2,행복반=2')
    $map1 = @{}; foreach ($row in (Get-Assignments $w1 '3차' 'v001')) { $map1[$row['역할'] + $row['이름']] = $row['조'] }
    $map9 = @{}; foreach ($row in (Get-Assignments $w9b '3차' 'v001')) { $map9[$row['역할'] + $row['이름']] = $row['조'] }
    Assert-True ($map1.Count -eq $map9.Count -and $map1.Count -eq 90) '행 순서를 섞은 명단 인원'
    foreach ($key in $map1.Keys) { Assert-True ($map1[$key] -ceq $map9[$key]) "행 순서만 바꿨는데 조가 다릅니다: $key" }
    Pass '9 결정성: 같은 입력 바이트 동일, 행 순서만 섞어도 사람-조 같음'

    # L1: 어긋남이 많은 자료(시험 3)의 행 순서를 섞어도 기준어긋남·조별요약 바이트가 같고, 조편성표는 명단 행 칸만 다름
    $hardShuffled = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $hardPeople.Count; $i++) { $hardShuffled.Add($hardPeople[(($i * 29) + 11) % $hardPeople.Count]) }
    $hardShuffledRoster = Join-Path $inputs '섞은_어려운_최종명단.csv'
    Write-FakeCsv $hardShuffledRoster $hardShuffled $script:FakeRosterColumns
    $w9c = New-Work 'hard-shuffled'
    $null = Invoke-Tool $w9c 'Draft' 0 @('-Round', '3차', '-Roster', $hardShuffledRoster, '-Leaders', $hardLeaders, '-EventDate', '2027-03-06', '-Groups', '과정생=3,희망반=2,행복반=2')
    $hHard = Get-FolderHashes (Get-VersionDir $w3 '3차' 'v001')
    $hHardShuffled = Get-FolderHashes (Get-VersionDir $w9c '3차' 'v001')
    foreach ($name in @('기준어긋남.csv', '조별요약.csv')) { Assert-True ($hHard[$name] -ceq $hHardShuffled[$name]) "행 순서만 섞었는데 $name 바이트가 다릅니다(L1)." }
    $plainRows = { param($Rows) ($Rows | ForEach-Object { '{0}|{1}|{2}|{3}|{4}|{5}|{6}' -f $_['조'], $_['역할'], $_['이름'], $_['과정'], $_['성별'], $_['연령그룹'], $_['센터'] }) -join "`n" }
    Assert-True ((& $plainRows (Get-Assignments $w3 '3차' 'v001')) -ceq (& $plainRows (Get-Assignments $w9c '3차' 'v001'))) '행 순서만 섞었는데 조편성표(명단 행 칸 빼고)가 다릅니다(L1).'
    Pass '9b 행 순서 무관(L1): 섞은 명단의 기준어긋남·조별요약 바이트 동일, 조편성표는 명단 행 칸만 다름'

    # ---------- 11. 수정·확정·버전 ----------
    $v1dir = Get-VersionDir $w1 '3차' 'v001'
    $v1hash = Get-FolderHashes $v1dir
    $status = Invoke-Tool $w1 'Status' 0 @('-Round', '3차')
    Assert-True ($status.state -ceq 'pending' -and $status.version -ceq 'v001' -and $status.digest -ceq $draft1.digest -and $status.basis -ceq 'same') 'Status'
    $assign1 = Get-Assignments $w1 '3차' 'v001'
    $p1 = @($assign1 | Where-Object { $_['조'] -ceq '1' -and $_['역할'] -ceq '참가자' })
    $p2 = @($assign1 | Where-Object { $_['조'] -ceq '2' -and $_['역할'] -ceq '참가자' })
    # 같은 성별·연령그룹끼리 맞바꾸면 남녀·연령은 그대로
    $pairA = $null; $pairB = $null
    foreach ($a in $p1) {
        foreach ($b in $p2) {
            if ($a['성별'] -ceq $b['성별'] -and $a['연령그룹'] -ceq $b['연령그룹'] -and $a['센터'] -cne $b['센터']) {
                $centers2 = @($p2 | ForEach-Object { $_['센터'] }); $centers1 = @($p1 | ForEach-Object { $_['센터'] })
                if ($centers2 -notcontains $a['센터'] -and $centers1 -notcontains $b['센터']) { $pairA = $a; $pairB = $b; break }
            }
        }
        if ($pairA) { break }
    }
    Assert-True ($null -ne $pairA) '시험 준비: 맞바꿀 두 사람'
    Write-Request $w1 '3차' 'swap-1' ('{{"changes":[{{"op":"swap","a":{{"group":1,"name":"{0}"}},"b":{{"group":2,"name":"{1}"}}}}]}}' -f $pairA['이름'], $pairB['이름'])
    $rev2 = Invoke-Tool $w1 'Revise' 0 @('-Round', '3차', '-Version', 'v001', '-Digest', $draft1.digest, '-Request', 'swap-1')
    Assert-True ($rev2.version -ceq 'v002' -and @($rev2.changes.moved).Count -eq 2) 'swap → v002'
    $v1after = Get-FolderHashes $v1dir
    foreach ($name in $v1hash.Keys) { Assert-True ($v1hash[$name] -ceq $v1after[$name]) "v001 $name 이 바뀌었습니다." }
    $a2 = @{}; foreach ($row in (Get-Assignments $w1 '3차' 'v002')) { $a2[$row['이름']] = $row['조'] }
    Assert-True ($a2[$pairA['이름']] -ceq '2' -and $a2[$pairB['이름']] -ceq '1') '맞바꾼 사람만 옮김'
    $changedPeople = 0
    foreach ($row in $assign1) { if ($row['역할'] -ceq '참가자' -and $a2[$row['이름']] -cne $row['조']) { $changedPeople++ } }
    Assert-True ($changedPeople -eq 2) '나머지 사람은 그대로'
    # 남녀가 어긋나게 맞바꾸기 → 직원 수정 때문
    $man = @($p1 | Where-Object { $_['성별'] -ceq '남' -and $_['이름'] -cne $pairA['이름'] })[0]
    $woman = @($p2 | Where-Object { $_['성별'] -ceq '여' -and $_['이름'] -cne $pairB['이름'] })[0]
    Write-Request $w1 '3차' 'swap-2' ('{{"changes":[{{"op":"swap","a":{{"group":1,"name":"{0}"}},"b":{{"group":2,"name":"{1}"}}}}]}}' -f $man['이름'], $woman['이름'])
    $rev3 = Invoke-Tool $w1 'Revise' 0 @('-Round', '3차', '-Version', 'v002', '-Digest', $rev2.digest, '-Request', 'swap-2')
    $staffRows = @(Get-Rows $rev3 '3' | Where-Object { $_.kind -ceq 'staff_edit' })
    Assert-True ($rev3.version -ceq 'v003' -and $staffRows.Count -eq 2) '남녀 어긋남이 직원 수정 때문으로'
    Assert-True (@($rev3.changes.new_violations).Count -ge 2 -and @($rev3.changes.resolved_violations).Count -eq 0) '생긴 어긋남'
    Assert-True ((@($staffRows | Where-Object { $_.why -match 'v003 수정 1' })).Count -eq 2) '어느 수정 때문인지'
    # 되돌리기 → 없어진 어긋남
    Write-Request $w1 '3차' 'swap-3' ('{{"changes":[{{"op":"swap","a":{{"group":2,"name":"{0}"}},"b":{{"group":1,"name":"{1}"}}}}]}}' -f $man['이름'], $woman['이름'])
    $rev4 = Invoke-Tool $w1 'Revise' 0 @('-Round', '3차', '-Version', 'v003', '-Digest', $rev3.digest, '-Request', 'swap-3')
    Assert-True (@($rev4.changes.resolved_violations).Count -ge 2 -and @(Get-Rows $rev4 '3').Count -eq 0) '없어진 어긋남'
    # move 와 leader
    $mover = @($p1 | Where-Object { $_['이름'] -cne $pairA['이름'] -and $_['이름'] -cne $man['이름'] })[0]
    $leader2 = @($assign1 | Where-Object { $_['조'] -ceq '2' -and $_['역할'] -ceq '조장' })[0]
    Write-Request $w1 '3차' 'move-1' ('{{"changes":[{{"op":"move","person":{{"group":1,"name":"{0}"}},"to":3}},{{"op":"leader","group":1,"name":"{1}"}}]}}' -f $mover['이름'], $leader2['이름'])
    $rev5 = Invoke-Tool $w1 'Revise' 0 @('-Round', '3차', '-Version', 'v004', '-Digest', $rev4.digest, '-Request', 'move-1')
    $a5 = Get-Assignments $w1 '3차' 'v005'
    Assert-True (@($a5 | Where-Object { $_['이름'] -ceq $mover['이름'] })[0]['조'] -ceq '3') 'move'
    Assert-True (@($a5 | Where-Object { $_['이름'] -ceq $leader2['이름'] })[0]['조'] -ceq '1') 'leader 로 조장 바꾸기'
    Assert-True (@($rev5.violations | Where-Object { $_.criterion -eq '인원' -and $_.kind -ceq 'staff_edit' }).Count -ge 2) '옮긴 뒤 인원 차이'
    # L-b: 옮긴 뒤 조별 요약·조 정원은 실제 인원, L-c: 조사가 받침에 맞음
    Assert-True (@($rev5.groups | Where-Object { $_.group -eq 1 })[0].size -eq 7 -and @($rev5.groups | Where-Object { $_.group -eq 3 })[0].size -eq 9) 'L-b: 옮긴 뒤 조별 인원'
    Assert-True (@($rev5.decision.by_course | Where-Object { $_.course -ceq '과정생' })[0].sizes -ceq '7~9명') ('L-b: 과정별 조당 인원 ' + (@($rev5.decision.by_course | Where-Object { $_.course -ceq '과정생' })[0].sizes))
    Assert-True (-not (@($rev5.changes.edits) -join ' ').Contains('(를)')) ('L-c: 조사 ' + (@($rev5.changes.edits) -join ' / '))
    # 잘못된 확인값, 오래된 버전
    $wrong = Invoke-Tool $w1 'Revise' 2 @('-Round', '3차', '-Version', 'v005', '-Digest', $draft1.digest, '-Request', 'move-1')
    Assert-True ($wrong.code -ceq 'review_not_current') '잘못된 digest'
    $old = Invoke-Tool $w1 'Revise' 2 @('-Round', '3차', '-Version', 'v001', '-Digest', $draft1.digest, '-Request', 'swap-1')
    Assert-True ($old.code -ceq 'review_not_current') '오래된 버전'
    $draftAgain = Invoke-Tool $w1 'Draft' 2 ($common1 + @('-Groups', '6'))
    Assert-True ($draftAgain.code -ceq 'review_pending') '검토 중에 새 초안'
    # 동명이인 수정은 행 번호를 물음, 취소
    Write-Request $w6 '연습' 'dup' '{"changes":[{"op":"move","person":{"name":"홍길동"},"to":1}]}'
    $dup = Invoke-Tool $w6 'Revise' 2 @('-Round', '연습', '-Version', 'v001', '-Digest', $draft6.digest, '-Request', 'dup')
    Assert-True ($dup.code -ceq 'ambiguous_person' -and @($dup.detail.rows).Count -eq 2) '동명이인 수정은 막힘'
    $cancel = Invoke-Tool $w6 'Cancel' 0 @('-Round', '연습', '-Version', 'v001', '-Digest', $draft6.digest)
    Assert-True ($cancel.state -ceq 'cancelled') 'Cancel'
    Assert-True ((Invoke-Tool $w6 'Status' 0 @('-Round', '연습')).state -ceq 'cancelled') '취소 뒤 Status'
    Assert-True (Test-Path -LiteralPath (Get-VersionDir $w6 '연습' 'v001')) '취소해도 버전 폴더는 남음'
    # 확정과 알림 초안
    $confirm = Invoke-Tool $w1 'Confirm' 0 @('-Round', '3차', '-Version', 'v005', '-Digest', $rev5.digest)
    $noticePath = Join-Path $w1 ($confirm.notice_draft -replace '/', [IO.Path]::DirectorySeparatorChar)
    Assert-True ($confirm.state -ceq 'confirmed' -and (Test-Path -LiteralPath $noticePath)) '확정 기록과 알림 초안 후보'
    $notice = [IO.File]::ReadAllText($noticePath, [Text.Encoding]::UTF8)
    Assert-True ($notice.Contains('조당 7~9명')) 'L-b: 알림 초안 후보의 조당 인원이 실제 인원'
    Assert-True ($notice.Contains('## 1. 인쇄 담당 (사람)') -and $notice.Contains('## 2. 조장방 (방)') -and $notice.Contains('이름 목록은 첨부 파일로 확인') -and $notice.Contains('3. 자리표')) '알림 초안의 받는 곳 순서와 이어서 고칠 것'
    Assert-True ($confirm.delivery -ceq 'not_sent' -and -not (Test-Path -LiteralPath (Join-Path (Join-Path $w1 '결과') '공지'))) '발송 흔적 없음'
    $after = Invoke-Tool $w1 'Status' 0 @('-Round', '3차')
    Assert-True ($after.state -ceq 'confirmed' -and $after.confirmed.version -ceq 'v005') '확정 뒤 Status'
    # 연쇄순서가 없으면 「알릴 곳 확인 필요」
    $confirm7 = Invoke-Tool $w7 'Confirm' 0 @('-Round', '3차', '-Version', 'v001', '-Digest', $draft7.digest)
    Assert-True ($confirm7.routing.problem -and ([IO.File]::ReadAllText((Join-Path $w7 ($confirm7.notice_draft -replace '/', [IO.Path]::DirectorySeparatorChar)), [Text.Encoding]::UTF8)).Contains('알릴 곳 확인 필요')) '연쇄순서 없음 → 알릴 곳 확인 필요'
    Pass '11 수정(swap·move·leader)·생긴/없어진 어긋남·digest·버전·취소·확정·알림 초안'

    # ---------- 11b. 직원 수정 뒤 분류(H3, e8): 12명·3개 조·엑스 센터 4명 ----------
    $e8People = New-Object System.Collections.Generic.List[object]
    $e8Centers = @('가람센터', '가람센터', '가람센터', '가람센터', '나래센터', '다온센터', '라온센터', '마루센터', '바른센터', '사랑센터', '아라센터', '자람센터')
    for ($i = 0; $i -lt 12; $i++) {
        $e8People.Add([ordered]@{ '이름' = (Get-FakeName (1700 + $i)); '성별' = @('남', '여')[$i % 2]; '생년월일' = ('{0}-06-06' -f (1950 + $i * 3)); '과정' = '과정생'; '센터' = $e8Centers[$i] })
    }
    $e8Roster = Join-Path $inputs 'e8_최종명단.csv'
    Write-FakeCsv $e8Roster $e8People @('이름', '성별', '생년월일', '과정', '센터')
    foreach ($e8Op in @('swap', 'move')) {
        $w8e = New-Work ('e8-' + $e8Op)
        $e8 = Invoke-Tool $w8e 'Draft' 0 @('-Round', 'e8', '-Roster', $e8Roster, '-EventDate', '2027-03-06', '-Groups', '3')
        $e8Assign = Get-Assignments $w8e 'e8' 'v001'
        $xRows = @(Get-Rows $e8 '4' | Where-Object { $_.what -match '가람' })
        Assert-True ($xRows.Count -eq 1 -and $xRows[0].kind -ceq 'unavoidable') 'e8 준비: 가람 2명 조 하나(피할 수 없음)'
        $doubleGroup = $xRows[0].group -replace '조', ''
        $others = @('1', '2', '3' | Where-Object { $_ -cne $doubleGroup })
        $xPerson = @($e8Assign | Where-Object { $_['조'] -ceq $others[0] -and $_['센터'] -ceq '가람센터' })[0]
        $nonX = @($e8Assign | Where-Object { $_['조'] -ceq $others[1] -and $_['센터'] -cne '가람센터' })[0]
        if ($e8Op -eq 'swap') {
            Write-Request $w8e 'e8' 'h3' ('{{"changes":[{{"op":"swap","a":{{"group":{0},"name":"{1}"}},"b":{{"group":{2},"name":"{3}"}}}}]}}' -f $others[0], $xPerson['이름'], $others[1], $nonX['이름'])
        }
        else {
            Write-Request $w8e 'e8' 'h3' ('{{"changes":[{{"op":"move","person":{{"group":{0},"name":"{1}"}},"to":{2}}}]}}' -f $others[0], $xPerson['이름'], $others[1])
        }
        $e8rev = Invoke-Tool $w8e 'Revise' 0 @('-Round', 'e8', '-Version', 'v001', '-Digest', $e8.digest, '-Request', 'h3')
        $doubleRow = @(Get-Rows $e8rev '4' | Where-Object { $_.what -match '가람' -and $_.group -ceq ('{0}조' -f $doubleGroup) })
        Assert-True ($doubleRow.Count -eq 1 -and $doubleRow[0].kind -ceq 'staff_edit' -and $doubleRow[0].why -match 'v002 수정 1') ("H3 {0}: 수정이 닿지 않은 {1}조의 줄도 직원 수정 때문: {2}" -f $e8Op, $doubleGroup, (($doubleRow | ForEach-Object { $_.kind + ' ' + $_.why }) -join ' / '))
        Assert-True (@($e8rev.violations | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) "H3 ${e8Op}: 수정 뒤 「프로그램이 못 찾음」이 나옴"
        Assert-True (@($e8rev.changes.reclassified | Where-Object { $_ -match ('{0}조 기준 4' -f $doubleGroup) }).Count -eq 1) "H3 ${e8Op}: changes 에 분류가 바뀐 줄"
    }
    Pass '11b 직원 수정 뒤 분류(H3, e8): 맞바꾸기·옮기기 모두 그 과정의 피할 수 없음 아닌 줄이 직원 수정 때문, changes 에 분류 바뀐 줄'

    # ---------- 12. 원본 바이트 불변 ----------
    foreach ($path in $sourceHashes.Keys) {
        Assert-True ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ceq $sourceHashes[$path]) "원본이 바뀌었습니다: $([IO.Path]::GetFileName($path))"
    }
    foreach ($dir in @((Get-VersionDir $w1 '3차' 'v001'), (Get-VersionDir $w3 '3차' 'v001'))) {
        $review = (Get-Content -LiteralPath (Join-Path $dir 'review.json') -Raw -Encoding UTF8) | ConvertFrom-Json
        Assert-True ($review.inputs.roster.sha256 -ceq $review.inputs.roster.sha256_after) 'review.json 의 시작 전·후 해시'
    }
    Pass '12 원본 명단·조장 파일 바이트 불변(시작 전 해시 = 끝 해시)'

    # 확정 뒤 원본이 바뀌면 basis_changed (원본 불변 확인 뒤에 일부러 바꿉니다)
    $null = Invoke-Tool $w3 'Status' 0 @('-Round', '3차')
    [IO.File]::AppendAllText($hardRoster, ("{0},남,1970-01-01,x,x,행복반,아라센터,참가,x`r`n" -f (Get-FakeName 900)), (New-Object Text.UTF8Encoding($false)))
    $basis = Invoke-Tool $w3 'Status' 0 @('-Round', '3차')
    Assert-True ($basis.basis -ceq 'changed' -and $basis.code -ceq 'basis_changed') '원본이 바뀐 뒤 Status'
    $blocked3 = Invoke-Tool $w3 'Confirm' 2 @('-Round', '3차', '-Version', 'v001', '-Digest', $draft3.digest)
    Assert-True ($blocked3.code -ceq 'basis_changed') '원본이 바뀐 뒤 확정은 막힘'
    [IO.File]::AppendAllText($normalRoster, ("{0},남,1970-01-01,x,x,행복반,아라센터,참가,x`r`n" -f (Get-FakeName 901)), (New-Object Text.UTF8Encoding($false)))
    $afterConfirm = Invoke-Tool $w1 'Status' 0 @('-Round', '3차')
    Assert-True ($afterConfirm.state -ceq 'confirmed' -and $afterConfirm.code -ceq 'basis_changed') '확정 뒤 원본이 바뀜 → basis_changed'
    Write-Request $w1 '3차' 'late' ('{{"changes":[{{"op":"move","person":{{"group":3,"name":"{0}"}},"to":1}}]}}' -f $mover['이름'])
    $late = Invoke-Tool $w1 'Revise' 2 @('-Round', '3차', '-Version', 'v005', '-Digest', $rev5.digest, '-Request', 'late')
    Assert-True ($late.code -ceq 'basis_changed') '확정 뒤 원본이 바뀐 상태의 수정'
    Pass '11 확정 뒤 원본 바뀜 → basis_changed'

    # ---------- 13. 200명 성능 ----------
    $w13 = New-Work 'large'
    $largePeople = New-FakePeople @(@{ course = '과정생'; count = 120; centers = 16 }, @{ course = '희망반'; count = 50; centers = 12 }, @{ course = '행복반'; count = 30; centers = 10 })
    $largeRoster = Join-Path $inputs '큰_최종명단.csv'
    Write-FakeCsv $largeRoster $largePeople $script:FakeRosterColumns
    $largeLeaderSpec = @()
    for ($i = 0; $i -lt 15; $i++) { $largeLeaderSpec += @{ course = '과정생'; center = ($script:FakeCenters[$i] + '센터') } }
    for ($i = 0; $i -lt 6; $i++) { $largeLeaderSpec += @{ course = '희망반'; center = ($script:FakeCenters[$i + 3] + '센터') } }
    for ($i = 0; $i -lt 4; $i++) { $largeLeaderSpec += @{ course = '행복반'; center = ($script:FakeCenters[$i + 7] + '센터') } }
    $largeLeaders = Join-Path $inputs '큰_조장.csv'
    Write-FakeCsv $largeLeaders (New-FakeLeaders $largeLeaderSpec 800) $script:FakeLeaderColumns
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $draft13 = Invoke-Tool $w13 'Draft' 0 @('-Round', '큰회차', '-Roster', $largeRoster, '-Leaders', $largeLeaders, '-EventDate', '2027-03-06', '-Groups', '과정생=15,희망반=6,행복반=4')
    $watch.Stop()
    $script:timings['200명 Draft 초'] = [Math]::Round($watch.Elapsed.TotalSeconds, 1)
    Assert-True ($watch.Elapsed.TotalSeconds -lt 30) "200명 초안이 30초를 넘었습니다: $($watch.Elapsed.TotalSeconds)"
    Assert-True ($draft13.counts.participants -eq 200 -and $draft13.decision.total_groups -eq 25) '200명 조 수'
    $script:timings['200명 어긋남(피할 수 없음 제외)'] = @($draft13.violations | Where-Object { $_.kind -ne 'unavoidable' }).Count
    # e9: 한 센터가 몰린 200명(과정생 120명 중 60명, 희망반 50명 중 20명, 행복반 30명 중 12명), 조장 25명 중 5명이 큰 센터
    $bigCenter = { param($i) if ($i % 2 -eq 0) { '큰센터' } else { @('가람센터', '나래센터', '다온센터', '라온센터', '마루센터', '바른센터', '사랑센터', '아라센터', '자람센터', '차오름센터', '카라센터', '타래센터')[$i % 12] } }
    $bigCenter2 = { param($i) if ($i % 5 -lt 2) { '큰센터' } else { @('가람센터', '나래센터', '다온센터', '라온센터', '마루센터', '바른센터', '사랑센터', '아라센터')[$i % 8] } }
    $e9People = New-FakePeople @(@{ course = '과정생'; count = 120; center_of = $bigCenter }, @{ course = '희망반'; count = 50; center_of = $bigCenter2 }, @{ course = '행복반'; count = 30; center_of = $bigCenter2 }) 2000
    $e9Roster = Join-Path $inputs 'e9_최종명단.csv'
    Write-FakeCsv $e9Roster $e9People $script:FakeRosterColumns
    $e9Spec = @()
    for ($i = 0; $i -lt 15; $i++) { $center = $script:FakeCenters[$i] + '센터'; if ($i -lt 5) { $center = '큰센터' }; $e9Spec += @{ course = '과정생'; center = $center } }
    for ($i = 0; $i -lt 6; $i++) { $e9Spec += @{ course = '희망반'; center = ($script:FakeCenters[$i + 3] + '센터') } }
    for ($i = 0; $i -lt 4; $i++) { $e9Spec += @{ course = '행복반'; center = ($script:FakeCenters[$i + 7] + '센터') } }
    $e9Leaders = Join-Path $inputs 'e9_조장.csv'
    Write-FakeCsv $e9Leaders (New-FakeLeaders $e9Spec 2300) $script:FakeLeaderColumns
    $w13e = New-Work 'large-e9'
    foreach ($withLeaders in @($true, $false)) {
        $e9Round = '조장없음'
        $e9Options = @('-Roster', $e9Roster, '-EventDate', '2027-03-06', '-Groups', '과정생=15,희망반=6,행복반=4')
        if ($withLeaders) { $e9Round = '조장있음'; $e9Options += @('-Leaders', $e9Leaders) }
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $e9Draft = Invoke-Tool $w13e 'Draft' 0 (@('-Round', $e9Round) + $e9Options)
        $watch.Stop()
        $script:timings[('e9 ' + $e9Round + ' Draft 초')] = [Math]::Round($watch.Elapsed.TotalSeconds, 1)
        Assert-True ($watch.Elapsed.TotalSeconds -lt 60) "e9($e9Round) 초안이 60초를 넘었습니다: $($watch.Elapsed.TotalSeconds)"
        Assert-True (@($e9Draft.violations | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) "e9($e9Round) 에서 「프로그램이 못 찾음」이 나옴"
        $script:timings[('e9 ' + $e9Round + ' 줄(피할 수 없음·추정)')] = ('{0}·{1}' -f @($e9Draft.violations | Where-Object { $_.kind -ceq 'unavoidable' }).Count, @($e9Draft.violations | Where-Object { $_.kind -ceq 'unconfirmed' }).Count)
    }
    Pass ('13 200명 성능: {0}초, e9(큰 센터) 조장 있음 {1}초·없음 {2}초' -f $script:timings['200명 Draft 초'], $script:timings['e9 조장있음 Draft 초'], $script:timings['e9 조장없음 Draft 초'])

    # ---------- 14. 전수 불변식: 작은 사례의 모든 배정을 도구 자신의 계산으로 세어 분류를 확인 ----------
    # 원칙(세 단계):
    #   피할 수 없음 — 묶음별 최소·비율 몫 같은 하한(그 묶음을 더 줄이는 배정이 없음), 또는 「모두 따져 봄」 문구의 뜻대로
    #                 (그 묶음을 줄이는 배정은 모두 다른 묶음을 나쁘게 함 / 이 조를 비율에 맞추는 배정은 모두 센터 기준을 더 어기거나 다른 조를 비율 밖으로)
    #   프로그램이 못 찾음 — 과정 전체 목표가 더 작고 그 줄도 나아지는 배정이 실제로 있음
    #   더 고르게 하지 못함(추정) — 제한 없음
    function Get-LexLess([long[]]$A, [long[]]$B, [int]$Upto) {
        for ($i = 0; $i -le $Upto; $i++) { if ($A[$i] -lt $B[$i]) { return $true }; if ($A[$i] -gt $B[$i]) { return $false } }
        return $false
    }
    function Get-PairLess([long]$C1, [long]$Q1, [long]$C2, [long]$Q2) { return ($C1 -lt $C2 -or ($C1 -eq $C2 -and $Q1 -lt $Q2)) }
    # 조 인원이 내림·올림이고 올림인 조가 (인원 mod 조 수)개인 배정을 모두 만듭니다(시험 쪽 구현).
    function Get-BalancedAssignments([int]$PeopleCount, [int]$GroupCount) {
        $list = New-Object System.Collections.Generic.List[object]
        $floor = [int][Math]::Floor($PeopleCount / $GroupCount)
        $extra = $PeopleCount - $floor * $GroupCount
        $digits = New-Object int[] $PeopleCount
        for ($i = 0; $i -lt $PeopleCount; $i++) { $digits[$i] = -1 }
        $sizes = New-Object int[] $GroupCount
        $tops = 0; $t = 0
        while ($t -ge 0) {
            if ($digits[$t] -ge 0) { $was = $digits[$t]; if ($sizes[$was] -eq $floor + 1) { $tops-- }; $sizes[$was]-- }
            $next = $digits[$t] + 1
            while ($next -lt $GroupCount -and -not ($sizes[$next] -lt $floor -or ($sizes[$next] -eq $floor -and $tops -lt $extra))) { $next++ }
            if ($next -ge $GroupCount) { $digits[$t] = -1; $t--; continue }
            $digits[$t] = $next; $sizes[$next]++; if ($sizes[$next] -eq $floor + 1) { $tops++ }
            if ($t -eq $PeopleCount - 1) { $list.Add([int[]]$digits.Clone()); continue }
            $t++
        }
        return , $list
    }
    function Get-FastRecord($St) {
        $keyCount = $St.K; $groupCount = $St.G
        $kc = New-Object long[] $keyCount; $kq = New-Object long[] $keyCount; $vec = New-Object long[] 6
        $gS = New-Object int[] $groupCount; $gD = New-Object long[] $groupCount; $aS = New-Object int[] $groupCount; $aD = New-Object long[] $groupCount
        for ($h = 0; $h -lt $groupCount; $h++) {
            $row = $St.cnt[$h]; $lr = $St.lead[$h]
            for ($q = 0; $q -lt $keyCount; $q++) {
                $x = $row[$q]; $l = $lr[$q]
                if ($l -gt 0) { $kc[$q] += $x } elseif ($x -gt 1) { $kc[$q] += $x - 1 }
                $kq[$q] += [long]$x * $x + 2L * $x * $l
            }
            $gS[$h] = $St.stG[$St.knG[$h]][$St.men[$h]]; $gD[$h] = $St.dvG[$St.knG[$h]][$St.men[$h]]
            $aS[$h] = $St.stA[$St.knA[$h]][$St.young[$h]]; $aD[$h] = $St.dvA[$St.knA[$h]][$St.young[$h]]
            if ($gS[$h] -eq 1) { $vec[2]++ }; $vec[3] += $gD[$h]; if ($aS[$h] -eq 1) { $vec[4]++ }; $vec[5] += $aD[$h]
        }
        for ($q = 0; $q -lt $keyCount; $q++) { $vec[0] += $kc[$q]; $vec[1] += $kq[$q] }
        return @{ vec = $vec; kc = $kc; kq = $kq; gS = $gS; gD = $gD; aS = $aS; aD = $aD
            knG = [int[]]$St.knG.Clone(); men = [int[]]$St.men.Clone(); knA = [int[]]$St.knA.Clone(); young = [int[]]$St.young.Clone(); assign = [int[]]$St.pg.Clone() }
    }
    function Get-AllRecords($St, $Assignments) {
        $records = New-Object System.Collections.Generic.List[object]
        foreach ($target in $Assignments) {
            for ($i = 0; $i -lt $St.n; $i++) { if ($St.pg[$i] -ne $target[$i]) { Move-StatePerson $St $i $target[$i] } }
            $records.Add((Get-FastRecord $St))
        }
        return , $records
    }
    # 검사 줄 하나를 전수 결과와 대조합니다. 틀리면 실패 문구를, 맞으면 빈 문자열을 돌려줍니다.
    function Test-RowHonest($Row, $Sample, $Records, $St, $Model, $LocalOfNo) {
        $parts = ([string]$Row.signature).Split('|')
        $kind = [string]$Row.kind; $basis = [string]$Row.basis
        if (@('4', '5') -ccontains $parts[0] -and $parts.Count -ge 3 -and @('unknown', 'none', 'spare') -cnotcontains $parts[1]) {
            $key = -1
            for ($j = 0; $j -lt $St.K; $j++) { if ($Model.KeyInfo[$St.keyGlobal[$j]].key -ceq $parts[2]) { $key = $j } }
            if ($key -lt 0) { return "줄의 묶음을 찾지 못함 $($Row.signature)" }
            $myC = $Sample.kc[$key]; $myQ = $Sample.kq[$key]
            if ($kind -ceq 'not_found') {
                foreach ($r in $Records) { if ((Get-PairLess $r.kc[$key] $r.kq[$key] $myC $myQ) -and (Get-LexLess $r.vec $Sample.vec 5)) { return '' } }
                return '「프로그램이 못 찾음」인데 전체 목표가 더 작고 그 묶음도 나아지는 배정이 없음'
            }
            if ($kind -ceq 'unavoidable') {
                if ($basis -ceq 'bound') {
                    foreach ($r in $Records) { if (Get-PairLess $r.kc[$key] $r.kq[$key] $myC $myQ) { return '「피할 수 없음(하한)」인데 그 묶음을 더 줄이는 배정이 있음' } }
                    return ''
                }
                if ($basis -ceq 'exhaustive') {
                    foreach ($r in $Records) {
                        if (-not (Get-PairLess $r.kc[$key] $r.kq[$key] $myC $myQ)) { continue }
                        $worse = $false
                        for ($j = 0; $j -lt $St.K; $j++) { if ($j -ne $key -and (Get-PairLess $Sample.kc[$j] $Sample.kq[$j] $r.kc[$j] $r.kq[$j])) { $worse = $true; break } }
                        if (-not $worse) { return '「피할 수 없음(모두 따져 봄)」인데 다른 묶음을 나쁘게 하지 않고 그 묶음을 줄이는 배정이 있음' }
                    }
                    return ''
                }
                return "기준 4·5 「피할 수 없음」의 근거가 없음($basis)"
            }
            return ''
        }
        if (@('2', '3') -ccontains $parts[0] -and $parts.Count -ge 2 -and @('unknown', 'course') -cnotcontains $parts[1]) {
            $isGender = $parts[0] -ceq '3'
            $g = $LocalOfNo[[int]$parts[$parts.Count - 1]]
            if ($parts[1] -ceq 'share' -and $kind -cne 'not_found') {
                if ($kind -cne 'unavoidable' -or $basis -cne 'share_bound') { return '비율 몫 줄의 분류가 다름' }
                $kn = $Sample.knG[$g]; $part = $Sample.men[$g]; $mt = $St.MT; $kt = $St.KT; $state = $Sample.gS[$g]
                if (-not $isGender) { $kn = $Sample.knA[$g]; $part = $Sample.young[$g]; $mt = $St.YT; $kt = $St.AT; $state = $Sample.aS[$g] }
                if ($state -ne 2) { return '비율 몫 줄인데 그 조 상태가 2가 아님' }
                $fewer = ([string]$Row.why).Contains('적어집니다')
                foreach ($r in $Records) {
                    $rk = $r.knG[$g]; $rm = $r.men[$g]; $others = 0L
                    if (-not $isGender) { $rk = $r.knA[$g]; $rm = $r.young[$g] }
                    if ($rk -ne $kn -or [Math]::Abs(2 * $rm - $rk) -gt ($rk % 2)) { continue }
                    for ($h = 0; $h -lt $St.G; $h++) {
                        if ($h -eq $g) { continue }
                        if ($isGender) { $others += [long]$r.men[$h] * $kt - [long]$mt * $r.knG[$h] } else { $others += [long]$r.young[$h] * $kt - [long]$mt * $r.knA[$h] }
                    }
                    if (($fewer -and $others -ge 0) -or (-not $fewer -and $others -le 0)) { return '비율 몫 줄: 이 조를 대등하게 해도 다른 조들이 문구대로 치우치지 않음' }
                }
                return ''
            }
            $myDev = $Sample.gD[$g]; if (-not $isGender) { $myDev = $Sample.aD[$g] }
            if ($kind -ceq 'not_found') {
                foreach ($r in $Records) {
                    $dev = $r.gD[$g]; if (-not $isGender) { $dev = $r.aD[$g] }
                    if ($dev -lt $myDev -and (Get-LexLess $r.vec $Sample.vec 5)) { return '' }
                }
                return '「프로그램이 못 찾음」인데 전체 목표가 더 작고 그 조도 나아지는 배정이 없음'
            }
            if ($kind -ceq 'unavoidable') {
                if ($basis -cne 'exhaustive') { return "남녀·연령 「피할 수 없음」의 근거가 없음($basis)" }
                foreach ($r in $Records) {
                    $rs = $r.gS[$g]; if (-not $isGender) { $rs = $r.aS[$g] }
                    if ($rs -eq 1) { continue }
                    $upto = 1; if (-not $isGender) { $upto = 3 }
                    if (Get-LexLess $Sample.vec $r.vec $upto) { continue }
                    $newOut = $false
                    for ($h = 0; $h -lt $St.G; $h++) {
                        if ($h -eq $g) { continue }
                        if ($isGender -and $r.gS[$h] -eq 1 -and $Sample.gS[$h] -ne 1) { $newOut = $true }
                        if (-not $isGender -and $r.aS[$h] -eq 1 -and $Sample.aS[$h] -ne 1) { $newOut = $true }
                    }
                    if (-not $newOut) { return '「피할 수 없음(모두 따져 봄)」인데 다른 기준을 나쁘게 하지 않고 이 조를 비율에 맞추는 배정이 있음' }
                }
            }
        }
        return ''
    }
    $script:invWork = $null
    # $Quick: 무작위 묶음용(프로그램 배정과 몇 개만 검사, 조장 자리 바꾸기 전수는 생략). $Limit: 전수 탐색 상한(0 이면 지역 탐색만).
    function Invoke-InvariantCase([string]$Label, $People, $LeaderRows, [int]$GroupCount, [string[]]$ApartLines = @(), [bool]$Quick = $false, [int]$Limit = -1, [int]$Samples = 40) {
        if ($Quick) {
            if (-not $script:invWork) { $script:invWork = New-Work 'inv-random' }
            $work = $script:invWork
        }
        else { $work = New-Work ('inv-' + $Label) }
        $round = 'inv-' + $Label
        $roster = Join-Path $inputs ('불변식_' + $Label + '.csv')
        Write-FakeCsv $roster $People @('이름', '성별', '생년월일', '과정', '센터', '따로둘묶음')
        $paths = @{ roster = $roster }
        if ($LeaderRows -and @($LeaderRows).Count -gt 0) {
            $leaderPath = Join-Path $inputs ('불변식_' + $Label + '_조장.csv')
            Write-FakeCsv $leaderPath $LeaderRows @('이름', '센터', '과정', '따로둘묶음', '조')
            $paths['leaders'] = $leaderPath
        }
        if ($ApartLines.Count -gt 0) {
            Write-FakeText (Join-Path (Join-Path (Join-Path (Join-Path $work '지식') '조배정') $round) '따로둘사람.csv') (($ApartLines -join "`r`n") + "`r`n") 'utf8bom'
        }
        $savedLimit = $script:ExhaustLimit
        if ($Limit -ge 0) { $script:ExhaustLimit = $Limit }
        try {
            $model = (Get-Inputs $work $round $paths '2027-03-06').model
            $decision = Get-GroupDecision $model ('과정생={0}' -f $GroupCount) 0
            Set-GroupLayout $model $decision.groups
            Invoke-Assignment $model
            $programAssign = [int[]]$model.Assign.Clone()
            $programLeaders = [int[]]$model.LeaderGroup.Clone()
            $programCheck = Test-GroupCriteria $model
            Assert-True (@($programCheck.rows | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) "불변식 ${Label}: 프로그램 배정에 「프로그램이 못 찾음」"
            $exhaustive = (Get-AssignmentCount $model.People.Count $GroupCount) -le $script:ExhaustLimit
            if ($exhaustive) {
                $left = @($programCheck.rows | Where-Object { $_.kind -ceq 'unconfirmed' })
                Assert-True ($left.Count -eq 0) ("불변식 ${Label}: 전수 탐색한 초안에 「더 고르게 하지 못함(추정)」: " + (($left | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / '))
            }
            $n = $model.People.Count
            $members = [int[]](0..($n - 1))
            $localOfNo = @{}
            for ($h = 0; $h -lt $model.Groups.Count; $h++) { $localOfNo[[int]$model.Groups[$h].No] = $h }
            $placed = New-Object int[] $n
            for ($p = 0; $p -lt $n; $p++) { $placed[$p] = $localOfNo[$programAssign[$p]] }
            $St = New-CourseState $model 0 $members $placed
            $measure = Get-CourseMeasure $St
            $programRecord = Get-FastRecord $St
            $assignments = Get-BalancedAssignments $n $GroupCount
            $records = Get-AllRecords $St $assignments
            # (가) 묶음마다 최소(조장 조 고정): Get-OverlapMinimum 의 값 = 전수로 찾은 최소
            for ($q = 0; $q -lt $St.K; $q++) {
                $bc = [long]::MaxValue; $bq = [long]::MaxValue
                foreach ($r in $records) { if (Get-PairLess $r.kc[$q] $r.kq[$q] $bc $bq) { $bc = $r.kc[$q]; $bq = $r.kq[$q] } }
                Assert-True ($bc -eq $measure.minC[$q] -and $bq -eq $measure.minQ[$q]) ("불변식 ${Label}: 묶음 {0} 최소 계산 {1},{2} ≠ 전수 {3},{4}" -f $q, $measure.minC[$q], $measure.minQ[$q], $bc, $bq)
            }
            # (나) 전수 탐색 과정: 프로그램의 전체 목표 = 같은 조장 자리의 전수 최소(N-M1). 이름 붙은 사례는 조장 자리까지 바꿔 본 최소와도 같음.
            if ($exhaustive) {
                $best = $null
                foreach ($r in $records) { if ($null -eq $best -or (Get-LexLess $r.vec $best 5)) { $best = $r.vec } }
                Assert-True (-not (Get-LexLess $best $programRecord.vec 5)) ("불변식 ${Label}: 프로그램 목표 [{0}] > 전수 최소 [{1}]" -f ($programRecord.vec -join ','), ($best -join ','))
                if (-not $Quick) {
                    $courseLeaders = @(); for ($l = 0; $l -lt $model.Leaders.Count; $l++) { if ($model.LeaderGroup[$l] -gt 0) { $courseLeaders += $l } }
                    $perms = New-Object System.Collections.Generic.List[object]
                    if ($courseLeaders.Count -eq 0) { $perms.Add(@()) }
                    else {
                        $pick = { param($left, $used, $acc) if ($left -eq 0) { $perms.Add([int[]]$acc); return }; for ($h = 0; $h -lt $GroupCount; $h++) { if ($used -notcontains $h) { & $pick ($left - 1) ($used + @($h)) ($acc + @($h)) } } }
                        & $pick $courseLeaders.Count @() @()
                    }
                    $bestAll = $null
                    foreach ($perm in $perms) {
                        for ($t = 0; $t -lt $courseLeaders.Count; $t++) { $model.LeaderGroup[$courseLeaders[$t]] = [int]$model.Groups[$perm[$t]].No }
                        $SP = New-CourseState $model 0 $members $placed
                        foreach ($r in (Get-AllRecords $SP $assignments)) { if ($null -eq $bestAll -or (Get-LexLess $r.vec $bestAll 5)) { $bestAll = $r.vec } }
                    }
                    $model.LeaderGroup = [int[]]$programLeaders.Clone()
                    Assert-True (-not (Get-LexLess $bestAll $programRecord.vec 5)) ("불변식 ${Label}: 프로그램 목표 [{0}] > 조장 자리까지 바꾼 전수 최소 [{1}]" -f ($programRecord.vec -join ','), ($bestAll -join ','))
                }
            }
            # (다) 프로그램 배정과 고르게 뽑은 배정마다 도구 검사의 줄을 전수 결과와 대조
            $sampleList = New-Object System.Collections.Generic.List[object]
            $sampleList.Add($programRecord)
            $step = [Math]::Max(1, [int][Math]::Floor($records.Count / [Math]::Max(1, $Samples)))
            for ($i = $step - 1; $i -lt $records.Count -and $sampleList.Count -le $Samples; $i += $step) { $sampleList.Add($records[$i]) }
            $counts = @{ rows = 0; unavoidable = 0; not_found = 0; unconfirmed = 0 }
            foreach ($sample in $sampleList) {
                for ($p = 0; $p -lt $n; $p++) { $model.Assign[$p] = [int]$model.Groups[$sample.assign[$p]].No }
                $check = Test-GroupCriteria $model
                foreach ($row in $check.rows) {
                    $counts.rows++
                    if ($counts.ContainsKey([string]$row.kind)) { $counts[[string]$row.kind]++ }
                    $problem = Test-RowHonest $row $sample $records $St $model $localOfNo
                    Assert-True (-not $problem) ("불변식 ${Label}: {0} — {1} {2} 기준 {3}: {4} [{5}]" -f $problem, $row.group, $row.kind, $row.criterion, $row.what, $row.why)
                }
            }
            $model.Assign = $programAssign
            return @{ records = $records.Count; samples = $sampleList.Count; rows = $counts.rows; unavoidable = $counts.unavoidable; not_found = $counts.not_found; unconfirmed = $counts.unconfirmed
                program = $programCheck; model = $model }
        }
        finally { $script:ExhaustLimit = $savedLimit }
    }
    function Write-InvTiming([string]$Label, $Result) {
        $script:timings[('불변식 ' + $Label)] = ('배정 {0}개 전수, 검사 {1}회, 줄 {2}(피할 수 없음 {3}·못 찾음 {4}·추정 {5})' -f $Result.records, $Result.samples, $Result.rows, $Result.unavoidable, $Result.not_found, $Result.unconfirmed)
    }
    function New-InvPerson([int]$Index, [string]$Gender, [int]$Year, [string]$Center, [string]$Apart = '') {
        $birth = ''
        if ($Year -gt 0) { $birth = '{0}-05-05' -f $Year }
        return [ordered]@{ '이름' = (Get-FakeName $Index); '성별' = $Gender; '생년월일' = $birth; '과정' = '과정생'; '센터' = $Center; '따로둘묶음' = $Apart }
    }
    function New-InvLeader([int]$Index, [string]$Center, [string]$Apart = '') {
        return [ordered]@{ '이름' = (Get-FakeName $Index); '센터' = $Center; '과정' = '과정생'; '따로둘묶음' = $Apart; '조' = '' }
    }
    $invWatch = [Diagnostics.Stopwatch]::StartNew()
    # A. b108: 2개 조 8명, 가람 4·나래 4, 조장 가람·나래
    $caseA = @(); for ($i = 0; $i -lt 8; $i++) { $caseA += (New-InvPerson (1000 + $i) @('남', '여')[$i % 2] (1950 + $i * 5) @('가람센터', '나래센터')[[int][Math]::Floor($i / 4)]) }
    Write-InvTiming 'A_b108' (Invoke-InvariantCase 'A_b108' $caseA @((New-InvLeader 1090 '가람센터'), (New-InvLeader 1091 '나래센터')) 2)
    # B. b101: 3개 조 9명, 나래 3명, 조장 나래·다온·라온
    $caseB = @(); $bCenters = @('나래센터', '나래센터', '나래센터', '가람센터', '가람센터', '마루센터', '바른센터', '사랑센터', '아라센터')
    for ($i = 0; $i -lt 9; $i++) { $caseB += (New-InvPerson (1100 + $i) @('남', '여')[$i % 2] (1950 + $i * 4) $bCenters[$i]) }
    Write-InvTiming 'B_b101' (Invoke-InvariantCase 'B_b101' $caseB @((New-InvLeader 1190 '나래센터'), (New-InvLeader 1191 '다온센터'), (New-InvLeader 1192 '라온센터')) 3)
    # C. 조장 없음, 비둘기집(가람 5명/3개 조)과 기운 남녀(남 2·여 7)
    $caseC = @(); $cCenters = @('가람센터', '가람센터', '가람센터', '가람센터', '가람센터', '나래센터', '나래센터', '다온센터', '라온센터')
    for ($i = 0; $i -lt 9; $i++) { $sex = '여'; if ($i -eq 1 -or $i -eq 6) { $sex = '남' }; $caseC += (New-InvPerson (1200 + $i) $sex (1950 + $i * 4) $cCenters[$i]) }
    Write-InvTiming 'C_pigeon' (Invoke-InvariantCase 'C_pigeon' $caseC @() 3)
    # D. 따로 둘 묶음과 조장이 든 묶음: 2개 조 8명
    $caseD = @()
    $dSpec = @(@('가람센터', '가족1'), @('나래센터', '가족1'), @('다온센터', '가족2'), @('라온센터', ''), @('마루센터', '가족2'), @('바른센터', ''), @('가람센터', ''), @('사랑센터', ''))
    for ($i = 0; $i -lt 8; $i++) { $caseD += (New-InvPerson (1300 + $i) @('남', '여')[$i % 2] (1950 + $i * 5) $dSpec[$i][0] $dSpec[$i][1]) }
    Write-InvTiming 'D_apart' (Invoke-InvariantCase 'D_apart' $caseD @((New-InvLeader 1390 '아라센터' '가족2'), (New-InvLeader 1391 '자람센터')) 2)
    # E. 남녀와 센터가 맞섬: 가람 남 3·여 1, 나래 여 3·남 1, 조장 가람·나래
    $caseE = @(); $eSpec = @(@('가람센터', '남'), @('가람센터', '남'), @('가람센터', '남'), @('가람센터', '여'), @('나래센터', '여'), @('나래센터', '여'), @('나래센터', '여'), @('나래센터', '남'))
    for ($i = 0; $i -lt 8; $i++) { $caseE += (New-InvPerson (1400 + $i) $eSpec[$i][1] (1950 + (($i * 7) % 8) * 5) $eSpec[$i][0]) }
    Write-InvTiming 'E_conflict' (Invoke-InvariantCase 'E_conflict' $caseE @((New-InvLeader 1490 '가람센터'), (New-InvLeader 1491 '나래센터')) 2)
    # F. 2개 조 10명, 연령이 기움
    $caseF = @(); $fCenters = @('가람센터', '가람센터', '가람센터', '나래센터', '나래센터', '다온센터', '라온센터', '마루센터', '바른센터', '사랑센터')
    for ($i = 0; $i -lt 10; $i++) { $caseF += (New-InvPerson (1500 + $i) @('남', '여', '여')[$i % 3] @(1950, 1952, 1990, 1954, 1956, 1958, 1960, 1991, 1962, 1964)[$i] $fCenters[$i]) }
    Write-InvTiming 'F_ten' (Invoke-InvariantCase 'F_ten' $caseF @((New-InvLeader 1590 '가람센터'), (New-InvLeader 1591 '아라센터')) 2)
    # G. 3개 조 8명(3·3·2), 가람 3·나래 2, 조장 가람 하나
    $caseG = @(); $gCenters = @('가람센터', '가람센터', '가람센터', '나래센터', '나래센터', '다온센터', '라온센터', '마루센터')
    for ($i = 0; $i -lt 8; $i++) { $caseG += (New-InvPerson (1600 + $i) @('남', '여')[$i % 2] (1950 + $i * 5) $gCenters[$i]) }
    Write-InvTiming 'G_caps' (Invoke-InvariantCase 'G_caps' $caseG @((New-InvLeader 1690 '가람센터')) 3)
    # H. 검수 r2 재현 1(삼각형 4명 2개 조): 같은 센터 둘(가·나)을 떼면 다는 둘 중 하나와 같은 조가 될 수밖에 없음
    $caseH = @((New-InvPerson 1700 '남' 1950 '가람센터'), (New-InvPerson 1701 '여' 1990 '가람센터'), (New-InvPerson 1702 '남' 1960 '나래센터'), (New-InvPerson 1703 '여' 1980 '다온센터'))
    $hLines = @(('{0},{1}' -f (Get-FakeName 1700), (Get-FakeName 1702)), ('{0},{1}' -f (Get-FakeName 1701), (Get-FakeName 1702)))
    $resultH = Invoke-InvariantCase 'H_triangle' $caseH @() 2 $hLines
    Write-InvTiming 'H_triangle' $resultH
    $hRows = @($resultH.program.rows | Where-Object { $_.criterion -eq '4' -and $_.what -match '따로 둘 묶음' })
    Assert-True ($hRows.Count -eq 1 -and $hRows[0].kind -ceq 'unavoidable' -and $hRows[0].basis -ceq 'exhaustive' -and $hRows[0].why -match '모두 따져 보니') ('N-H1 재현 1: ' + (($hRows | ForEach-Object { $_.kind + ' ' + $_.why }) -join ' / '))
    # I. 검수 r2 재현 2(인원 한도와 얽힘, 6명 2개 조): 다별과 떨어져야 할 사람이 셋인데 조 인원이 3명
    $caseI = @((New-InvPerson 1710 '남' 1950 '나래센터'), (New-InvPerson 1711 '여' 1955 '가람센터'), (New-InvPerson 1712 '여' 1960 '가람센터'),
        (New-InvPerson 1713 '여' 1985 '가람센터'), (New-InvPerson 1714 '여' 1990 '가람센터'), (New-InvPerson 1715 '남' 1992 '가람센터'))
    $iLines = @(('{0},{1}' -f (Get-FakeName 1715), (Get-FakeName 1712)), ('{0},{1}' -f (Get-FakeName 1710), (Get-FakeName 1711)),
        ('{0},{1}' -f (Get-FakeName 1714), (Get-FakeName 1712)), ('{0},{1}' -f (Get-FakeName 1712), (Get-FakeName 1713)))
    $resultI = Invoke-InvariantCase 'I_capacity' $caseI @() 2 $iLines
    Write-InvTiming 'I_capacity' $resultI
    Assert-True (@($resultI.program.rows | Where-Object { $_.kind -ceq 'not_found' -or $_.kind -ceq 'unconfirmed' }).Count -eq 0) 'N-H1 재현 2: 못 찾음·추정 없음'
    # J. 검수 r2 N-M1 재현 A 모양(9명 2개 조, 한 센터 8명·다른 센터 1명, 따로둘사람.csv 4줄): 전수 탐색으로 남녀·연령까지 최선
    $jSex = @('남', '남', '남', '여', '여', '여', '남', '여', '여'); $jYear = @(1950, 1955, 1990, 1960, 1985, 1992, 1970, 1975, 1958)
    $caseJ = @(); for ($i = 0; $i -lt 9; $i++) { $center = '가람센터'; if ($i -eq 8) { $center = '나래센터' }; $caseJ += (New-InvPerson (1720 + $i) $jSex[$i] $jYear[$i] $center) }
    $jLines = @(('{0},{1}' -f (Get-FakeName 1720), (Get-FakeName 1721)), ('{0},{1}' -f (Get-FakeName 1722), (Get-FakeName 1726)),
        ('{0},{1}' -f (Get-FakeName 1721), (Get-FakeName 1723)), ('{0},{1}' -f (Get-FakeName 1724), (Get-FakeName 1725)))
    Write-InvTiming 'J_NM1_A' (Invoke-InvariantCase 'J_NM1_A' $caseJ @() 2 $jLines)
    # K. 검수 r2 N-M1 재현 B 모양(8명 2개 조): 가람센터 2·가람지부 1(산하단체 묶음), 누리 2, 별빛, 솔빛, 센터 빈칸, 따로둘묶음 「가족A」 2명,
    #    성별 빈칸 1명, 출생년도 알 수 없음 1명, 조장 가람지부·별빛
    $caseK = @((New-InvPerson 1740 '남' 1950 '가람센터' '가족A'), (New-InvPerson 1741 '여' 1988 '가람센터'), (New-InvPerson 1742 '' 1960 '가람지부'),
        (New-InvPerson 1743 '여' 1991 '누리센터' '가족A'), (New-InvPerson 1744 '남' 0 '누리센터'), (New-InvPerson 1745 '여' 1957 '별빛센터'),
        (New-InvPerson 1746 '남' 1984 '솔빛센터'), (New-InvPerson 1747 '여' 1966 ''))
    Write-InvTiming 'K_NM1_B' (Invoke-InvariantCase 'K_NM1_B' $caseK @((New-InvLeader 1748 '가람지부'), (New-InvLeader 1749 '별빛센터')) 2)
    # L. 검수 r2 L-a: 남 2·여 6, 2개 조(4·4) — 「피할 수 없음」 문구는 「다른 조를 한쪽 성별로 몰게 됨」이고 그 뜻대로 확인
    $caseL = @(); for ($i = 0; $i -lt 8; $i++) { $sex = '여'; if ($i -lt 2) { $sex = '남' }; $caseL += (New-InvPerson (1760 + $i) $sex (1950 + $i * 5) @('가람센터', '나래센터', '다온센터', '라온센터')[$i % 4]) }
    $resultL = Invoke-InvariantCase 'L_share' $caseL @() 2
    Write-InvTiming 'L_share' $resultL
    $lRows = @($resultL.program.rows | Where-Object { $_.criterion -eq '3' -and $_.kind -ceq 'unavoidable' })
    Assert-True ($lRows.Count -eq 2 -and @($lRows | Where-Object { $_.why -match '남 1명이고' -and $_.why -match '다른 조를 한쪽 성별로 몰게 됨' -and $_.why -notmatch '~' }).Count -eq 2) ('L-a·L-c 문구: ' + (($lRows | ForEach-Object { $_.why }) -join ' / '))
    $script:timings['불변식 이름 붙은 사례 초'] = [Math]::Round($invWatch.Elapsed.TotalSeconds, 1)

    # M. 무작위 사례(결정적 생성): 6~10명, 2~3개 조, 따로둘사람.csv 0~5줄, 조장 0~조 수. 세 번에 한 번은 전수 탐색을 끄고(지역 탐색만) 같은 원칙을 확인.
    $script:rng = [long]20261204
    function Get-Rand([int]$Max) { $script:rng = ($script:rng * 1103515245L + 12345L) % 2147483648L; return [int][Math]::Floor(($script:rng / 65536) % $Max) }
    $randomTotals = @{ cases = 0; rows = 0; unavoidable = 0; not_found = 0; unconfirmed = 0; local = 0; apart = 0; draft_unavoidable = 0 }
    # 기본 150개: Windows PowerShell 5.1에서 직접 실행할 때 전체 시험 한도 30분을 고려한 수입니다.
    # 더 많이 돌리려면 환경 변수 STAFF_GROUP_ASSIGN_RANDOM_CASES(예: 400).
    $randomCount = 150
    if ($env:STAFF_GROUP_ASSIGN_RANDOM_CASES) { $randomCount = [int]$env:STAFF_GROUP_ASSIGN_RANDOM_CASES }
    $randomWatch = [Diagnostics.Stopwatch]::StartNew()
    for ($case = 0; $case -lt $randomCount; $case++) {
        $groupCount = 2 + (Get-Rand 2)
        $size = 6 + (Get-Rand 5)
        if ($groupCount -eq 3 -and $size -gt 9) { $size = 9 }
        $pool = @('가람센터', '나래센터', '다온센터', '라온센터', '가람지부')[0..(1 + (Get-Rand 4))]
        $menShare = 2 + (Get-Rand 7)
        $people = @()
        $first = 2000 + $case * 20
        for ($i = 0; $i -lt $size; $i++) {
            $sex = '여'; if ((Get-Rand 10) -lt $menShare) { $sex = '남' }; if ((Get-Rand 15) -eq 0) { $sex = '' }
            $year = 1945 + (Get-Rand 50); if ((Get-Rand 15) -eq 0) { $year = 0 }
            $center = $pool[(Get-Rand $pool.Count)]; if ((Get-Rand 12) -eq 0) { $center = '' }
            $people += (New-InvPerson ($first + $i) $sex $year $center)
        }
        $leaders = @()
        $leaderCount = Get-Rand ($groupCount + 1)
        for ($l = 0; $l -lt $leaderCount; $l++) { $leaders += (New-InvLeader ($first + 15 + $l) (@($pool + @('마루센터'))[(Get-Rand ($pool.Count + 1))])) }
        $lines = @()
        $lineCount = Get-Rand 6
        for ($l = 0; $l -lt $lineCount; $l++) {
            $x = Get-Rand $size; $y = Get-Rand $size
            if ($x -eq $y) { $y = ($x + 1) % $size }
            $line = '{0},{1}' -f (Get-FakeName ($first + $x)), (Get-FakeName ($first + $y))
            if ((Get-Rand 4) -eq 0) { $z = Get-Rand $size; if ($z -ne $x -and $z -ne $y) { $line += ',' + (Get-FakeName ($first + $z)) } }
            $lines += $line
        }
        $limit = -1
        if ($case % 3 -eq 2) { $limit = 0; $randomTotals.local++ }
        if ($lines.Count -gt 0) { $randomTotals.apart++ }
        $result = Invoke-InvariantCase ('M{0:D3}' -f $case) $people $leaders $groupCount ([string[]]$lines) $true $limit 3
        $randomTotals.cases++
        $randomTotals.draft_unavoidable += @($result.program.rows | Where-Object { $_.kind -ceq 'unavoidable' }).Count
        foreach ($name in @('rows', 'unavoidable', 'not_found', 'unconfirmed')) { $randomTotals[$name] += $result[$name] }
    }
    $randomWatch.Stop()
    $script:timings['불변식 무작위 초안에서 피할 수 없음'] = $randomTotals.draft_unavoidable
    $script:timings['불변식 무작위 초'] = [Math]::Round($randomWatch.Elapsed.TotalSeconds, 1)
    $script:timings['불변식 무작위'] =('{0}개(따로둘사람.csv 있음 {1}, 지역 탐색만 {2}), {3}초, 줄 {4}(피할 수 없음 {5}·못 찾음 {6}·추정 {7})' -f $randomTotals.cases, $randomTotals.apart, $randomTotals.local, [Math]::Round($randomWatch.Elapsed.TotalSeconds, 1), $randomTotals.rows, $randomTotals.unavoidable, $randomTotals.not_found, $randomTotals.unconfirmed)

    # N. 조장 배치까지 열거(검수 r3 N3-H1): 과정 1~2개, 조장 2~5명(과정 칸 없는 조장·남는 조장 섞음).
    #    조장을 가장 많이 두는 모든 조장 배치 × 과정마다 모든 참가자 배정을 열거해, 프로그램 검사의 줄을 대조합니다.
    #    「피할 수 없음」(하한) 줄은 조장 배치를 바꿔도 그 묶음을 더 줄일 수 없어야 하고(과정들을 합친 하한이면 합으로),
    #    「프로그램이 못 찾음」은 조장 배치까지 바꾼 더 나은 배정이 실제로 있어야 합니다.
    function Get-LeaderConfigs($Model) {
        $count = $Model.Leaders.Count
        $choices = New-Object 'object[]' $count
        for ($l = 0; $l -lt $count; $l++) {
            $leader = $Model.Leaders[$l]
            $opts = New-Object System.Collections.Generic.List[int]
            if ($leader.Fixed -gt 0) { $opts.Add([int]$leader.Fixed) }
            else {
                $opts.Add(0)
                foreach ($group in $Model.Groups) { if ($leader.Course -lt 0 -or $leader.Course -eq $group.Course) { $opts.Add([int]$group.No) } }
            }
            $choices[$l] = $opts.ToArray()
        }
        $all = New-Object System.Collections.Generic.List[object]
        $digits = New-Object int[] $count
        $most = 0
        while ($true) {
            $used = @{}; $ok = $true; $placedCount = 0
            $config = New-Object int[] $count
            for ($l = 0; $l -lt $count; $l++) {
                $no = $choices[$l][$digits[$l]]; $config[$l] = $no
                if ($no -gt 0) { if ($used.ContainsKey($no)) { $ok = $false }; $used[$no] = $true; $placedCount++ }
            }
            if ($ok) {
                if ($placedCount -gt $most) { $most = $placedCount; $all.Clear() }
                if ($placedCount -eq $most) { $all.Add($config) }
            }
            $i = $count - 1
            while ($i -ge 0) { $digits[$i]++; if ($digits[$i] -lt $choices[$i].Count) { break }; $digits[$i] = 0; $i-- }
            if ($i -lt 0) { break }
        }
        return , $all
    }
    function Get-KeyPair($St, $Record, [int]$Kg) {
        for ($j = 0; $j -lt $St.keyGlobal.Count; $j++) { if ([int]$St.keyGlobal[$j] -eq $Kg) { return , ([long[]]@($Record.kc[$j], $Record.kq[$j])) } }
        return , ([long[]]@(0, 0))
    }
    function Add-Vec([long[]]$A, [long[]]$B) { $r = New-Object long[] $A.Count; for ($i = 0; $i -lt $A.Count; $i++) { $r[$i] = $A[$i] + $B[$i] }; return , $r }
    function Test-LinvRows([string]$Label, $Model, $Rows, $Courses, $CurInfo, $PerConfig) {
        Test-VacancyUnavoidable (Get-DirectLeaderFits $Model) $Rows $Label
        $courses = $Courses; $perConfig = $PerConfig
        foreach ($row in $Rows) {
            $parts = ([string]$row.signature).Split('|')
            $c = [int]$row.course_index
            $isKey = (@('4', '5') -ccontains $parts[0] -and $parts.Count -ge 3 -and @('unknown', 'none', 'spare') -cnotcontains $parts[1])
            $isShare = (@('2', '3') -ccontains $parts[0] -and $parts.Count -ge 2 -and @('unknown', 'course', 'share') -cnotcontains $parts[1])
            if (-not ($isKey -or $isShare) -or -not $CurInfo.ContainsKey($c)) { continue }
            $St0 = $CurInfo[$c].St; $prog = $CurInfo[$c].program
            $problem = ''
            if ($isKey) {
                $kg = [int]$Model.KeyIds[$parts[2]]
                $cur = Get-KeyPair $St0 $prog $kg
                $curAll = [long[]]@(0, 0); foreach ($cc in $courses) { $one = Get-KeyPair $CurInfo[$cc].St $CurInfo[$cc].program $kg; $curAll = [long[]]@(($curAll[0] + $one[0]), ($curAll[1] + $one[1])) }
                if ($row.kind -ceq 'unavoidable' -and $row.basis -ceq 'bound') {
                    foreach ($entry in $perConfig) { foreach ($r in $entry[$c].records) { $pair = Get-KeyPair $entry[$c].St $r $kg; if (Get-PairLess $pair[0] $pair[1] $cur[0] $cur[1]) { $problem = '「피할 수 없음(하한)」인데 조장 배치까지 바꾸면 그 묶음을 더 줄이는 배정이 있음' } } }
                }
                elseif ($row.kind -ceq 'unavoidable' -and $row.basis -ceq 'bound_all') {
                    foreach ($entry in $perConfig) {
                        $sum = [long[]]@(0, 0)
                        foreach ($cc in $courses) {
                            $low = $null
                            foreach ($r in $entry[$cc].records) { $pair = Get-KeyPair $entry[$cc].St $r $kg; if ($null -eq $low -or (Get-PairLess $pair[0] $pair[1] $low[0] $low[1])) { $low = $pair } }
                            $sum = [long[]]@(($sum[0] + $low[0]), ($sum[1] + $low[1]))
                        }
                        if (Get-PairLess $sum[0] $sum[1] $curAll[0] $curAll[1]) { $problem = '「피할 수 없음(과정들을 합친 하한)」인데 조장 배치까지 바꾸면 합이 더 작은 배정이 있음' }
                    }
                }
                elseif ($row.kind -ceq 'unavoidable' -and $row.basis -ceq 'exhaustive') {
                    foreach ($entry in $perConfig) {
                        foreach ($r in $entry[$c].records) {
                            $pair = Get-KeyPair $entry[$c].St $r $kg
                            if (-not (Get-PairLess $pair[0] $pair[1] $cur[0] $cur[1])) { continue }
                            $worse = $false
                            for ($j = 0; $j -lt $St0.keyGlobal.Count; $j++) {
                                $other = [int]$St0.keyGlobal[$j]; if ($other -eq $kg) { continue }
                                $mine = Get-KeyPair $St0 $prog $other; $theirs = Get-KeyPair $entry[$c].St $r $other
                                if (Get-PairLess $mine[0] $mine[1] $theirs[0] $theirs[1]) { $worse = $true; break }
                            }
                            if (-not $worse) { $problem = '「피할 수 없음(모두 따져 봄)」인데 조장 배치까지 바꾸면 다른 묶음을 나쁘게 하지 않고 줄이는 배정이 있음' }
                        }
                    }
                }
                elseif ($row.kind -ceq 'unavoidable') { $problem = "기준 4·5 「피할 수 없음」의 근거가 없음($($row.basis))" }
            }
            else {
                $g = $CurInfo[$c].local[[int]$parts[$parts.Count - 1]]
                $isGender = $parts[0] -ceq '3'
                if ($row.kind -ceq 'unavoidable') {
                    if ($row.basis -cne 'exhaustive') { $problem = "남녀·연령 「피할 수 없음」의 근거가 없음($($row.basis))" }
                    foreach ($entry in $perConfig) {
                        foreach ($r in $entry[$c].records) {
                            $rs = $r.gS[$g]; if (-not $isGender) { $rs = $r.aS[$g] }
                            if ($rs -eq 1) { continue }
                            $upto = 1; if (-not $isGender) { $upto = 3 }
                            if (Get-LexLess $prog.vec $r.vec $upto) { continue }
                            $newOut = $false
                            for ($h = 0; $h -lt $St0.G; $h++) {
                                if ($h -eq $g) { continue }
                                if ($isGender -and $r.gS[$h] -eq 1 -and $prog.gS[$h] -ne 1) { $newOut = $true }
                                if (-not $isGender -and $r.aS[$h] -eq 1 -and $prog.aS[$h] -ne 1) { $newOut = $true }
                            }
                            if (-not $newOut) { $problem = '「피할 수 없음(모두 따져 봄)」인데 조장 배치까지 바꾸면 이 조를 비율에 맞추는 배정이 있음' }
                        }
                    }
                }
            }
            Assert-True (-not $problem) ("조장 불변식 ${Label}: {0} — {1} {2} 기준 {3}: {4} [{5}]" -f $problem, $row.group, $row.kind, $row.criterion, $row.what, $row.why)
        }
    }
    $script:xrng = [long]1
    function Get-XRand([int]$Max) { $script:xrng = ($script:xrng * 1103515245L + 12345L) % 2147483648L; return [int][Math]::Floor(($script:xrng / 65536) % $Max) }
    $script:linvWork = $null
    function Invoke-LeaderInvariantCase([string]$Label, $People, $LeaderRows, [string]$GroupsSpec, [int]$EditSeed = -1) {
        if (-not $script:linvWork) { $script:linvWork = New-Work 'linv' }
        $round = 'linv-' + $Label
        $roster = Join-Path $inputs ('조장불변식_' + $Label + '.csv')
        Write-FakeCsv $roster $People @('이름', '성별', '생년월일', '과정', '센터')
        $leaderPath = Join-Path $inputs ('조장불변식_' + $Label + '_조장.csv')
        Write-FakeCsv $leaderPath $LeaderRows @('이름', '센터', '과정')
        $model = (Get-Inputs $script:linvWork $round @{ roster = $roster; leaders = $leaderPath } '2027-03-06').model
        $decision = Get-GroupDecision $model $GroupsSpec 0
        Set-GroupLayout $model $decision.groups
        Invoke-Assignment $model
        $programAssign = [int[]]$model.Assign.Clone()
        $programLeaders = [int[]]$model.LeaderGroup.Clone()
        $check = Test-GroupCriteria $model
        Assert-True (@($check.rows | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) "조장 불변식 ${Label}: 프로그램 배정에 「프로그램이 못 찾음」"
        $courses = @(); foreach ($group in $model.Groups) { if ($courses -notcontains [int]$group.Course) { $courses += [int]$group.Course } }
        $info = @{}
        foreach ($c in $courses) {
            $local = @{}; $at = 0
            foreach ($group in $model.Groups) { if ($group.Course -eq $c) { $local[[int]$group.No] = $at; $at++ } }
            $members = @(); $placed = @()
            for ($p = 0; $p -lt $model.People.Count; $p++) { if ($local.ContainsKey($programAssign[$p])) { $members += $p; $placed += $local[$programAssign[$p]] } }
            $St = New-CourseState $model $c ([int[]]$members) ([int[]]$placed)
            $info[$c] = @{ local = $local; members = [int[]]$members; placed = [int[]]$placed; St = $St; program = (Get-FastRecord $St); assignments = (Get-BalancedAssignments $members.Count $at) }
        }
        $programTotal = New-Object long[] 6
        foreach ($c in $courses) { $programTotal = Add-Vec $programTotal $info[$c].program.vec }
        # 조장 배치마다 과정별 기록(같은 과정에 같은 조장 묶음이면 다시 쓰기)
        $configs = Get-LeaderConfigs $model
        $cache = @{}
        $perConfig = New-Object System.Collections.Generic.List[object]
        foreach ($config in $configs) {
            $model.LeaderGroup = [int[]]$config.Clone()
            $entry = @{}
            foreach ($c in $courses) {
                $parts = @()
                foreach ($group in $model.Groups) {
                    if ($group.Course -ne $c) { continue }
                    $keys = @(); for ($l = 0; $l -lt $model.Leaders.Count; $l++) { if ($config[$l] -eq $group.No) { $keys += (Get-KeyText $model.Leaders[$l]) } }
                    $parts += (($keys | Sort-Object) -join '+')
                }
                $sig = '{0}#{1}' -f $c, ($parts -join '/')
                if (-not $cache.ContainsKey($sig)) {
                    $St = New-CourseState $model $c $info[$c].members $info[$c].placed
                    $records = Get-AllRecords $St $info[$c].assignments
                    $minVec = $null
                    foreach ($r in $records) { if ($null -eq $minVec -or (Get-LexLess $r.vec $minVec 5)) { $minVec = $r.vec } }
                    $cache[$sig] = @{ St = $St; records = $records; min = $minVec }
                }
                $entry[$c] = $cache[$sig]
            }
            $perConfig.Add($entry)
        }
        $model.LeaderGroup = $programLeaders
        $model.Assign = $programAssign
        $bestTotal = $null
        foreach ($entry in $perConfig) {
            $t = New-Object long[] 6
            foreach ($c in $courses) { $t = Add-Vec $t $entry[$c].min }
            if ($null -eq $bestTotal -or (Get-LexLess $t $bestTotal 5)) { $bestTotal = $t }
        }
        $counts = @{ rows = 0; unavoidable = 0; unconfirmed = 0; edited = 0; edited_unavoidable = 0; bound_all = 0; optimal = [int](-not (Get-LexLess $bestTotal $programTotal 5)) }
        $curInfo = @{}
        foreach ($c in $courses) { $curInfo[$c] = @{ St = $info[$c].St; program = $info[$c].program; local = $info[$c].local } }
        foreach ($row in $check.rows) {
            $counts.rows++
            if ($row.kind -ceq 'unavoidable') {
                $counts.unavoidable++
                if ($row.basis -ceq 'bound_all') { $counts.bound_all++ }
            }
            if ($row.kind -ceq 'unconfirmed') { $counts.unconfirmed++ }
        }
        Test-LinvRows $Label $model $check.rows $courses $curInfo $perConfig
        # 검수 r5 권장 3: 직원 수정 뒤 버전의 「피할 수 없음」 줄 전체도 같은 열거와 맞춥니다. 무작위 조장 수정(아무 조장을 지금과 다른
        # 아무 조로, 조장 목록 밖 자리 포함)과 같은 과정 참가자 맞바꾸기를 두 번 누적합니다(과정 인원은 그대로라 열거를 다시 씀).
        if ($EditSeed -ge 0) {
            $script:xrng = [long]$EditSeed
            for ($editRound = 1; $editRound -le 2; $editRound++) {
                $l = Get-XRand $model.Leaders.Count
                $targets = @($model.Groups | Where-Object { $_.No -ne $model.LeaderGroup[$l] } | ForEach-Object { [int]$_.No })
                if ($targets.Count -gt 0) { $null = Invoke-EditChange $model @{ op = 'leader'; group = $targets[(Get-XRand $targets.Count)]; name = $model.Leaders[$l].Display; row = $model.Leaders[$l].Row } ('v00{0} 수정 1' -f ($editRound + 1)) }
                $pairs = @()
                for ($p = 0; $p -lt $model.People.Count; $p++) {
                    for ($q = $p + 1; $q -lt $model.People.Count; $q++) {
                        if ($model.People[$p].Course -eq $model.People[$q].Course -and $model.Assign[$p] -ne $model.Assign[$q]) { $pairs += , @($p, $q) }
                    }
                }
                if ($pairs.Count -gt 0) {
                    $pick = $pairs[(Get-XRand $pairs.Count)]
                    $null = Invoke-EditChange $model @{ op = 'swap'; a = @{ group = $model.Assign[$pick[0]]; name = $model.People[$pick[0]].Display; row = $model.People[$pick[0]].Row }; b = @{ group = $model.Assign[$pick[1]]; name = $model.People[$pick[1]].Display; row = $model.People[$pick[1]].Row } } ('v00{0} 수정 2' -f ($editRound + 1))
                }
                $editedCheck = Test-GroupCriteria $model
                $curEdit = @{}
                foreach ($c in $courses) {
                    $members = @(); $placed = @()
                    for ($p = 0; $p -lt $model.People.Count; $p++) { if ($info[$c].local.ContainsKey($model.Assign[$p])) { $members += $p; $placed += $info[$c].local[$model.Assign[$p]] } }
                    $St = New-CourseState $model $c ([int[]]$members) ([int[]]$placed)
                    $curEdit[$c] = @{ St = $St; program = (Get-FastRecord $St); local = $info[$c].local }
                }
                $counts.edited++
                $counts.edited_unavoidable += @($editedCheck.rows | Where-Object { $_.kind -ceq 'unavoidable' }).Count
                Test-LinvRows ('{0} 수정 v00{1}' -f $Label, ($editRound + 1)) $model $editedCheck.rows $courses $curEdit $perConfig
            }
        }
        return $counts
    }
    function New-LinvPerson([int]$Index, [string]$Gender, [int]$Year, [string]$Course, [string]$Center) {
        return [ordered]@{ '이름' = (Get-FakeName $Index); '성별' = $Gender; '생년월일' = ('{0}-05-05' -f $Year); '과정' = $Course; '센터' = $Center }
    }
    function New-LinvLeader([int]$Index, [string]$Center, [string]$Course = '') { return [ordered]@{ '이름' = (Get-FakeName $Index); '센터' = $Center; '과정' = $Course } }
    $linvWatch = [Diagnostics.Stopwatch]::StartNew()
    $linvTotals = @{ cases = 0; rows = 0; unavoidable = 0; unconfirmed = 0; optimal = 0; edited = 0; edited_unavoidable = 0 }
    $linvCases = New-Object System.Collections.Generic.List[object]
    # 검수 r3 재현 1: 두 과정 한 조씩, 과정 칸 없는 조장 둘(바꾸면 어긋남 0)
    $linvCases.Add(@('R1', @((New-LinvPerson 4100 '남' 1950 '과정생' '가람센터'), (New-LinvPerson 4101 '여' 1990 '과정생' '누리센터'), (New-LinvPerson 4102 '남' 1950 '희망반' '별빛센터'), (New-LinvPerson 4103 '여' 1990 '희망반' '솔빛센터')),
        @((New-LinvLeader 4190 '가람센터'), (New-LinvLeader 4191 '별빛센터')), '과정생=1,희망반=1'))
    # 재현 2 축소판: 과정마다 6명 2개 조, 가람·별빛 둘씩, 과정 칸 없는 조장 넷(가람 둘, 별빛 둘)
    $r2People = @(); for ($i = 0; $i -lt 6; $i++) { $center = '다온센터'; if ($i -lt 2) { $center = '가람센터' } elseif ($i -ge 4) { $center = ('기타{0}센터' -f $i) }; $r2People += (New-LinvPerson (4200 + $i) @('남', '여')[$i % 2] (1950 + $i * 7) '과정생' $center) }
    for ($i = 0; $i -lt 6; $i++) { $center = '라온센터'; if ($i -lt 2) { $center = '별빛센터' } elseif ($i -ge 4) { $center = ('딴{0}센터' -f $i) }; $r2People += (New-LinvPerson (4210 + $i) @('남', '여')[$i % 2] (1950 + $i * 7) '희망반' $center) }
    $linvCases.Add(@('R2', $r2People, @((New-LinvLeader 4290 '가람센터'), (New-LinvLeader 4291 '가람센터'), (New-LinvLeader 4292 '별빛센터'), (New-LinvLeader 4293 '별빛센터')), '과정생=2,희망반=2'))
    # 재현 3: 한 과정 8명 2개 조(가람 4명), 그 과정 조장 셋(가람 둘·별빛 하나) — 조장이 조보다 많음
    $r3People = @(); for ($i = 0; $i -lt 8; $i++) { $center = ('기타{0}센터' -f $i); if ($i -lt 4) { $center = '가람센터' }; $r3People += (New-LinvPerson (4300 + $i) @('남', '여')[$i % 2] (1950 + $i * 5) '과정생' $center) }
    $linvCases.Add(@('R3', $r3People, @((New-LinvLeader 4390 '가람센터' '과정생'), (New-LinvLeader 4391 '가람센터' '과정생'), (New-LinvLeader 4392 '별빛센터' '과정생')), '과정생=2'))
    # 같은 센터 조장이 어느 과정에든 놓여야 하는 경우(과정들을 합친 하한): 두 과정 모두 가람 참가자, 조장 넷 중 가람 셋
    $abPeople = @(); for ($i = 0; $i -lt 5; $i++) { $center = ('갑{0}센터' -f $i); if ($i -lt 2) { $center = '가람센터' }; $abPeople += (New-LinvPerson (4400 + $i) @('남', '여')[$i % 2] (1950 + $i * 9) '과정생' $center) }
    for ($i = 0; $i -lt 5; $i++) { $center = ('을{0}센터' -f $i); if ($i -lt 2) { $center = '가람센터' }; $abPeople += (New-LinvPerson (4410 + $i) @('남', '여')[$i % 2] (1950 + $i * 9) '희망반' $center) }
    $linvCases.Add(@('AB', $abPeople, @((New-LinvLeader 4490 '가람센터'), (New-LinvLeader 4491 '가람센터'), (New-LinvLeader 4492 '가람센터'), (New-LinvLeader 4493 '별빛센터')), '과정생=2,희망반=2'))
    # 무작위(결정적): 과정 1~2개, 과정마다 4~6명·2개 조, 조장 2~5명(셋 중 둘은 과정 칸 없음), 센터 3~4개
    $script:lrng = [long]20261205
    function Get-LRand([int]$Max) { $script:lrng = ($script:lrng * 1103515245L + 12345L) % 2147483648L; return [int][Math]::Floor(($script:lrng / 65536) % $Max) }
    $linvRandom = 24
    if ($env:STAFF_GROUP_ASSIGN_LEADER_CASES) { $linvRandom = [int]$env:STAFF_GROUP_ASSIGN_LEADER_CASES }
    for ($case = 0; $case -lt $linvRandom; $case++) {
        $courseNames = @('과정생'); if ((Get-LRand 3) -gt 0) { $courseNames += '희망반' }
        $pool = @('가람센터', '나래센터', '다온센터', '라온센터')[0..(2 + (Get-LRand 2))]
        $people = @(); $first = 6000 + $case * 30
        $spec = @()
        foreach ($courseName in $courseNames) {
            $size = 4 + (Get-LRand 3)
            for ($i = 0; $i -lt $size; $i++) { $people += (New-LinvPerson ($first + $people.Count) @('남', '여')[(Get-LRand 2)] (1945 + (Get-LRand 50)) $courseName $pool[(Get-LRand $pool.Count)]) }
            $spec += ('{0}=2' -f $courseName)
        }
        $leaderRowsL = @()
        $leaderCount = 2 + (Get-LRand 4)
        for ($l = 0; $l -lt $leaderCount; $l++) {
            $course = ''; if ((Get-LRand 3) -eq 0) { $course = $courseNames[(Get-LRand $courseNames.Count)] }
            $leaderRowsL += (New-LinvLeader ($first + 20 + $l) $pool[(Get-LRand $pool.Count)] $course)
        }
        $linvCases.Add(@(('LR{0:D2}' -f $case), $people, $leaderRowsL, ($spec -join ',')))
    }
    # 검수 r4 M4-1: 조장이 조보다 적음 — 과정 칸 없는 조장을 같은 센터 참가자가 없는 과정의 빈 조에 두어야 최소
    $linvCases.Add(@('M4', @((New-LinvPerson 4800 '남' 1984 '과정생' '가람센터'), (New-LinvPerson 4801 '여' 1966 '과정생' '누리센터'), (New-LinvPerson 4802 '여' 1976 '희망반' '가람센터'),
        (New-LinvPerson 4803 '여' 1989 '희망반' '다솜센터'), (New-LinvPerson 4804 '남' 1988 '희망반' '별빛센터'), (New-LinvPerson 4805 '남' 1979 '희망반' '누리센터')),
        @((New-LinvLeader 4890 '가람센터'), (New-LinvLeader 4891 '솔빛센터' '희망반')), '과정생=1,희망반=2'))
    # 무작위(결정적) 조장이 조보다 적음: 2과정, 과정마다 2개 조·4~6명, 조장 1~3명(셋 중 둘은 과정 칸 없음)
    for ($case = 0; $case -lt [Math]::Max(1, [int]($linvRandom / 3)); $case++) {
        $pool = @('가람센터', '나래센터', '다온센터', '라온센터')[0..(2 + (Get-LRand 2))]
        $people = @(); $first = 8000 + $case * 30
        foreach ($courseName in @('과정생', '희망반')) {
            $size = 4 + (Get-LRand 3)
            for ($i = 0; $i -lt $size; $i++) { $people += (New-LinvPerson ($first + $people.Count) @('남', '여')[(Get-LRand 2)] (1945 + (Get-LRand 50)) $courseName $pool[(Get-LRand $pool.Count)]) }
        }
        $leaderRowsL = @()
        $leaderCount = 1 + (Get-LRand 3)
        for ($l = 0; $l -lt $leaderCount; $l++) {
            $course = ''; if ((Get-LRand 3) -eq 0) { $course = @('과정생', '희망반')[(Get-LRand 2)] }
            $leaderRowsL += (New-LinvLeader ($first + 20 + $l) $pool[(Get-LRand $pool.Count)] $course)
        }
        $linvCases.Add(@(('LS{0:D2}' -f $case), $people, $leaderRowsL, '과정생=2,희망반=2'))
    }
    $linvIndex = 0
    foreach ($item in $linvCases) {
        # 둘에 하나는 직원 수정 두 번 뒤의 「피할 수 없음」 줄도 열거와 맞춥니다(검수 r5 권장 3).
        $editSeed = -1
        if ($linvIndex % 2 -eq 0) { $editSeed = 7000 + $linvIndex }
        $linvIndex++
        $result = Invoke-LeaderInvariantCase $item[0] $item[1] $item[2] $item[3] $editSeed
        $linvTotals.cases++
        foreach ($name in @('rows', 'unavoidable', 'unconfirmed', 'optimal', 'edited', 'edited_unavoidable')) { $linvTotals[$name] += $result[$name] }
        if ($item[0] -ceq 'AB') {
            Assert-True ($result.bound_all -gt 0) 'AB: 조장 목록대로 충원한 배치의 과정 합 하한이 유지되어야 함'
            $script:timings['불변식 AB 과정 합 하한 줄'] = $result.bound_all
        }
        if (@('R1', 'R2', 'R3', 'AB', 'M4') -ccontains $item[0]) {
            Assert-True ($result.optimal -eq 1) ("조장 불변식 {0}: 프로그램이 조장 배치까지 따진 전체 최소가 아님" -f $item[0])
            Assert-True ($result.unconfirmed -eq 0) ("조장 불변식 {0}: 「더 고르게 하지 못함(추정)」이 남음" -f $item[0])
        }
    }
    $linvWatch.Stop()
    $script:timings['불변식 조장 배치 열거'] = ('{0}개(재현 R1~R3·AB·M4, 조장이 조보다 적은 무작위 포함), {1}초, 줄 {2}(피할 수 없음 {3}·추정 {4}), 프로그램 = 조장 배치까지 따진 전체 최소 {5}개, 직원 수정 뒤 버전 {6}개의 피할 수 없음 줄 {7}개도 열거와 맞음' -f $linvTotals.cases, [Math]::Round($linvWatch.Elapsed.TotalSeconds, 1), $linvTotals.rows, $linvTotals.unavoidable, $linvTotals.unconfirmed, $linvTotals.optimal, $linvTotals.edited, $linvTotals.edited_unavoidable)
    $invWatch.Stop()
    $script:timings['불변식 전체 초'] = [Math]::Round($invWatch.Elapsed.TotalSeconds, 1)
    Pass ('14 전수 불변식(A~G, 검수 r2 재현 H 삼각형·I 인원 한도·J/K N-M1·L 남녀 비율 몫, 무작위 {0}개, 조장 배치까지 열거한 {1}개: 검수 r3 재현 R1~R3·과정 칸 없는 조장·남는 조장): 최소 계산 = 전수 최소, 전수 탐색 초안 = 전수 최소, 「피할 수 없음」은 하한이거나 문구대로, 「프로그램이 못 찾음」은 전체 목표가 더 나은 배정이 있을 때만' -f $randomTotals.cases, $linvTotals.cases)

    # ---------- 15. 조장의 과정 배치와 남는 조장(검수 r3 N3-H1), 숫자 뒤 조사(L3-a), 못 찾음 이어받기(L3-b) ----------
    $w15 = New-Work 'leader-place'
    # 재현 1: 두 과정 한 조씩, 과정 칸 없는 조장 둘 → 바꿔 두면 어긋남 0
    $r1Roster = Join-Path $inputs 'r3재현1.csv'
    Write-FakeCsv $r1Roster @((New-LinvPerson 4500 '남' 1950 '과정생' '가람센터'), (New-LinvPerson 4501 '여' 1990 '과정생' '누리센터'), (New-LinvPerson 4502 '남' 1950 '희망반' '별빛센터'), (New-LinvPerson 4503 '여' 1990 '희망반' '솔빛센터')) @('이름', '성별', '생년월일', '과정', '센터')
    $r1Leaders = Join-Path $inputs 'r3재현1_조장.csv'
    Write-FakeCsv $r1Leaders @((New-LinvLeader 4590 '가람센터'), (New-LinvLeader 4591 '별빛센터')) @('이름', '센터', '과정')
    $d15a = Invoke-Tool $w15 'Draft' 0 @('-Round', 'r1', '-Roster', $r1Roster, '-Leaders', $r1Leaders, '-Groups', '과정생=1,희망반=1', '-EventDate', '2027-03-06')
    Assert-True (@($d15a.violations | Where-Object { $_.criterion -eq '5' -or $_.criterion -eq '4' }).Count -eq 0) ('N3-H1 재현 1: 조장을 과정 사이에서 바꿔 두면 같은 센터 줄이 없어야 함: ' + (($d15a.violations | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / '))
    # 재현 2: 과정마다 16명 2개 조, 가람·별빛 둘씩, 과정 칸 없는 조장 넷 → 0줄
    $r2Rows = @()
    for ($i = 0; $i -lt 16; $i++) { $center = ('갑{0}센터' -f $i); if ($i -lt 2) { $center = '가람센터' }; $r2Rows += (New-LinvPerson (4600 + $i) @('남', '여')[$i % 2] (1950 + $i * 3) '과정생' $center) }
    for ($i = 0; $i -lt 16; $i++) { $center = ('을{0}센터' -f $i); if ($i -lt 2) { $center = '별빛센터' }; $r2Rows += (New-LinvPerson (4620 + $i) @('남', '여')[$i % 2] (1950 + $i * 3) '희망반' $center) }
    $r2Roster = Join-Path $inputs 'r3재현2.csv'
    Write-FakeCsv $r2Roster $r2Rows @('이름', '성별', '생년월일', '과정', '센터')
    $r2Leaders = Join-Path $inputs 'r3재현2_조장.csv'
    Write-FakeCsv $r2Leaders @((New-LinvLeader 4690 '가람센터'), (New-LinvLeader 4691 '가람센터'), (New-LinvLeader 4692 '별빛센터'), (New-LinvLeader 4693 '별빛센터')) @('이름', '센터', '과정')
    $d15b = Invoke-Tool $w15 'Draft' 0 @('-Round', 'r2', '-Roster', $r2Roster, '-Leaders', $r2Leaders, '-Groups', '과정생=2,희망반=2', '-EventDate', '2027-03-06')
    Assert-True (@($d15b.violations).Count -eq 0) ('N3-H1 재현 2: 0줄이어야 함: ' + (($d15b.violations | ForEach-Object { $_.group + ' ' + $_.what + ' ' + $_.kind }) -join ' / '))
    # 재현 3: 조장이 조보다 많음 → 별빛 조장을 쓰고 가람 조장 하나가 남음, 겹침 3
    $r3Rows = @(); for ($i = 0; $i -lt 8; $i++) { $center = ('기타{0}센터' -f $i); if ($i -lt 4) { $center = '가람센터' }; $r3Rows += (New-LinvPerson (4700 + $i) @('남', '여')[$i % 2] (1950 + $i * 5) '과정생' $center) }
    $r3Roster = Join-Path $inputs 'r3재현3.csv'
    Write-FakeCsv $r3Roster $r3Rows @('이름', '성별', '생년월일', '과정', '센터')
    $r3Leaders = Join-Path $inputs 'r3재현3_조장.csv'
    Write-FakeCsv $r3Leaders @((New-LinvLeader 4790 '가람센터' '과정생'), (New-LinvLeader 4791 '가람센터' '과정생'), (New-LinvLeader 4792 '별빛센터' '과정생')) @('이름', '센터', '과정')
    $d15c = Invoke-Tool $w15 'Draft' 0 @('-Round', 'r3', '-Roster', $r3Roster, '-Leaders', $r3Leaders, '-Groups', '과정생=2', '-EventDate', '2027-03-06')
    $spare15 = @($d15c.violations | Where-Object { $_.what -match '남는 조장' })
    Assert-True ($spare15.Count -eq 1 -and $spare15[0].what -notmatch (Get-FakeName 4792)) ('N3-H1 재현 3: 남는 조장은 가람 조장이어야 함: ' + (($spare15 | ForEach-Object { $_.what }) -join ' / '))
    $review15c = Get-Content -LiteralPath (Join-Path (Get-VersionDir $w15 'r3' 'v001') 'review.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-True ($review15c.center_excess.center_excess_total -eq 3) ('N3-H1 재현 3: 겹침 3이어야 함: ' + $review15c.center_excess.center_excess_total)
    $leaderRows15 = @($d15c.violations | Where-Object { $_.criterion -eq '5' -and $_.what -match '같은 센터' })
    Assert-True ($leaderRows15.Count -eq 1 -and $leaderRows15[0].kind -ceq 'unavoidable' -and $leaderRows15[0].why -match '겹침 3이 가장 적고') ('N3-H1 재현 3 「피할 수 없음」 문구: ' + (($leaderRows15 | ForEach-Object { $_.why }) -join ' / '))
    # L3-a: 숫자 뒤 조사. 「겹침 4이」, 「여 2이라」 같은 꼴이 나오면 안 됩니다.
    foreach ($pair in @(@('2', '가'), @('3', '이'), @('4', '가'), @('10', '이'), @('15', '가'), @('0', '이'))) { Assert-True ((Get-Josa $pair[0] '이' '가') -ceq $pair[1]) ('L3-a 숫자 조사: ' + $pair[0]) }
    $josaModel = (Get-Inputs $w15 'josa' @{ roster = $r3Roster } '2027-03-06').model
    foreach ($person in $josaModel.People) { if ($person.Course -ge 0) { $person.Gender = 0; $person.GenderText = '남' } }
    $josaModel.People[0].Gender = 1; $josaModel.People[1].Gender = 1
    Set-GroupLayout $josaModel ([int[]]@(2, 0, 0))
    Invoke-Assignment $josaModel
    $josaRows = @((Test-GroupCriteria $josaModel).rows | Where-Object { $_.criterion -eq '3' })
    Assert-True ($josaRows.Count -gt 0 -and @($josaRows | Where-Object { $_.why -match '여 2라 ' }).Count -eq $josaRows.Count) ('L3-a: 「여 2라」: ' + (($josaRows | ForEach-Object { $_.why }) -join ' / '))
    # L3-b: 앞 버전의 「프로그램이 못 찾음」은 이 버전에서 증거를 다시 찾았을 때만 이어받음
    $editModel = @{ Groups = (New-Object System.Collections.Generic.List[object]) }
    $editModel.Groups.Add(@{ No = 1; Course = 0; Cap = 4 })
    $nowRow = [ordered]@{ group = '1조'; group_no = 1; course = '과정생'; course_index = 0; criterion = '4'; what = 'x'; why = ''; kind = ''; kind_text = ''; edit = ''; excess = 1; signature = '4|1|c:가람'; reason = '이유.'; basis = '' }
    Set-ViolationKind $nowRow 'unconfirmed' ''
    $previous = @{ review = @{ violations = @(@{ signature = '4|1|c:가람'; kind = 'not_found'; what = 'x'; edit = '' }) } }
    Set-EditClassification $editModel @{ rows = @($nowRow) } $previous @() 'v002'
    Assert-True ($nowRow.kind -ceq 'unconfirmed') ('L3-b: 증거 없는 「못 찾음」을 이어받음: ' + $nowRow.kind)
    Pass '15 조장 과정 배치·남는 조장(검수 r3 재현 1~3), 숫자 뒤 조사(L3-a), 못 찾음 이어받기(L3-b)'

    # ---------- 16. 128명 3과정·과정 칸 없는 조장 16명 무작위 5벌(검수 r3 빈도 시험) ----------
    # 과정 칸 없는 목록으로 만든 초안이, 같은 조장에게 과정 칸을 채운 목록(조장마다 같은 센터 참가자 비율이 가장 낮은 과정)으로
    # 만든 초안보다 조장과 같은 센터 줄(기준 5)이 많지 않아야 하고, 「피할 수 없음」은 채운 초안이 더 낮은 겹침을 보이면 안 됩니다
    # (채운 배치도 과정 칸 없는 목록에서 고를 수 있는 배치이므로). 과정들을 합친 하한이면 과정 합으로 비교합니다.
    $w16 = New-Work 'leader-128'
    $centers16 = @($script:FakeCenters + @('푸른', '맑은', '고요', '새봄'))
    $script:rng16 = [long]424242
    function Get-Rand16([int]$Max) { $script:rng16 = ($script:rng16 * 1103515245L + 12345L) % 2147483648L; return [int][Math]::Floor(($script:rng16 / 65536) % $Max) }
    $sizes16 = @(@('과정생', 72, 9), @('희망반', 32, 4), @('행복반', 24, 3))
    $watch16 = [Diagnostics.Stopwatch]::StartNew()
    $report16 = @()
    foreach ($set in 1..5) {
        $people16 = @(); $heavy16 = @{}; $idx = 0
        foreach ($spec in $sizes16) {
            $h = @($centers16[(Get-Rand16 20)], $centers16[(Get-Rand16 20)], $centers16[(Get-Rand16 20)])
            $heavy16[$spec[0]] = $h
            for ($i = 0; $i -lt $spec[1]; $i++) {
                $center = $centers16[(Get-Rand16 20)]; if ((Get-Rand16 10) -lt 5) { $center = $h[(Get-Rand16 3)] }
                $people16 += [ordered]@{ '이름' = (Get-FakeName (5000 + $set * 300 + $idx)); '성별' = @('남', '여')[(Get-Rand16 2)]; '생년월일' = ('{0}-05-05' -f (1945 + (Get-Rand16 50))); '과정' = $spec[0]; '센터' = $center + '센터' }
                $idx++
            }
        }
        $free16 = @()
        for ($l = 0; $l -lt 16; $l++) {
            $center = $centers16[(Get-Rand16 20)]
            if ((Get-Rand16 10) -lt 6) { $allHeavy = @($heavy16['과정생'] + $heavy16['희망반'] + $heavy16['행복반']); $center = $allHeavy[(Get-Rand16 $allHeavy.Count)] }
            $free16 += [ordered]@{ '이름' = (Get-FakeName (9000 + $set * 40 + $l)); '센터' = $center + '센터'; '과정' = '' }
        }
        $cap16 = @{ '과정생' = 9; '희망반' = 4; '행복반' = 3 }
        $filled16 = @()
        foreach ($one in $free16) {
            $best = $null; $bestShare = [double]::MaxValue
            foreach ($spec in $sizes16) {
                if ($cap16[$spec[0]] -le 0) { continue }
                $share = @($people16 | Where-Object { $_['과정'] -eq $spec[0] -and $_['센터'] -eq $one['센터'] }).Count / $spec[2]
                if ($share -lt $bestShare) { $bestShare = $share; $best = $spec[0] }
            }
            $cap16[$best]--
            $filled16 += [ordered]@{ '이름' = $one['이름']; '센터' = $one['센터']; '과정' = $best }
        }
        $roster16 = Join-Path $inputs ("128_$set.csv"); Write-FakeCsv $roster16 $people16 @('이름', '성별', '생년월일', '과정', '센터')
        $freePath = Join-Path $inputs ("128_$set" + '_조장.csv'); Write-FakeCsv $freePath $free16 @('이름', '센터', '과정')
        $filledPath = Join-Path $inputs ("128_$set" + '_조장채움.csv'); Write-FakeCsv $filledPath $filled16 @('이름', '센터', '과정')
        $res16 = @{}
        foreach ($variant in @(@('free', $freePath), @('filled', $filledPath))) {
            $model16 = (Get-Inputs $w16 ('s{0}{1}' -f $set, $variant[0]) @{ roster = $roster16; leaders = $variant[1] } '2027-03-06').model
            Set-GroupLayout $model16 (Get-GroupDecision $model16 '과정생=9,희망반=4,행복반=3' 0).groups
            Invoke-Assignment $model16
            $check16 = Test-GroupCriteria $model16
            $keyC16 = @{}
            foreach ($m in $check16.measures) { for ($k = 0; $k -lt $m.state.keyGlobal.Count; $k++) { $keyC16[('{0}|{1}' -f $m.course, $model16.KeyInfo[$m.state.keyGlobal[$k]].key)] = $m.measure.keyC[$k] } }
            $res16[$variant[0]] = @{ rows = $check16.rows; c5 = @($check16.rows | Where-Object { $_.criterion -eq '5' -and $_.what -match '같은 센터' }).Count; keyC = $keyC16 }
        }
        Assert-True (@($res16.free.rows | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) "128명 $set 번: 프로그램 초안에 「프로그램이 못 찾음」"
        Assert-True ($res16.free.c5 -le $res16.filled.c5) ("128명 {0}번: 과정 칸 없는 조장의 기준 5 줄 {1} > 과정 칸을 채운 경우 {2}" -f $set, $res16.free.c5, $res16.filled.c5)
        foreach ($row in $res16.free.rows) {
            if ($row.kind -cne 'unavoidable' -or @('4', '5') -cnotcontains $row.criterion) { continue }
            $parts = ([string]$row.signature).Split('|'); if ($parts.Count -lt 3 -or @('unknown', 'none', 'spare') -ccontains $parts[1]) { continue }
            if ($row.basis -ceq 'bound_all') {
                $mine = 0; $theirs = 0
                foreach ($cc in 0..2) { $key = '{0}|{1}' -f $cc, $parts[2]; if ($res16.free.keyC.ContainsKey($key)) { $mine += $res16.free.keyC[$key] }; if ($res16.filled.keyC.ContainsKey($key)) { $theirs += $res16.filled.keyC[$key] } }
            }
            else {
                $key = '{0}|{1}' -f $row.course_index, $parts[2]
                $mine = $res16.free.keyC[$key]; $theirs = 0; if ($res16.filled.keyC.ContainsKey($key)) { $theirs = $res16.filled.keyC[$key] }
            }
            Assert-True ($theirs -ge $mine) ("128명 {0}번: 거짓 「피할 수 없음」 {1} {2} (채운 배치의 겹침 {3} < {4})" -f $set, $row.group, $row.what, $theirs, $mine)
        }
        $report16 += ('{0}/{1}(추정 {2})' -f $res16.free.c5, $res16.filled.c5, @($res16.free.rows | Where-Object { $_.kind -ceq 'unconfirmed' }).Count)
    }
    $watch16.Stop()
    $script:timings['128명 과정 칸 없는 조장 5벌'] = ('기준 5 줄 과정 칸 없음/채움 {0}, {1}초' -f ($report16 -join ', '), [Math]::Round($watch16.Elapsed.TotalSeconds, 1))
    # 200명, 과정 칸 없는 조장 30명(남는 조장 5명): 시간이 크게 늘지 않아야 함
    $free200 = @()
    for ($i = 0; $i -lt 30; $i++) { $center = $script:FakeCenters[$i % 16] + '센터'; if ($i % 5 -eq 0) { $center = '큰센터' }; $free200 += @{ course = ''; center = $center } }
    $free200Path = Join-Path $inputs 'e9_조장_과정없음.csv'
    Write-FakeCsv $free200Path (New-FakeLeaders $free200 2400) $script:FakeLeaderColumns
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $d200 = Invoke-Tool $w13e 'Draft' 0 @('-Round', '조장과정없음', '-Roster', $e9Roster, '-Leaders', $free200Path, '-EventDate', '2027-03-06', '-Groups', '과정생=15,희망반=6,행복반=4')
    $watch.Stop()
    $script:timings['e9 과정 칸 없는 조장 30명 Draft 초'] = [Math]::Round($watch.Elapsed.TotalSeconds, 1)
    Assert-True ($watch.Elapsed.TotalSeconds -lt 60) "e9(과정 칸 없는 조장) 초안이 60초를 넘었습니다: $($watch.Elapsed.TotalSeconds)"
    Assert-True (@($d200.violations | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) 'e9(과정 칸 없는 조장)에서 「프로그램이 못 찾음」이 나옴'
    Pass ('16 128명 과정 칸 없는 조장 5벌: 기준 5 줄이 과정 칸을 채운 경우보다 많지 않음, 거짓 「피할 수 없음」 0, 200명 과정 칸 없는 조장 {0}초' -f $script:timings['e9 과정 칸 없는 조장 30명 Draft 초'])

    # 17·22의 독립 계산. 검사 상태, 증거 찾기, 하한을 쓰지 않고 실제 자리 배열에서 다시 셉니다.
    function Get-EditCourseRecord($Model, [int]$Course, [int[]]$Assign, [int[]]$Leaders) {
        $groups = @{}
        foreach ($g in $Model.Groups) {
            if ($g.Course -eq $Course) { $groups[$g.No] = @{ members = @{}; leaders = @{}; shares = [int[]]@(0, 0, 0, 0) } }
        }
        $totals = [int[]]@(0, 0, 0, 0)
        for ($i = 0; $i -lt $Assign.Length; $i++) {
            if (-not $groups.ContainsKey($Assign[$i])) { continue }
            $g = $groups[$Assign[$i]]
            $person = $Model.People[$i]
            foreach ($k in @($person.Center) + @($person.Apart)) {
                if ($k -ge 0) { $g.members[[int]$k]++ }
            }
            if ($person.Gender -lt 2) { $g.shares[$person.Gender]++; $totals[$person.Gender]++ }
            if ($person.AgeGroup -lt 2) { $g.shares[2 + $person.AgeGroup]++; $totals[2 + $person.AgeGroup]++ }
        }
        for ($i = 0; $i -lt $Leaders.Length; $i++) {
            if (-not $groups.ContainsKey($Leaders[$i])) { continue }
            $g = $groups[$Leaders[$i]]
            $leader = $Model.Leaders[$i]
            foreach ($k in @($leader.Center) + @($leader.Apart)) {
                if ($k -ge 0) { $g.leaders[[int]$k]++ }
            }
        }
        $vec = [long[]]@(0, 0, 0, 0, 0, 0); $keys = @{}; $gender = @{}; $age = @{}
        foreach ($no in $groups.Keys) {
            $g = $groups[$no]
            foreach ($k in $g.members.Keys) {
                $n = $g.members[$k]; $l = [int]$g.leaders[$k]
                $overlap = $n - [int]($l -eq 0)
                $concentration = [long]($n + $l) * ($n + $l) - [long]$l * $l
                if (-not $keys.ContainsKey($k)) { $keys[$k] = [long[]]@(0, 0) }
                $keys[$k][0] += $overlap; $keys[$k][1] += $concentration
                $vec[0] += $overlap; $vec[1] += $concentration
            }
            for ($d = 0; $d -le 2; $d += 2) {
                $a = $g.shares[$d]; $b = $g.shares[$d + 1]
                $known = $a + $b; $total = $totals[$d] + $totals[$d + 1]
                $gap = [long]$a * $total - $totals[$d] * $known
                if ($d -eq 0) { $gender[$no] = $gap * $gap } else { $age[$no] = $gap * $gap }
                $vec[$d + 3] += $gap * $gap
                if ($totals[$d] -gt 0 -and $totals[$d + 1] -gt 0 -and
                    [Math]::Abs($a - $b) -gt ($known % 2) -and [Math]::Abs($gap) -ge $total) { $vec[$d + 2]++ }
            }
        }
        return @{ vec = $vec; keys = $keys; gender = $gender; age = $age }
    }

    function Test-EditLineImproved($Row, $Before, $After, $Model) {
        $parts = $Row.signature.Split('|')
        if ($parts[0] -cin @('4', '5')) {
            $key = [int]$Model.KeyIds[$parts[2]]
            $a = $After.keys[$key]; $b = $Before.keys[$key]
            if ($null -eq $a) { $a = [long[]]@(0, 0) }
            if ($null -eq $b) { $b = [long[]]@(0, 0) }
            return (Get-PairLess $a[0] $a[1] $b[0] $b[1])
        }
        $no = [int]$Row.group_no
        if ($parts[0] -ceq '3') { return ($After.gender[$no] -lt $Before.gender[$no]) }
        return ($After.age[$no] -lt $Before.age[$no])
    }

    function Test-DirectImprovementAbsent($Model, $Rows, [string]$Label, $Stats) {
        $fits = Get-DirectLeaderFits $Model
        Test-VacancyUnavoidable $fits $Rows $Label
        $proofs = @($Rows | Where-Object { $_.kind -ceq 'unavoidable' })
        $Stats.proofs += $proofs.Count
        foreach ($course in 0..($Model.Courses.Count - 1)) {
            $checked = @($proofs | Where-Object { $_.course_index -eq $course -and $_.group_no -gt 0 -and $_.signature -notlike '5|none|*' })
            if (-not $checked.Count) { continue }
            $sizes = @{}
            foreach ($g in $Model.Groups) { if ($g.Course -eq $course) { $sizes[$g.No] = 0 } }
            $people = @()
            for ($p = 0; $p -lt $Model.People.Count; $p++) {
                if ($sizes.ContainsKey($Model.Assign[$p])) { $people += $p; $sizes[$Model.Assign[$p]]++ }
            }
            $old = Get-EditCourseRecord $Model $course $Model.Assign $Model.LeaderGroup
            $trial = [int[]]$Model.Assign.Clone()
            foreach ($a in $people) {
                $from = $Model.Assign[$a]
                foreach ($to in $sizes.Keys) {
                    if ($sizes[$from] -ne $sizes[$to] + 1) { continue }
                    $trial[$a] = $to
                    $new = Get-EditCourseRecord $Model $course $trial $Model.LeaderGroup
                    $trial[$a] = $from
                    if (-not (Get-LexLess $new.vec $old.vec 5)) { continue }
                    foreach ($row in $checked) {
                        Assert-True (-not (Test-EditLineImproved $row $old $new $Model)) "$Label $($row.signature): 참가자 $a 옮기기로 나아짐"
                    }
                }
                foreach ($b in $people) {
                    $to = $Model.Assign[$b]
                    if ($b -le $a -or $to -eq $from) { continue }
                    $trial[$a] = $to; $trial[$b] = $from
                    $new = Get-EditCourseRecord $Model $course $trial $Model.LeaderGroup
                    $trial[$a] = $from; $trial[$b] = $to
                    if (-not (Get-LexLess $new.vec $old.vec 5)) { continue }
                    foreach ($row in $checked) {
                        Assert-True (-not (Test-EditLineImproved $row $old $new $Model)) "$Label $($row.signature): 참가자 $a, $b 맞바꾸기로 나아짐"
                    }
                }
            }
        }
    }

    function Test-EditWitnessImprovement($Model, $Row, $Example, [int[]]$Assign, [int[]]$Leaders) {
        if ($Example.kind -ceq 'fill') {
            $g = @($Model.Groups | Where-Object { $_.No -eq $Example.to })[0]
            $l = $Model.Leaders[$Example.a]
            return ($Leaders[$Example.a] -eq 0 -and $Leaders -notcontains $Example.to -and
                $l.Fixed -in @(0, $g.No) -and $l.Course -in @(-1, $g.Course))
        }
        $newLeaders = $Leaders
        $courses = @($Row.course_index)
        if ($Example.kind -ceq 'participant') {
            if ($Assign[$Example.a] -ne $Example.from) { return $false }
            $trial = [int[]]$Assign.Clone()
            if ($Example.b -ge 0) {
                if ($Assign[$Example.b] -ne $Example.to) { return $false }
                $trial[$Example.b] = $Example.from
            }
            else {
                $fromCount = 0; $toCount = 0
                foreach ($no in $Assign) {
                    if ($no -eq $Example.from) { $fromCount++ }
                    if ($no -eq $Example.to) { $toCount++ }
                }
                if ($fromCount -ne $toCount + 1) { return $false }
            }
            $trial[$Example.a] = $Example.to
        }
        else {
            Assert-True ($Example.kind -ceq 'leader') '배정 예 종류'
            $change = $Example.move
            if ($Leaders[$change.a] -ne $change.groupA) { return $false }
            if ($change.b -ge 0) {
                if ($Leaders[$change.b] -ne $change.groupB) { return $false }
            }
            elseif ($Leaders -contains $change.groupB) { return $false }
            $courseOf = @{}; foreach ($g in $Model.Groups) { $courseOf[$g.No] = $g.Course }
            for ($i = 0; $i -lt $Assign.Length; $i++) {
                $fromCourse = $courseOf[$Assign[$i]]
                $toCourse = $courseOf[$Example.assignment[$i]]
                if ($fromCourse -ne $toCourse -and ($fromCourse -in $change.courses -or $toCourse -in $change.courses)) { return $false }
            }
            $newLeaders = [int[]]$Leaders.Clone()
            $newLeaders[$change.a] = $change.groupB
            if ($change.b -ge 0) { $newLeaders[$change.b] = $change.groupA }
            $trial = $Example.assignment
            $courses = $change.courses
        }
        $oldTotal = [long[]]@(0, 0, 0, 0, 0, 0); $newTotal = [long[]]@(0, 0, 0, 0, 0, 0)
        $lineBetter = $false
        foreach ($course in $courses) {
            $old = Get-EditCourseRecord $Model $course $Assign $Leaders
            $new = Get-EditCourseRecord $Model $course $trial $newLeaders
            if ($course -eq $Row.course_index) { $lineBetter = Test-EditLineImproved $Row $old $new $Model }
            for ($j = 0; $j -lt 6; $j++) { $oldTotal[$j] += $old.vec[$j]; $newTotal[$j] += $new.vec[$j] }
        }
        return ($lineBetter -and (Get-LexLess $newTotal $oldTotal 5))
    }

    # ---------- 17. 직원이 조장을 다른 과정 조에 넣은 뒤의 분류(검수 r4 H4-1), 조장이 비는 조(M4-1), 조장 목록의 조·과정 칸 모순(L4-a) ----------
    $w17 = New-Work 'leader-edit'
    function New-GroupLeader([int]$Index, [string]$Center, [string]$Course, [string]$Group) { return [ordered]@{ '이름' = (Get-FakeName $Index); '센터' = $Center; '과정' = $Course; '조' = $Group } }
    $h4People = @((New-LinvPerson 7000 '남' 1964 '과정생' '누리센터'), (New-LinvPerson 7001 '여' 1980 '과정생' '별빛센터'), (New-LinvPerson 7002 '남' 1970 '과정생' '누리센터'),
        (New-LinvPerson 7003 '여' 1978 '희망반' '가람센터'), (New-LinvPerson 7004 '남' 1995 '희망반' '별빛센터'))
    $h4Roster = Join-Path $inputs 'r4재현H.csv'
    Write-FakeCsv $h4Roster $h4People @('이름', '성별', '생년월일', '과정', '센터')
    $leaderB = Get-FakeName 7091
    foreach ($variant in @(
            @('A', @((New-GroupLeader 7090 '가람센터' '' ''), (New-GroupLeader 7091 '누리센터' '희망반' '2')), @('이름', '센터', '과정', '조')),
            @('B', @((New-LinvLeader 7090 '솔빛센터' '희망반'), (New-LinvLeader 7091 '누리센터' '희망반')), @('이름', '센터', '과정')))) {
        $leaderPath = Join-Path $inputs ('r4재현H_' + $variant[0] + '_조장.csv')
        Write-FakeCsv $leaderPath $variant[1] $variant[2]
        $round = 'h4' + $variant[0]
        $d17 = Invoke-Tool $w17 'Draft' 0 @('-Round', $round, '-Roster', $h4Roster, '-Leaders', $leaderPath, '-Groups', '과정생=1,희망반=1', '-EventDate', '2027-03-06')
        Write-Request $w17 $round 'h4' ('{{"changes":[{{"op":"leader","group":1,"name":"{0}"}}]}}' -f $leaderB)
        $v17 = Invoke-Tool $w17 'Revise' 0 @('-Round', $round, '-Version', 'v001', '-Digest', $d17.digest, '-Request', 'h4')
        $rows17 = @($v17.violations | Where-Object { $_.group -ceq '1조' -and ($_.criterion -eq '4' -or $_.criterion -eq '5') })
        Assert-True ($rows17.Count -ge 2 -and @($rows17 | Where-Object { $_.criterion -eq '5' -and $_.what -match $leaderB }).Count -eq 1) ("H4-1 재현 {0}: 1조 기준 4·5 줄이 있어야 함: {1}" -f $variant[0], (($rows17 | ForEach-Object { $_.what }) -join ' / '))
        Assert-True (@($rows17 | Where-Object { $_.kind -cne 'staff_edit' }).Count -eq 0) ("H4-1 재현 {0}: 조장을 다른 과정 조에 넣어 생긴 줄은 직원 수정 때문: {1}" -f $variant[0], (($rows17 | ForEach-Object { $_.what + ' ' + $_.kind }) -join ' / '))
        Assert-True (@($v17.violations | Where-Object { $_.kind -ceq 'not_found' -or ($_.kind -ceq 'unavoidable' -and $_.why -match '지금이 그 배치') -and $_.group -ceq '1조' }).Count -eq 0) ("H4-1 재현 {0}: 거짓 「피할 수 없음」·「못 찾음」" -f $variant[0])
        # 첫 겹(검사): 직원이 옮긴 조장을 고정으로 세지 않으므로, 분류 전 검사부터 1조 줄이 「피할 수 없음」이 아니어야 함
        $model17 = (Get-Inputs $w17 ($round + 'm') @{ roster = $h4Roster; leaders = $leaderPath } '2027-03-06').model
        Set-GroupLayout $model17 (Get-GroupDecision $model17 '과정생=1,희망반=1' 0).groups
        Invoke-Assignment $model17
        $null = Invoke-EditChange $model17 @{ op = 'leader'; group = 1; name = $leaderB } 'v002 수정 1'
        $raw17 = @((Test-GroupCriteria $model17).rows | Where-Object { $_.group -ceq '1조' -and ($_.criterion -eq '4' -or $_.criterion -eq '5') })
        Assert-True ($raw17.Count -ge 2 -and @($raw17 | Where-Object { $_.kind -ceq 'unavoidable' }).Count -eq 0) ("H4-1 재현 {0}: 검사가 직원이 옮긴 조장 자리를 고정으로 셈: {1}" -f $variant[0], (($raw17 | ForEach-Object { $_.what + ' ' + $_.kind + ' ' + $_.basis }) -join ' / '))
    }
    # M4-1: 조장이 조보다 적을 때 과정 칸 없는 조장을 같은 센터 참가자가 없는 과정의 빈 조에 둠 → 기준 4·5 어긋남 0
    $m4People = @((New-LinvPerson 7100 '남' 1984 '과정생' '가람센터'), (New-LinvPerson 7101 '여' 1966 '과정생' '누리센터'), (New-LinvPerson 7102 '여' 1976 '희망반' '가람센터'),
        (New-LinvPerson 7103 '여' 1989 '희망반' '다솜센터'), (New-LinvPerson 7104 '남' 1988 '희망반' '별빛센터'), (New-LinvPerson 7105 '남' 1979 '희망반' '누리센터'))
    $m4Roster = Join-Path $inputs 'r4재현M.csv'; Write-FakeCsv $m4Roster $m4People @('이름', '성별', '생년월일', '과정', '센터')
    $m4Leaders = Join-Path $inputs 'r4재현M_조장.csv'; Write-FakeCsv $m4Leaders @((New-LinvLeader 7190 '가람센터' ''), (New-LinvLeader 7191 '솔빛센터' '희망반')) @('이름', '센터', '과정')
    $m17 = Invoke-Tool $w17 'Draft' 0 @('-Round', 'm4', '-Roster', $m4Roster, '-Leaders', $m4Leaders, '-Groups', '과정생=1,희망반=2', '-EventDate', '2027-03-06')
    Assert-True (@($m17.violations | Where-Object { $_.criterion -eq '4' -or ($_.criterion -eq '5' -and $_.what -match '같은 센터') }).Count -eq 0) ('M4-1 재현: 기준 4·5 어긋남 0이어야 함: ' + (($m17.violations | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / '))
    # M4-1 다듬기: 첫 배치가 앞 조에 둔 경우에도 「빈 조로 옮기기」가 찾음(첫 배치를 일부러 1조에 두고 다듬기만 돌림)
    $mm = (Get-Inputs $w17 'm4m' @{ roster = $m4Roster; leaders = $m4Leaders } '2027-03-06').model
    Set-GroupLayout $mm (Get-GroupDecision $mm '과정생=1,희망반=2' 0).groups
    $mm.Assign = New-Object int[] $mm.People.Count
    $freeAt = -1; for ($l = 0; $l -lt $mm.Leaders.Count; $l++) { if ($mm.Leaders[$l].Course -lt 0) { $freeAt = $l } }
    $mm.LeaderGroup = New-Object int[] 2
    $mm.LeaderGroup[$freeAt] = 1; $mm.LeaderGroup[1 - $freeAt] = 2
    for ($c = 0; $c -lt $mm.Courses.Count; $c++) { Invoke-CourseAssignment $mm $c }
    Invoke-LeaderRefinement $mm
    Assert-True ($mm.LeaderGroup[$freeAt] -eq 3) ('M4-1 다듬기: 과정 칸 없는 조장을 희망반의 빈 조로 옮겨야 함: ' + ($mm.LeaderGroup -join ','))
    # L4-a: 조장 목록의 조 칸(희망반 조)과 과정 칸(과정생)이 어긋남 → 「프로그램이 못 찾음」이 아니라 자료 부족(확인 필요)과 needs_check
    $l4People = @((New-LinvPerson 7200 '남' 1984 '과정생' '가람센터'), (New-LinvPerson 7201 '여' 1966 '과정생' '누리센터'), (New-LinvPerson 7202 '여' 1976 '희망반' '별빛센터'), (New-LinvPerson 7203 '남' 1989 '희망반' '다솜센터'))
    $l4Roster = Join-Path $inputs 'r4재현L.csv'; Write-FakeCsv $l4Roster $l4People @('이름', '성별', '생년월일', '과정', '센터')
    $l4Leaders = Join-Path $inputs 'r4재현L_조장.csv'; Write-FakeCsv $l4Leaders @((New-GroupLeader 7290 '솔빛센터' '과정생' '2'), (New-GroupLeader 7291 '하늘센터' '과정생' '')) @('이름', '센터', '과정', '조')
    $l17 = Invoke-Tool $w17 'Draft' 0 @('-Round', 'l4', '-Roster', $l4Roster, '-Leaders', $l4Leaders, '-Groups', '과정생=1,희망반=1', '-EventDate', '2027-03-06')
    $c1 = @(Get-Rows $l17 '1')
    Assert-True ($c1.Count -eq 1 -and $c1[0].kind -ceq 'missing_data' -and $c1[0].why -match '확인 필요' -and $c1[0].why -notmatch '찾아 확인함') ('L4-a: 조·과정 칸 모순은 확인 필요: ' + (($c1 | ForEach-Object { $_.kind + ' ' + $_.why }) -join ' / '))
    Assert-True (@($l17.violations | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 0) 'L4-a: 「프로그램이 못 찾음」이 남음'
    Assert-True (@($l17.needs_check | Where-Object { $_.what -ceq '조장 조·과정 확인 필요' }).Count -eq 1) 'L4-a: needs_check 에 조장 조·과정 확인 필요'
    # 무작위(결정적): 조장 수 = 조 수 + 0~2, 과정 칸 없는 조장 약 60%, 조 칸 약 15%. 초안 → 무작위 조장 수정(v002) → 무작위 참가자
    # 맞바꾸기·옮기기(v003). 수정으로 새로 생긴 줄(앞 버전에 없거나 무엇이가 달라진 줄)이 「피할 수 없음」·「프로그램이 못 찾음」이면 실패.
    $script:erng = [long]20261212
    function Get-ERand([int]$Max) { $script:erng = ($script:erng * 1103515245L + 12345L) % 2147483648L; return [int][Math]::Floor(($script:erng / 65536) % $Max) }
    function Get-NewRows($Rows, $Previous) {
        $old = @{}; foreach ($row in $Previous) { $old[[string]$row.signature] = [string]$row.what }
        return @($Rows | Where-Object { -not $old.ContainsKey([string]$_.signature) -or $old[[string]$_.signature] -cne $_.what })
    }
    function Test-NewlyPossibleRows($Model, $Check, $Previous, [string]$Label, $Stats) {
        $old = @{}
        foreach ($row in $Previous.review.violations) {
            if ($row.kind -ceq 'unavoidable') { $old[$row.signature] = $row.what }
        }
        $cases = @()
        foreach ($row in $Check.rows) {
            $sig = $row.signature
            if ($row.kind -cne 'not_found' -or -not $old.ContainsKey($sig) -or $old[$sig] -cne $row.what) { continue }
            $example = $Check.witnesses[$sig]
            Assert-True ($null -ne $example) "$Label ${sig}: 다시 해 볼 배정 예가 필요함"
            Assert-True (Test-EditWitnessImprovement $Model $row $example $Model.Assign $Model.LeaderGroup) "$Label ${sig}: 지금 배정에서도 예가 나아지지 않음"
            $wasPossible = Test-EditWitnessImprovement $Model $row $example $Previous.assign $Previous.leaders
            $cases += @{ row = $row; wasPossible = $wasPossible }
            if ($example.kind -ceq 'fill') { $Stats.opened_vacancy++ }
            if ($example.kind -ceq 'leader') { $Stats.opened_leader++ }
            if ($wasPossible) { $Stats.already_possible++ } else { $Stats.opened++ }
        }
        return $cases
    }

    function Assert-TransitionLabels($Cases, [string]$Label) {
        foreach ($case in $Cases) {
            $row = $case.row
            if ($case.wasPossible) {
                Assert-True ($row.kind -ceq 'not_found' -and -not $row.edit) "$Label $($row.signature): 앞 버전에서도 가능한 예에 이번 수정 번호를 붙임"
            }
            else {
                Assert-True ($row.kind -ceq 'staff_edit' -and $row.edit -ceq $Label -and $row.why.Contains('예:')) "$Label $($row.signature): 처음 가능한 예에 이번 수정 번호가 없음"
            }
        }
    }

    function Get-EditSnapshot($Model, $Rows) {
        return @{ review = @{ violations = $Rows; assignment = (Get-AssignmentRecord $Model) }
            assign = [int[]]$Model.Assign.Clone(); leaders = [int[]]$Model.LeaderGroup.Clone() }
    }
    $editCount = 60
    if ($env:STAFF_GROUP_ASSIGN_EDIT_CASES) { $editCount = [int]$env:STAFF_GROUP_ASSIGN_EDIT_CASES }
    $editStats = [ordered]@{ cases = 0; leader = 0; cross = 0; participant = 0; created = 0; raw_false = 0; opened = 0; opened_vacancy = 0; opened_leader = 0; already_possible = 0; bad = 0; proofs = 0; off_course = 0; off_fixed = 0 }
    $watch17 = [Diagnostics.Stopwatch]::StartNew()
    $courseList17 = @('과정생', '희망반', '행복반')
    for ($case = 0; $case -lt $editCount; $case++) {
        $courseCount = 1 + (Get-ERand 3)
        $pool = @('가람센터', '누리센터', '별빛센터', '솔빛센터')[0..(1 + (Get-ERand 3))]
        $people = @(); $spec = @(); $groupTotal = 0; $first = 20000 + $case * 40
        for ($c = 0; $c -lt $courseCount; $c++) {
            $g = 1 + (Get-ERand 3); $groupTotal += $g
            $size = $g * 2 + (Get-ERand 4)
            for ($i = 0; $i -lt $size; $i++) { $people += (New-LinvPerson ($first + $people.Count) @('남', '여')[(Get-ERand 2)] (1945 + (Get-ERand 50)) $courseList17[$c] $pool[(Get-ERand $pool.Count)]) }
            $spec += ('{0}={1}' -f $courseList17[$c], $g)
        }
        $leaderRows = @(); $usedNo = @{}
        $leaderTotal = $groupTotal + (Get-ERand 3)
        for ($l = 0; $l -lt $leaderTotal; $l++) {
            $course = ''; if ((Get-ERand 10) -ge 6) { $course = $courseList17[(Get-ERand $courseCount)] }
            $no = ''; if ((Get-ERand 100) -lt 15) { $pick = 1 + (Get-ERand $groupTotal); if (-not $usedNo.ContainsKey($pick)) { $usedNo[$pick] = $true; $no = [string]$pick } }
            $leaderRows += (New-GroupLeader ($first + 30 + $l) $pool[(Get-ERand $pool.Count)] $course $no)
        }
        $roster = Join-Path $inputs ('수정분류_' + $case + '.csv'); Write-FakeCsv $roster $people @('이름', '성별', '생년월일', '과정', '센터')
        $leaderPath = Join-Path $inputs ('수정분류_' + $case + '_조장.csv'); Write-FakeCsv $leaderPath $leaderRows @('이름', '센터', '과정', '조')
        $model = (Get-Inputs $w17 ('e' + $case) @{ roster = $roster; leaders = $leaderPath } '2027-03-06').model
        Set-GroupLayout $model (Get-GroupDecision $model ($spec -join ',') 0).groups
        Invoke-Assignment $model
        $rows0 = Get-Items (Test-GroupCriteria $model).rows
        Test-DirectImprovementAbsent $model $rows0 "무작위 $case 초안" $editStats
        $previous = Get-EditSnapshot $model $rows0
        $history = New-Object System.Collections.Generic.List[object]
        # v002: 무작위 조장 하나를 지금과 다른 조로
        $l = Get-ERand $model.Leaders.Count
        $targets = @($model.Groups | Where-Object { $_.No -ne $model.LeaderGroup[$l] } | ForEach-Object { [int]$_.No })
        if ($targets.Count -eq 0) { continue }
        $to = $targets[(Get-ERand $targets.Count)]
        # 무작위 표본을 유지하고, 일부에서는 조 칸 또는 과정 칸을 어기는 자리를 우선 고릅니다.
        $courseOf17 = Get-CourseOfNo $model
        if ($case % 3 -lt 2) {
            for ($j = 0; $j -lt $model.Leaders.Count; $j++) {
                $pick = ($l + $j) % $model.Leaders.Count
                $leader = $model.Leaders[$pick]
                $outside = @($model.Groups | Where-Object { $_.No -ne $model.LeaderGroup[$pick] -and (
                    ($case % 3 -eq 0 -and $leader.Fixed -gt 0 -and $_.No -ne $leader.Fixed) -or
                    ($case % 3 -eq 1 -and $leader.Course -ge 0 -and $_.Course -ne $leader.Course)) })
                if (-not $outside.Count) { continue }
                $l = $pick; $to = $outside[0].No
                break
            }
        }
        $fromNo = $model.LeaderGroup[$l]
        if ($fromNo -le 0 -or $courseOf17[[int]$fromNo] -ne $courseOf17[[int]$to]) { $editStats.cross++ }
        $history.Add((Invoke-EditChange $model @{ op = 'leader'; group = $to; name = $model.Leaders[$l].Display; row = $model.Leaders[$l].Row } 'v002 수정 1'))
        Update-GroupCaps $model
        $editStats.leader++
        if ($model.Leaders[$l].Fixed -gt 0 -and $model.Leaders[$l].Fixed -ne $to) { $editStats.off_fixed++ }
        if ($model.Leaders[$l].Course -ge 0 -and $model.Leaders[$l].Course -ne $courseOf17[$to]) { $editStats.off_course++ }
        $check1 = Test-GroupCriteria $model
        $opened1 = @(Test-NewlyPossibleRows $model $check1 $previous "무작위 $case v002" $editStats)
        $new1 = Get-NewRows $check1.rows $rows0
        $editStats.raw_false += @($new1 | Where-Object { $_.kind -ceq 'unavoidable' -or $_.kind -ceq 'not_found' }).Count
        Set-EditClassification $model $check1 $previous $history.ToArray() 'v002'
        Test-DirectImprovementAbsent $model $check1.rows "무작위 $case v002" $editStats
        Assert-TransitionLabels $opened1 'v002 수정 1'
        foreach ($row in $new1) {
            $editStats.created++
            if ($row.kind -ceq 'unavoidable' -or $row.kind -ceq 'not_found') { $editStats.bad++; throw ('H4-1 무작위 {0} 조장 수정: 새 줄 {1} {2} 이 {3}' -f $case, $row.group, $row.what, $row.kind_text) }
        }
        # v003: 무작위 참가자 맞바꾸기 또는 옮기기(조장 수정은 앞 수정으로 남아 있음)
        $rows1 = Get-Items $check1.rows
        $previous = Get-EditSnapshot $model $rows1
        $a = Get-ERand $model.People.Count
        $ga = $model.Assign[$a]
        if ((Get-ERand 2) -eq 0) {
            $others = @(); for ($p = 0; $p -lt $model.People.Count; $p++) { if ($model.Assign[$p] -ne $ga) { $others += $p } }
            if ($others.Count -eq 0) { continue }
            $b = $others[(Get-ERand $others.Count)]
            $change = @{ op = 'swap'; a = @{ group = $ga; name = $model.People[$a].Display; row = $model.People[$a].Row }; b = @{ group = $model.Assign[$b]; name = $model.People[$b].Display; row = $model.People[$b].Row } }
        }
        else {
            $targets = @($model.Groups | Where-Object { $_.No -ne $ga } | ForEach-Object { [int]$_.No })
            if ($targets.Count -eq 0) { continue }
            $change = @{ op = 'move'; person = @{ group = $ga; name = $model.People[$a].Display; row = $model.People[$a].Row }; to = $targets[(Get-ERand $targets.Count)] }
        }
        $history.Add((Invoke-EditChange $model $change 'v003 수정 1'))
        Update-GroupCaps $model
        $editStats.participant++
        $check2 = Test-GroupCriteria $model
        $opened2 = @(Test-NewlyPossibleRows $model $check2 $previous "무작위 $case v003" $editStats)
        $new2 = Get-NewRows $check2.rows $rows1
        $editStats.raw_false += @($new2 | Where-Object { $_.kind -ceq 'unavoidable' -or $_.kind -ceq 'not_found' }).Count
        Set-EditClassification $model $check2 $previous $history.ToArray() 'v003'
        Test-DirectImprovementAbsent $model $check2.rows "무작위 $case v003" $editStats
        Assert-TransitionLabels $opened2 'v003 수정 1'
        foreach ($row in $new2) {
            $editStats.created++
            if ($row.kind -ceq 'unavoidable' -or $row.kind -ceq 'not_found') { $editStats.bad++; throw ('H4-1 무작위 {0} 참가자 수정: 새 줄 {1} {2} 이 {3}' -f $case, $row.group, $row.what, $row.kind_text) }
        }
        # 앞 수정(조장)으로 생긴 「직원 수정 때문」 줄이 v003 에서 같은 줄이면 그대로 이어받음
        foreach ($row in $check2.rows) {
            $before = @($rows1 | Where-Object { $_.signature -ceq $row.signature -and $_.what -ceq $row.what })
            if ($before.Count -eq 1 -and $before[0].kind -ceq 'staff_edit' -and $before[0].edit -match 'v002') {
                Assert-True ($row.kind -ceq 'staff_edit') ('H4-1 무작위 {0}: 앞 수정의 「직원 수정 때문」을 잃음: {1} {2} → {3}' -f $case, $row.group, $row.what, $row.kind_text)
            }
        }
        $editStats.cases++
    }
    $watch17.Stop()
    $script:timings['직원 수정 뒤 분류 무작위'] = ('{0}개, 조장 수정 {1}(다른 과정·남는 조장에서 {2})·참가자 수정 {3}, 새로 생긴 줄 {4}(분류 전 검사로는 피할 수 없음·못 찾음 {5}), 거짓 0, {6}초' -f $editStats.cases, $editStats.leader, $editStats.cross, $editStats.participant, $editStats.created, $editStats.raw_false, [Math]::Round($watch17.Elapsed.TotalSeconds, 1))
    $script:timings['배정 예와 불가 독립 대조'] = ('불가 {0}줄, 이번에 가능 {1}줄, 앞에서도 가능 {2}줄(전환 중 직접 충원 {3}줄·조장 교체 {4}줄), 조 칸 위반 {5}건·과정 칸 위반 {6}건' -f $editStats.proofs, $editStats.opened, $editStats.already_possible, $editStats.opened_vacancy, $editStats.opened_leader, $editStats.off_fixed, $editStats.off_course)
    Pass ('17 직원 조장 수정 뒤 분류(검수 r4 재현 A·B, 검사가 옮긴 조장을 고정으로 세지 않음), 조장이 비는 조(M4-1 재현·빈 조로 옮기기), 조·과정 칸 모순(L4-a), 무작위 {0}개 조장·참가자 수정의 새 줄이 모두 직원 수정 때문' -f $editStats.cases)

    # ---------- 18. 직원이 고쳤다가 초안 배치로 되돌린 과정의 분류(검수 r5 권장 1) ----------
    #   주 사례: 초안 → 조장 맞바꾸기(v002) → 같은 조장을 처음 조로 되돌림(v003). v003 의 줄은 초안의 줄·분류와 모두 같아야 함.
    #   반대 (가) 처음 조가 아닌 다른 조로 옮김, (나) 조장은 되돌렸지만 같은 요청에서 참가자도 바꿈 → 앞 버전에 없던 줄은 「직원 수정 때문」.
    #   반대 (다) 초안의 「피할 수 없음」이 이 버전 검사에서 다시 증명되지 않으면 잇지 않음(단위 시험).
    $w18 = New-Work 'revert-draft'
    $rvPeople = @()
    $rvCenters = @('가람센터', '가람센터', '가람센터', '누리센터', '누리센터', '별빛센터', '별빛센터', '다솜센터', '다솜센터')
    for ($i = 0; $i -lt $rvCenters.Count; $i++) { $rvPeople += (New-LinvPerson (7400 + $i) @('남', '여')[$i % 2] (1950 + 4 * $i) '과정생' $rvCenters[$i]) }
    for ($i = 0; $i -lt 4; $i++) { $rvPeople += (New-LinvPerson (7420 + $i) @('여', '남')[$i % 2] (1960 + 5 * $i) '희망반' @('솔빛센터', '솔빛센터', '하늘센터', '가람센터')[$i]) }
    $rvRoster = Join-Path $inputs 'r5되돌리기.csv'; Write-FakeCsv $rvRoster $rvPeople @('이름', '성별', '생년월일', '과정', '센터')
    $rvLeaders = Join-Path $inputs 'r5되돌리기_조장.csv'
    Write-FakeCsv $rvLeaders @((New-LinvLeader 7490 '가람센터' '과정생'), (New-LinvLeader 7491 '누리센터' '과정생'), (New-LinvLeader 7492 '별빛센터' '과정생'), (New-LinvLeader 7493 '솔빛센터' '희망반')) @('이름', '센터', '과정')
    $rvGroups = '과정생=3,희망반=1'
    # 도구 출력에는 확인 이름(signature)이 없어 버전 폴더의 기록을 읽습니다.
    function Get-RvRows([string]$Round, [string]$VersionName) { return , (Get-Items (Read-Version $w18 $Round $VersionName '').review.violations) }
    function Get-RvLines($Rows) {
        $list = [string[]]@($Rows | Where-Object { $_.kind -cne 'missing_data' } | ForEach-Object { '{0}#{1}#{2}' -f $_.signature, $_.what, $_.kind })
        [Array]::Sort($list, [StringComparer]::Ordinal)
        return , $list
    }
    function Get-RvLeaderAt($Result, [int]$Group) {
        foreach ($g in $Result.groups) { if ([int]$g.group -eq $Group) { return [string]$g.leader } }
        return ''
    }
    # 과정생 조 가운데 조장과 같은 센터 줄(기준 5)이 있는 조(가)의 조장을 다른 과정생 조(나)로 옮김(그 조 조장과 맞바꿈). 남은 과정생 조는 (다).
    function Invoke-RvRound([string]$Round) {
        $d = Invoke-Tool $w18 'Draft' 0 @('-Round', $Round, '-Roster', $rvRoster, '-Leaders', $rvLeaders, '-Groups', $rvGroups, '-EventDate', '2027-03-06')
        $draftRows = Get-RvRows $Round 'v001'
        $hit = @($draftRows | Where-Object { [string]$_.criterion -eq '5' -and [int]$_.course_index -eq 0 -and [int]$_.group_no -gt 0 })
        Assert-True ($hit.Count -ge 1) ('되돌리기 {0}: 초안 과정생 조에 조장과 같은 센터 줄이 있어야 함: {1}' -f $Round, (($d.violations | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / '))
        $ga = [int]$hit[0].group_no
        $others = @(1, 2, 3 | Where-Object { $_ -ne $ga })
        $leaderA = Get-RvLeaderAt $d $ga
        Assert-True ($leaderA -and (Get-RvLeaderAt $d $others[0])) ('되돌리기 {0}: 초안 {1}·{2}조에 조장이 있어야 함' -f $Round, $ga, $others[0])
        Write-Request $w18 $Round 'r1' ('{{"changes":[{{"op":"leader","group":{0},"name":"{1}"}}]}}' -f $others[0], $leaderA)
        $v2 = Invoke-Tool $w18 'Revise' 0 @('-Round', $Round, '-Version', 'v001', '-Digest', $d.digest, '-Request', 'r1')
        return @{ draft = $d; v2 = $v2; leader1 = $leaderA; ga = $ga; gb = $others[0]; gc = $others[1]; draftRows = $draftRows; v2Rows = (Get-RvRows $Round 'v002') }
    }
    # 주 사례
    $rv = Invoke-RvRound 'rv-main'
    $draftLines = Get-RvLines $rv.draftRows
    $v2Sigs = @{}; foreach ($row in $rv.v2Rows) { $v2Sigs[('{0}#{1}' -f $row.signature, $row.what)] = $true }
    $backInDraft = @($rv.draftRows | Where-Object { $_.kind -cne 'missing_data' -and -not $v2Sigs.ContainsKey(('{0}#{1}' -f $_.signature, $_.what)) })
    Assert-True ($backInDraft.Count -ge 1) ('되돌리기: 조장을 옮긴 v002 에서 사라졌다가 되돌리면 다시 나올 초안 줄이 있어야 시험이 뜻이 있음: ' + (($rv.draft.violations | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / '))
    Write-Request $w18 'rv-main' 'r2' ('{{"changes":[{{"op":"leader","group":{0},"name":"{1}"}}]}}' -f $rv.ga, $rv.leader1)
    $v3 = Invoke-Tool $w18 'Revise' 0 @('-Round', 'rv-main', '-Version', 'v002', '-Digest', $rv.v2.digest, '-Request', 'r2')
    $v3Rows = Get-RvRows 'rv-main' 'v003'
    $v3Lines = Get-RvLines $v3Rows
    Assert-True (($v3Lines -join "`n") -ceq ($draftLines -join "`n")) ("되돌리기: v003 의 줄과 분류가 초안과 같아야 함`n초안: {0}`nv003: {1}" -f ($draftLines -join ' / '), ($v3Lines -join ' / '))
    Assert-True (@($v3Rows | Where-Object { $_.kind -ceq 'staff_edit' }).Count -eq 0) '되돌리기: 초안 배치로 돌아온 과정에 「직원 수정 때문」이 남음'
    # 반대 (가): (가)조 조장(지금 (나)조)을 처음 조가 아닌 (다)조로
    $rvA = Invoke-RvRound 'rv-a'
    Write-Request $w18 'rv-a' 'r2' ('{{"changes":[{{"op":"leader","group":{0},"name":"{1}"}}]}}' -f $rvA.gc, $rvA.leader1)
    $v3a = Invoke-Tool $w18 'Revise' 0 @('-Round', 'rv-a', '-Version', 'v002', '-Digest', $rvA.v2.digest, '-Request', 'r2')
    $newA = @(Get-NewRows (Get-RvRows 'rv-a' 'v003') $rvA.v2Rows | Where-Object { $_.kind -cne 'missing_data' })
    Assert-True (@($newA | Where-Object { [int]$_.course_index -eq 0 }).Count -ge 1) ('되돌리기 반대 (가): 다른 조로 옮겨 새로 생긴 줄이 있어야 함: ' + (($v3a.violations | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / '))
    Assert-True (@($newA | Where-Object { $_.kind -cne 'staff_edit' }).Count -eq 0) ('되돌리기 반대 (가): 다른 조로 옮겨 새로 생긴 줄은 직원 수정 때문: ' + (($newA | ForEach-Object { $_.group + ' ' + $_.what + ' ' + $_.kind }) -join ' / '))
    # 반대 (나): 조장은 되돌리고 같은 요청에서 (가)조와 (다)조 참가자를 하나씩 맞바꿈
    $rvB = Invoke-RvRound 'rv-b'
    $swapA = ''; $swapB = ''
    foreach ($g in $rvB.v2.groups) {
        if ([int]$g.group -eq $rvB.ga) { $swapA = ([string]@($g.members)[0] -replace '\(.*\)\z', '') }
        if ([int]$g.group -eq $rvB.gc) { $swapB = ([string]@($g.members)[0] -replace '\(.*\)\z', '') }
    }
    Assert-True ($swapA -and $swapB) '되돌리기 반대 (나): 맞바꿀 참가자 이름이 있어야 함'
    Write-Request $w18 'rv-b' 'r2' ('{{"changes":[{{"op":"leader","group":{0},"name":"{1}"}},{{"op":"swap","a":{{"group":{0},"name":"{2}"}},"b":{{"group":{3},"name":"{4}"}}}}]}}' -f $rvB.ga, $rvB.leader1, $swapA, $rvB.gc, $swapB)
    $v3b = Invoke-Tool $w18 'Revise' 0 @('-Round', 'rv-b', '-Version', 'v002', '-Digest', $rvB.v2.digest, '-Request', 'r2')
    $newB = @(Get-NewRows (Get-RvRows 'rv-b' 'v003') $rvB.v2Rows | Where-Object { $_.kind -cne 'missing_data' })
    Assert-True ($newB.Count -ge 1) ('되돌리기 반대 (나): 앞 버전에 없던 줄이 있어야 함: ' + (($v3b.violations | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / '))
    Assert-True (@($newB | Where-Object { $_.kind -cne 'staff_edit' }).Count -eq 0) ('되돌리기 반대 (나): 참가자도 바뀐 과정의 새 줄은 직원 수정 때문: ' + (($newB | ForEach-Object { $_.group + ' ' + $_.what + ' ' + $_.kind }) -join ' / '))
    # 반대 (다)와 잇는 규칙(단위): 초안 배치 그대로의 모형에 초안 분류를 바꿔 넣고 Set-EditClassification 을 부름
    $um = (Get-Inputs $w18 'rv-unit' @{ roster = $rvRoster; leaders = $rvLeaders } '2027-03-06').model
    Set-GroupLayout $um (Get-GroupDecision $um $rvGroups 0).groups
    Invoke-Assignment $um
    $uDraftCheck = Test-GroupCriteria $um
    $uRecord = Get-AssignmentRecord $um
    $uga = [int]@($uDraftCheck.rows | Where-Object { [string]$_.criterion -eq '5' -and [int]$_.course_index -eq 0 -and [int]$_.group_no -gt 0 })[0].group_no
    $ugb = @(1, 2, 3 | Where-Object { $_ -ne $uga })[0]
    $l1 = -1
    for ($l = 0; $l -lt $um.Leaders.Count; $l++) { if ($um.LeaderGroup[$l] -eq $uga) { $l1 = $l } }
    $uHistory = New-Object System.Collections.Generic.List[object]
    $uHistory.Add((Invoke-EditChange $um @{ op = 'leader'; group = $ugb; name = $um.Leaders[$l1].Display; row = $um.Leaders[$l1].Row } 'v002 수정 1'))
    $uV2Rows = Get-Items (Test-GroupCriteria $um).rows
    $uHistory.Add((Invoke-EditChange $um @{ op = 'leader'; group = $uga; name = $um.Leaders[$l1].Display; row = $um.Leaders[$l1].Row } 'v003 수정 1'))
    $uV2Sigs = @{}; foreach ($row in $uV2Rows) { $uV2Sigs[[string]$row.signature] = [string]$row.what }
    $uTarget = @($uDraftCheck.rows | Where-Object { $_.kind -cne 'missing_data' -and [int]$_.course_index -eq 0 -and -not ($uV2Sigs.ContainsKey([string]$_.signature) -and $uV2Sigs[[string]$_.signature] -ceq $_.what) })
    Assert-True ($uTarget.Count -ge 1) '되돌리기 단위: 초안에만 있는 과정생 줄이 있어야 함'
    $sig = [string]$uTarget[0].signature
    $unitCases = @(
        # 초안 분류, 이 버전 검사 분류, 기대
        @('unavoidable', 'unconfirmed', 'staff_edit'),   # (다) 다시 증명되지 않은 「피할 수 없음」은 잇지 않음
        @('unavoidable', 'not_found', 'staff_edit'),
        @('unavoidable', 'unavoidable', 'unavoidable'),
        @('unconfirmed', 'unavoidable', 'unconfirmed'),
        @('unconfirmed', 'not_found', 'not_found'),
        @('not_found', 'unconfirmed', 'unconfirmed'),     # 「못 찾음」은 증거를 다시 찾을 때만
        @('not_found', 'not_found', 'not_found'))
    foreach ($case in $unitCases) {
        $draftRows = @(); foreach ($row in $uDraftCheck.rows) { $copy = @{}; foreach ($k in @('signature', 'what', 'kind', 'course_index', 'criterion', 'group')) { $copy[$k] = $row.$k }; if ([string]$row.signature -ceq $sig) { $copy.kind = $case[0] }; $draftRows += $copy }
        $draft = @{ version = 'v001'; review = @{ assignment = $uRecord; edit_history = @(); violations = $draftRows } }
        $nowCheck = Test-GroupCriteria $um
        $nowRow = @($nowCheck.rows | Where-Object { [string]$_.signature -ceq $sig })[0]
        Set-ViolationKind $nowRow $case[1] ''
        Set-EditClassification $um $nowCheck @{ review = @{ violations = $uV2Rows } } $uHistory.ToArray() 'v003' $draft
        Assert-True ($nowRow.kind -ceq $case[2]) ('되돌리기 단위: 초안 {0}, 이 버전 검사 {1} → {2} 이어야 하는데 {3}' -f $case[0], $case[1], $case[2], $nowRow.kind)
    }
    # 초안 배치가 아니면(참가자 하나만 달라도) 잇지 않음
    $p0 = 0; $p1 = -1; for ($p = 1; $p -lt $um.People.Count; $p++) { if ($um.People[$p].Course -eq $um.People[$p0].Course -and $um.Assign[$p] -ne $um.Assign[$p0]) { $p1 = $p; break } }
    $savedAssign = [int[]]$um.Assign.Clone()
    $um.Assign[$p0] = $savedAssign[$p1]; $um.Assign[$p1] = $savedAssign[$p0]
    Assert-True ((Get-DraftSameCourses $um @{ review = @{ assignment = $uRecord; edit_history = @() } }).ContainsKey(0) -eq $false) '되돌리기 단위: 참가자가 바뀐 과정을 초안과 같다고 봄'
    $um.Assign = $savedAssign
    Assert-True ((Get-DraftSameCourses $um @{ review = @{ assignment = $uRecord; edit_history = @() } }).ContainsKey(0)) '되돌리기 단위: 초안 배치로 돌아온 과정을 못 알아봄'
    Assert-True ((Get-DraftSameCourses $um @{ review = @{ assignment = $uRecord; edit_history = @(@{ label = 'v002 수정 1' }) } }).Count -eq 0) '되돌리기 단위: 수정 기록이 있는 버전을 초안으로 씀'
    Pass '18 초안 배치로 되돌린 과정은 초안 분류를 이음(주 사례), 다른 조로 옮김·참가자도 바꿈은 직원 수정 때문, 다시 증명되지 않은 「피할 수 없음」은 잇지 않음'

    # ---------- 19. 조장 세 명을 함께 돌려야 나아지는 배치(검수 r5 권장 2) ----------
    #   과정생 1조, 희망반 1조. 과정생 칸 조장 P(가람, 과정생 참가자와 같은 센터)가 1조, 과정 칸 없는 조장 Q 가 희망반 조,
    #   희망반 칸 조장 R 이 남는 조장. P 는 희망반에, R 은 과정생에 둘 수 없어 두 조장 맞바꾸기·옮기기로는 나아지지 않고,
    #   P → 남는 조장, Q → 과정생 조, R → 희망반 조로 셋을 함께 돌려야 1조의 같은 센터 줄이 없어집니다.
    $w19 = New-Work 'leader-cycle'
    $c3People = @((New-LinvPerson 7300 '남' 1960 '과정생' '가람센터'), (New-LinvPerson 7301 '여' 1985 '과정생' '가람센터'), (New-LinvPerson 7302 '남' 1960 '희망반' '다솜센터'), (New-LinvPerson 7303 '여' 1985 '희망반' '다솜센터'))
    $c3Roster = Join-Path $inputs 'r5돌리기.csv'; Write-FakeCsv $c3Roster $c3People @('이름', '성별', '생년월일', '과정', '센터')
    $c3Leaders = Join-Path $inputs 'r5돌리기_조장.csv'
    Write-FakeCsv $c3Leaders @((New-LinvLeader 7390 '가람센터' '과정생'), (New-LinvLeader 7391 '누리센터' ''), (New-LinvLeader 7392 '별빛센터' '희망반')) @('이름', '센터', '과정')
    function New-CycleStuck([string]$Round) {
        $m = (Get-Inputs $w19 $Round @{ roster = $c3Roster; leaders = $c3Leaders } '2027-03-06').model
        Set-GroupLayout $m (Get-GroupDecision $m '과정생=1,희망반=1' 0).groups
        $m.Assign = New-Object int[] $m.People.Count
        $m.LeaderGroup = New-Object int[] $m.Leaders.Count
        for ($l = 0; $l -lt $m.Leaders.Count; $l++) { if ($m.Leaders[$l].Course -eq 0) { $m.LeaderGroup[$l] = 1 } elseif ($m.Leaders[$l].Course -lt 0) { $m.LeaderGroup[$l] = 2 } }
        for ($c = 0; $c -lt $m.Courses.Count; $c++) { Invoke-CourseAssignment $m $c }
        return $m
    }
    # 지금 배치의 목표 합과, 모든 조장 배치 × 모든 참가자 배정 중 가장 작은 목표 합
    function Get-CycleTotals($Model) {
        $courses = @(); foreach ($group in $Model.Groups) { if ($courses -notcontains [int]$group.Course) { $courses += [int]$group.Course } }
        $now = New-Object long[] 6
        $parts = @{}
        foreach ($c in $courses) {
            $local = @{}; $at = 0
            foreach ($group in $Model.Groups) { if ($group.Course -eq $c) { $local[[int]$group.No] = $at; $at++ } }
            $members = @(); $placed = @()
            for ($p = 0; $p -lt $Model.People.Count; $p++) { if ($local.ContainsKey($Model.Assign[$p])) { $members += $p; $placed += $local[$Model.Assign[$p]] } }
            $parts[$c] = @{ members = [int[]]$members; placed = [int[]]$placed; assignments = (Get-BalancedAssignments $members.Count $at) }
            $now = Add-Vec $now (Get-FastRecord (New-CourseState $Model $c $parts[$c].members $parts[$c].placed)).vec
        }
        $saved = [int[]]$Model.LeaderGroup.Clone()
        $best = $null
        foreach ($config in (Get-LeaderConfigs $Model)) {
            $Model.LeaderGroup = [int[]]$config.Clone()
            $t = New-Object long[] 6
            foreach ($c in $courses) {
                $St = New-CourseState $Model $c $parts[$c].members $parts[$c].placed
                $low = $null
                foreach ($r in (Get-AllRecords $St $parts[$c].assignments)) { if ($null -eq $low -or (Get-LexLess $r.vec $low 5)) { $low = $r.vec } }
                $t = Add-Vec $t $low
            }
            if ($null -eq $best -or (Get-LexLess $t $best 5)) { $best = $t }
        }
        $Model.LeaderGroup = $saved
        return @{ now = $now; best = $best }
    }
    $cm = New-CycleStuck 'cycle'
    $stuck = Get-CycleTotals $cm
    Assert-True (Get-LexLess $stuck.best $stuck.now 5) ('조장 돌리기: 시작 배치가 최적이 아니어야 함: {0} / {1}' -f ($stuck.now -join ','), ($stuck.best -join ','))
    $pairCount = 0
    foreach ($move in (Get-LeaderMoves $cm -1)) {
        $pairCount++
        $tried = Invoke-LeaderMove $cm $move $false
        Assert-True (-not $tried.better) ('조장 돌리기: 두 조장 {0} 로 나아지면 이 시험의 뜻이 없음' -f $move.kind)
    }
    Assert-True ($pairCount -ge 1) '조장 돌리기: 따져 볼 두 조장 맞바꾸기가 하나 이상 있어야 함'
    Invoke-LeaderRefinement $cm
    $refined = Get-CycleTotals $cm
    Assert-True ($cm.LeaderCycleEvals -ge 1 -and -not $cm.LeaderCapped) ('조장 돌리기: 세 조장 돌리기를 따져 보고 상한에 걸리지 않아야 함: {0}, {1}' -f $cm.LeaderCycleEvals, $cm.LeaderCapped)
    Assert-True (-not (Get-LexLess $refined.best $refined.now 5)) ('조장 돌리기: 다듬은 뒤 목표가 열거 최적과 같아야 함: {0} / {1}' -f ($refined.now -join ','), ($refined.best -join ','))
    Assert-True (@((Test-GroupCriteria $cm).rows | Where-Object { $_.kind -ceq 'not_found' -or $_.kind -ceq 'unconfirmed' }).Count -eq 0) '조장 돌리기: 최적 배치에 「못 찾음」·「추정」이 남음'
    # 프로그램 초안도 열거 최적
    $cp = (Get-Inputs $w19 'cycle-draft' @{ roster = $c3Roster; leaders = $c3Leaders } '2027-03-06').model
    Set-GroupLayout $cp (Get-GroupDecision $cp '과정생=1,희망반=1' 0).groups
    Invoke-Assignment $cp
    $drafted = Get-CycleTotals $cp
    Assert-True (-not (Get-LexLess $drafted.best $drafted.now 5)) ('조장 돌리기: 프로그램 초안이 열거 최적이 아님: {0} / {1}' -f ($drafted.now -join ','), ($drafted.best -join ','))
    # 반대: 돌리기 상한을 0으로 두면 시작 배치에 머물고, 1조 줄은 「추정」(거짓 「피할 수 없음」·「못 찾음」 없음)
    $savedLimit = $script:LeaderCycleEvalLimit
    try {
        $script:LeaderCycleEvalLimit = 0
        $cz = New-CycleStuck 'cycle-zero'
        Invoke-LeaderRefinement $cz
        $zero = Get-CycleTotals $cz
        Assert-True ((Get-LexLess $zero.best $zero.now 5) -and $cz.LeaderCapped) '조장 돌리기 반대: 상한 0이면 시작 배치에 머물고 상한에 걸렸다고 표시해야 함'
        $zeroRows = @((Test-GroupCriteria $cz).rows | Where-Object { $_.group -ceq '1조' -and ($_.criterion -eq '4' -or $_.criterion -eq '5') })
        Assert-True ($zeroRows.Count -ge 1 -and @($zeroRows | Where-Object { $_.kind -cne 'unconfirmed' }).Count -eq 0) ('조장 돌리기 반대: 1조 줄은 모두 「추정」이어야 함: ' + (($zeroRows | ForEach-Object { $_.what + ' ' + $_.kind }) -join ' / '))
    }
    finally { $script:LeaderCycleEvalLimit = $savedLimit }
    $savedTripleLimit = $script:LeaderCycleTripleLimit
    try {
        $script:LeaderCycleTripleLimit = 1
        $bounded = New-CycleStuck 'cycle-triples'
        Assert-True ((Get-LeaderCycleMoves $bounded).Count -ge 1 -and $bounded.LeaderCycleTriples -eq 1) '조장 돌리기: 첫 조합의 개선 후보를 보관해야 함'
        Assert-True ((Get-LeaderCycleMoves $bounded).Count -eq 0 -and $bounded.LeaderCycleTriples -eq 1 -and $bounded.LeaderCapped) '조장 돌리기: 다음 찾기에서도 같은 조합 상한을 지켜야 함'
    }
    finally { $script:LeaderCycleTripleLimit = $savedTripleLimit }
    Pass ('19 조장 세 명 돌리기: 두 조장 맞바꾸기 {0}개로는 안 나아지는 배치를 열거 최적까지, 프로그램 초안도 최적, 상한 0이면 「추정」' -f $pairCount)

    # ---------- 20. 빈 조와 남는 조장(독립 검수 r1 H13B-1) ----------
    $w20 = New-Work 'spare-vacancy'
    $fixture20 = Join-Path $w20 '기관설정/조배정_기준.json'
    Write-FakeText $fixture20 '{"courses":[{"name":"과정생","match":["과정생"]},{"name":"희망반","match":["희망반"]}],"age_split":50}' 'utf8'
    $roster20 = Join-Path $inputs 'r1빈조_명단.csv'
    Write-FakeText $roster20 @'
이름,과정,성별,생년월일,센터
합성참가000,과정생,남,1988-03-07,가람센터
합성참가001,과정생,여,1961-04-09,하늘센터
합성참가002,희망반,남,1988-03-07,가람센터
합성참가003,희망반,여,1961-04-09,하늘센터
'@ 'utf8'
    $leaders20 = Join-Path $inputs 'r1빈조_조장.csv'
    Write-FakeText $leaders20 @'
이름,과정,센터
합성조장000,과정생,다솜센터
합성조장001,과정생,다솜센터
'@ 'utf8'
    $draftOptions20 = @('-Roster', $roster20, '-Leaders', $leaders20, '-Groups', '과정생=1,희망반=1', '-EventDate', '2027-03-06')
    function Invoke-VacancyEdit([string]$Round, $Before, [int]$Group, [string]$Name) {
        $json = @{ changes = @(@{ op = 'leader'; group = $Group; name = $Name }) } | ConvertTo-Json -Depth 4 -Compress
        $request = 'after-' + $Before.version
        Write-Request $w20 $Round $request $json
        return Invoke-Tool $w20 'Revise' 0 @('-Round', $Round, '-Version', $Before.version, '-Digest', $Before.digest, '-Request', $request)
    }
    function Read-VacancyReview($Result) {
        $path = Join-Path (Get-VersionDir $w20 $Result.round $Result.version) 'review.json'
        return (Get-Content -Raw -LiteralPath $path -Encoding UTF8 | ConvertFrom-Json)
    }
    function Get-VacancyRows($Result) { return @((Read-VacancyReview $Result).violations | Where-Object { $_.signature -cmatch '^5\|(none|spare)\|' }) }
    $v1 = Invoke-Tool $w20 'Draft' 0 (@('-Round', '빈조') + $draftOptions20)
    $draftRows20 = @(Get-VacancyRows $v1)
    Assert-True ($v1.version -ceq 'v001' -and $draftRows20.Count -eq 2 -and @($draftRows20 | Where-Object { $_.kind -ceq 'unavoidable' }).Count -eq 2) '빈조 v001: 남는 조장의 과정이 달라 두 줄 모두 피할 수 없음'
    $v2 = Invoke-VacancyEdit '빈조' $v1 2 '합성조장000'
    $editedRows20 = @(Get-VacancyRows $v2)
    Assert-True ($v2.version -ceq 'v002' -and $editedRows20.Count -eq 2 -and @($editedRows20 | Where-Object { $_.kind -ceq 'staff_edit' -and $_.edit -eq 'v002 수정 1' }).Count -eq 2) '빈조 v002: 두 줄 모두 직원 수정 때문'
    Assert-True (@($editedRows20 | Where-Object { $_.signature -ceq '5|none|1' -and $_.why -match '예: 남는 조장 합성조장001' }).Count -eq 1) '빈조 v002: 1조에 들어갈 남는 조장 이름'
    Assert-True (@($editedRows20 | Where-Object { $_.signature -like '5|spare|*' -and $_.what -match '합성조장001' -and $_.why -match '예: 조장이 없는 1조' }).Count -eq 1) '빈조 v002: 남는 조장이 들어갈 조 번호'
    $stored20 = Read-VacancyReview $v2
    $rawModel20 = (Get-Inputs $w20 '빈조' @{ roster = $roster20; leaders = $leaders20 } '2027-03-06').model
    Restore-Layout $rawModel20 $stored20
    Read-VersionAssignment $rawModel20 $stored20
    $rawRows20 = @((Test-GroupCriteria $rawModel20).rows | Where-Object { $_.signature -cmatch '^5\|(none|spare)\|' })
    Assert-True ($rawRows20.Count -eq 2 -and @($rawRows20 | Where-Object { $_.kind -ceq 'not_found' -and $_.why -match '예:' }).Count -eq 2) '빈조 v002: 직원 분류 전에는 두 줄 모두 넣을 수 있는 증거가 있어 프로그램이 못 찾음'
    $v3 = Invoke-VacancyEdit '빈조' $v2 1 '합성조장001'
    Assert-True ($v3.version -ceq 'v003' -and @(Get-VacancyRows $v3).Count -eq 0) '빈조 v003: 1조를 채우면 빈 조와 남는 조장 줄이 사라짐'

    # 빈 조를 한 곳씩 옮겨 초안과 중간 버전의 배치를 각각 다시 만듭니다.
    $r1 = Invoke-Tool $w20 'Draft' 0 (@('-Round', '되돌리기') + $draftOptions20)
    $r2 = Invoke-VacancyEdit '되돌리기' $r1 2 '합성조장000'
    $r3 = Invoke-VacancyEdit '되돌리기' $r2 1 '합성조장000'
    $r4 = Invoke-VacancyEdit '되돌리기' $r3 2 '합성조장000'
    $restoredDraft20 = @(Get-VacancyRows $r3)
    $restoredMiddle20 = @(Get-VacancyRows $r4)
    Assert-True ($restoredDraft20.Count -eq 2 -and @($restoredDraft20 | Where-Object { $_.kind -ceq 'unavoidable' }).Count -eq 2) '빈조 되돌리기: 초안의 불가 판정을 다시 확인'
    Assert-True ($restoredMiddle20.Count -eq 2 -and @($restoredMiddle20 | Where-Object { $_.kind -ceq 'staff_edit' -and $_.why -match '예:' }).Count -eq 2) '빈조 되돌리기: 중간 배치의 두 줄에 새 검사 근거'

    $fixed20 = Join-Path $inputs 'r1빈조_고정.csv'
    Write-FakeText $fixed20 @'
이름,과정,센터,조
합성조장000,희망반,다솜센터,
합성조장001,,다솜센터,2
'@ 'utf8'
    $m20 = (Get-Inputs $w20 '고정' @{ roster = $roster20; leaders = $fixed20 } '2027-03-06').model
    Set-GroupLayout $m20 (Get-GroupDecision $m20 '과정생=1,희망반=1' 0).groups
    Invoke-Assignment $m20
    $null = Invoke-EditChange $m20 @{ op = 'leader'; group = 2; name = '합성조장000' } 'v002 수정 1'
    $fixedRows20 = @((Test-GroupCriteria $m20).rows | Where-Object { $_.signature -cmatch '^5\|(none|spare)\|' })
    Assert-True ($fixedRows20.Count -eq 2 -and @($fixedRows20 | Where-Object { $_.kind -ceq 'unavoidable' }).Count -eq 2) '빈조 고정: 2조로 고정된 남는 조장은 1조에 들어갈 수 없음'
    $full20 = Join-Path $inputs 'r1빈조_만석.csv'
    Write-FakeText $full20 @'
이름,과정,센터
합성조장000,과정생,다솜센터
합성조장001,과정생,다솜센터
합성조장002,희망반,다솜센터
'@ 'utf8'
    $full = Invoke-Tool $w20 'Draft' 0 @('-Round', '만석', '-Roster', $roster20, '-Leaders', $full20, '-Groups', '과정생=1,희망반=1', '-EventDate', '2027-03-06')
    $fullRows20 = @(Get-VacancyRows $full)
    Assert-True ($fullRows20.Count -eq 1 -and $fullRows20[0].signature -like '5|spare|*' -and $fullRows20[0].kind -ceq 'unavoidable' -and $fullRows20[0].why -match '조장이 없는 조가 없습니다') '빈조 만석: 남는 조장만 있고 피할 수 없음'
    Pass '20 빈 조와 남는 조장: 두 줄의 배정 근거, 과정·고정 조·만석 반대 시험, 초안·중간 배치 되돌리기'

    # ---------- 21. 다른 과정의 수정으로 채울 수 있게 된 빈 조(독립 재검수 r2 H13B-R2-1) ----------
    $w21 = New-Work 'vacancy-other-course'
    Write-FakeText (Join-Path $w21 '기관설정/조배정_기준.json') '{"courses":[{"name":"과정생","match":["과정생"]},{"name":"희망반","match":["희망반"]},{"name":"행복반","match":["행복반"]}],"age_split":50}' 'utf8'
    $roster21 = Join-Path $inputs 'r2빈조_명단.csv'
    Write-FakeText $roster21 @'
이름,과정,성별,생년월일,센터
합성참가000,과정생,남,1988-03-07,가람센터
합성참가001,과정생,여,1961-04-09,하늘센터
합성참가002,희망반,남,1988-03-07,가람센터
합성참가003,희망반,여,1961-04-09,하늘센터
합성참가004,행복반,남,1988-03-07,가람센터
합성참가005,행복반,여,1961-04-09,하늘센터
'@ 'utf8'
    $leaders21 = Join-Path $inputs 'r2빈조_조장.csv'
    Write-FakeText $leaders21 @'
이름,과정,센터
합성조장000,,다솜센터
합성조장001,희망반,다솜센터
합성조장002,희망반,다솜센터
'@ 'utf8'
    $groups21 = '과정생=1,희망반=1,행복반=1'
    $d21 = Invoke-Tool $w21 'Draft' 0 @('-Round', 'test', '-Roster', $roster21, '-Leaders', $leaders21, '-Groups', $groups21, '-EventDate', '2027-03-06')
    $draft21 = Read-Version $w21 'test' 'v001' $d21.digest
    $pair21 = @('5|none|3', '5|spare|2')
    $rows21 = @($draft21.review.violations | Where-Object { $_.signature -cmatch '^5\|(none|spare)\|' })
    Assert-True ($rows21.Count -eq 2 -and @($rows21 | Where-Object { $_.kind -ceq 'unavoidable' -and $_.signature -cin @('5|none|3', '5|spare|4') }).Count -eq 2) '다른 과정 빈 조 v001: 3조와 남는 조장002는 서로 맞지 않음'
    Write-Request $w21 'test' 'edit1' '{"changes":[{"op":"leader","group":1,"name":"합성조장002"}]}'
    $v21 = Invoke-Tool $w21 'Revise' 0 @('-Round', 'test', '-Version', $d21.version, '-Digest', $d21.digest, '-Request', 'edit1')
    $review21 = (Read-Version $w21 'test' 'v002' $v21.digest).review
    $rows21 = @($review21.violations | Where-Object { $_.signature -cin $pair21 })
    Assert-True ($rows21.Count -eq 2 -and @($rows21 | Where-Object { $_.kind -ceq 'staff_edit' -and $_.edit -ceq 'v002 수정 1' }).Count -eq 2) '다른 과정 빈 조 v002: 3조와 남는 조장000 모두 직원 수정 때문(v002 수정 1)'
    Assert-True (@($rows21 | Where-Object { $_.signature -ceq '5|none|3' -and $_.why.Contains('예: 남는 조장 합성조장000') }).Count -eq 1) '다른 과정 빈 조 v002: 3조에 들어갈 조장 이름'
    Assert-True (@($rows21 | Where-Object { $_.signature -ceq '5|spare|2' -and $_.why.Contains('예: 조장이 없는 3조') }).Count -eq 1) '다른 과정 빈 조 v002: 남는 조장000이 들어갈 조 번호'
    Write-Request $w21 'test' 'edit2' '{"changes":[{"op":"leader","group":3,"name":"합성조장000"}]}'
    $filled21 = Invoke-Tool $w21 'Revise' 0 @('-Round', 'test', '-Version', $v21.version, '-Digest', $v21.digest, '-Request', 'edit2')
    $review21 = (Read-Version $w21 'test' 'v003' $filled21.digest).review
    Assert-True (@($review21.violations | Where-Object { $_.signature -cmatch '^5\|(none|spare)\|' }).Count -eq 0) '다른 과정 빈 조 v003: 3조를 채우면 두 줄이 사라짐'

    # 반대: 과정 칸 없는 조장000을 초안 배치에서 일부러 빼서 실제로 놓친 짝을 만듭니다.
    $m21 = (Get-Inputs $w21 'test' @{ roster = $roster21; leaders = $leaders21 } '2027-03-06').model
    Restore-Layout $m21 $draft21.review
    Read-VersionAssignment $m21 $draft21.review
    for ($l = 0; $l -lt $m21.Leaders.Count; $l++) {
        if ($m21.Leaders[$l].Display -ceq '합성조장000') { $m21.LeaderGroup[$l] = 0 }
    }
    $missed21 = @{ review = @{ assignment = (Get-AssignmentRecord $m21); edit_history = @(); violations = (Test-GroupCriteria $m21).rows } }
    $original21 = @($missed21.review.violations | Where-Object { $_.signature -cin $pair21 })
    Assert-True ($original21.Count -eq 2 -and @($original21 | Where-Object { $_.kind -ceq 'not_found' }).Count -eq 2) '반대: 초안에서 3조와 남는 조장000은 이미 짝을 이룰 수 있음'
    $edit21 = Invoke-EditChange $m21 @{ op = 'leader'; group = 2; name = '합성조장002' } 'v002 수정 1'
    $check21 = Test-GroupCriteria $m21
    Set-EditClassification $m21 $check21 $missed21 @($edit21) 'v002' $missed21
    $stillMissed21 = @($check21.rows | Where-Object { $_.signature -cin $pair21 })
    Assert-True ($stillMissed21.Count -eq 2 -and @($stillMissed21 | Where-Object { $_.kind -ceq 'not_found' -and -not $_.edit -and $_.why.Contains('예:') }).Count -eq 2) '반대: 다른 과정의 조장을 바꿔도 기존 두 줄은 프로그램이 못 찾음'
    # 저장된 앞 버전의 잘못된 판정이 있어도 이미 맞았던 직접 충원 짝은 새 수정 탓으로 돌리지 않습니다.
    foreach ($row in $original21) { Set-ViolationKind $row 'unavoidable' '' }
    $check21 = Test-GroupCriteria $m21
    Set-EditClassification $m21 $check21 $missed21 @($edit21) 'v002'
    $replayed21 = @($check21.rows | Where-Object { $_.signature -cin $pair21 })
    Assert-True ($replayed21.Count -eq 2 -and @($replayed21 | Where-Object { $_.kind -ceq 'not_found' -and -not $_.edit }).Count -eq 2) '직접 충원 재검사: 앞 버전에서도 맞았던 두 줄에 이번 수정 번호를 붙이지 않음'
    Pass '21 다른 과정 빈 조: 두 줄 모두 같은 수정 번호와 배정 예, 3조 충원으로 해소, 초안부터 가능했던 짝은 못 찾음 유지'

    # ---------- 22. 목록 밖 조장 배치에서의 불가 증명과 수정 원인(독립 재검수 r3) ----------
    $w22 = New-Work 'off-list-proof'
    Write-FakeText (Join-Path $w22 '기관설정/조배정_기준.json') '{"courses":[{"name":"과정생","match":["과정생"]},{"name":"희망반","match":["희망반"]},{"name":"행복반","match":["행복반"]}],"age_split":50}' 'utf8'

    function Invoke-R3Edit([string]$Round, $Version, [string]$Id, $Edit) {
        $json = @{ changes = @($Edit) } | ConvertTo-Json -Depth 8 -Compress
        Write-Request $w22 $Round $Id $json
        return (Invoke-Tool $w22 'Revise' 0 @('-Round', $Round, '-Version', $Version.version, '-Digest', $Version.digest, '-Request', $Id))
    }

    function New-R3Swap([int]$GroupA, [int]$PersonA, [int]$GroupB, [int]$PersonB) {
        return @{ op = 'swap'; a = @{ group = $GroupA; name = ('합성참가{0:000}' -f $PersonA) }
            b = @{ group = $GroupB; name = ('합성참가{0:000}' -f $PersonB) } }
    }

    $roster291 = Join-Path $inputs 'r3-roster-291.csv'
    Write-FakeText $roster291 @'
이름,과정,성별,생년월일,센터,따로둘묶음
합성참가000,과정생,남,1961-04-09,다솜센터,
합성참가001,과정생,여,1961-04-09,다솜센터,
합성참가002,과정생,남,1988-03-07,다솜센터,
합성참가003,과정생,여,1988-03-07,가람센터,가족을
합성참가004,과정생,남,1988-03-07,가람센터,
합성참가005,희망반,여,1961-04-09,가람센터,가족을
합성참가006,희망반,여,1961-04-09,가람센터,
합성참가007,희망반,여,,다솜센터,
합성참가008,희망반,남,1961-04-09,하늘센터,
합성참가009,희망반,,1961-04-09,가람센터,
합성참가010,희망반,남,1961-04-09,가람센터,가족을
합성참가011,희망반,남,1988-03-07,가람센터,가족을
합성참가012,행복반,여,1961-04-09,가람센터,가족갑
합성참가013,행복반,여,1961-04-09,다솜센터,가족을
합성참가014,행복반,여,1961-04-09,다솜센터,
합성참가015,행복반,,1961-04-09,가람센터,가족을
합성참가016,행복반,남,,다솜센터,
합성참가017,행복반,여,1988-03-07,가람센터,
합성참가018,행복반,여,1988-03-07,다솜센터,가족을
'@ 'utf8'
    $leaders291 = Join-Path $inputs 'r3-leaders-291.csv'
    Write-FakeText $leaders291 @'
이름,과정,센터,따로둘묶음,조
합성조장000,,다솜센터,,
합성조장001,과정생,다솜센터,,1
합성조장002,희망반,가람센터,,3
합성조장003,희망반,가람센터,,
합성조장004,,다솜센터,,
합성조장005,희망반,가람센터,,2
합성조장006,,가람센터,,
'@ 'utf8'
    $roster1011 = Join-Path $inputs 'r3-roster-1011.csv'
    Write-FakeText $roster1011 @'
이름,과정,성별,생년월일,센터,따로둘묶음
합성참가000,과정생,여,1988-03-07,다솜센터,가족을
합성참가001,과정생,남,1988-03-07,다솜센터,
합성참가002,과정생,여,1961-04-09,,
합성참가003,과정생,남,1961-04-09,가람센터,가족을
합성참가004,희망반,남,1961-04-09,가람센터,
합성참가005,희망반,남,1961-04-09,하늘센터,
'@ 'utf8'
    $leaders1011 = Join-Path $inputs 'r3-leaders-1011.csv'
    Write-FakeText $leaders1011 @'
이름,과정,센터,따로둘묶음,조
합성조장000,희망반,가람센터,,
합성조장001,,다솜센터,,
'@ 'utf8'
    $roster119 = Join-Path $inputs 'r3-roster-119.csv'
    Write-FakeText $roster119 @'
이름,과정,성별,생년월일,센터,따로둘묶음
합성참가000,과정생,,1961-04-09,가람센터,
합성참가001,과정생,남,,,
합성참가002,과정생,여,1988-03-07,다솜센터,
합성참가003,희망반,남,1988-03-07,다솜센터,
합성참가004,희망반,남,1988-03-07,가람센터,가족갑
합성참가005,희망반,여,1961-04-09,가람센터,
합성참가006,희망반,남,,가람센터,
합성참가007,희망반,여,1961-04-09,가람센터,
합성참가008,희망반,남,1988-03-07,가람센터,
합성참가009,희망반,남,1988-03-07,가람센터,
'@ 'utf8'
    $leaders119 = Join-Path $inputs 'r3-leaders-119.csv'
    Write-FakeText $leaders119 @'
이름,과정,센터,따로둘묶음,조
합성조장000,희망반,가람센터,,
합성조장001,과정생,가람센터,,
합성조장002,과정생,가람센터,가족갑,
합성조장003,,하늘센터,,
합성조장004,,가람센터,,
합성조장005,,하늘센터,,
합성조장006,과정생,하늘센터,,
합성조장007,,가람센터,,
'@ 'utf8'

    # 씨앗 291은 검수 스크립트의 unrelated, direct 두 실행과 같은 자료와 요청입니다.
    foreach ($r3Mode in @('unrelated', 'direct')) {
        $v = Invoke-Tool $w22 'Draft' 0 @('-Round', $r3Mode, '-Roster', $roster291, '-Leaders', $leaders291, '-Groups', '과정생=1,희망반=2,행복반=2', '-EventDate', '2027-03-06')
        $v1 = (Read-Version $w22 $r3Mode 'v001' $v.digest).review
        $sig291 = '4|4|c:다솜'
        $row1 = @($v1.violations | Where-Object { $_.signature -ceq $sig291 })
        Assert-True ($row1.Count -eq 1 -and $row1[0].kind -ceq 'unavoidable' -and $row1[0].basis -ceq 'bound') '291 v001: 조건에 맞춘 조장 배치에서 진짜 하한은 유지'
        $v = Invoke-R3Edit $r3Mode $v 'e1' @{ op = 'leader'; group = 3; name = '합성조장000' }
        $v2 = (Read-Version $w22 $r3Mode 'v002' $v.digest).review
        $row2 = @($v2.violations | Where-Object { $_.signature -ceq $sig291 })
        Assert-True ($row2.Count -eq 1 -and $row2[0].kind -cne 'unavoidable' -and $row2[0].basis -ceq 'witness') '291 v002: 4·5조의 직접 맞바꾸기가 가능'
        $m = (Get-Inputs $w22 $r3Mode @{ roster = $roster291; leaders = $leaders291 } '2027-03-06').model
        Restore-Layout $m $v2
        Read-VersionAssignment $m $v2
        $prev = Get-EditSnapshot $m $v2.violations
        if ($r3Mode -ceq 'unrelated') {
            $v = Invoke-R3Edit $r3Mode $v 'e2' (New-R3Swap 1 4 3 7)
            $v3 = (Read-Version $w22 $r3Mode 'v003' $v.digest).review
            $row3 = @($v3.violations | Where-Object { $_.signature -ceq $sig291 })
            Assert-True ($row3.Count -eq 1 -and $row3[0].edit -notlike '*v003*' -and $row3[0].reason.Contains('예:')) '291 v003: 무관한 수정에 기존 배정 예의 원인을 붙이지 않음'

            # 수정 전 프로그램이 남긴 거짓 불가 분류를 읽는 경우에도 앞 배치에서 같은 예를 다시 확인합니다.
            Set-ViolationKind $row2[0] 'unavoidable' ''
            Read-VersionAssignment $m $v3
            $check = Test-GroupCriteria $m
            $example = $check.witnesses[$sig291]
            Assert-True (Test-EditWitnessImprovement $m $row3[0] $example $prev.assign $prev.leaders) '291 재검사: v003의 예가 앞 배치에서도 실제로 나아짐'
            Set-EditClassification $m $check $prev $v3.edit_history 'v003'
            $rechecked = @($check.rows | Where-Object { $_.signature -ceq $sig291 })[0]
            Assert-True ($rechecked.kind -ceq 'not_found' -and -not $rechecked.edit) '291 재검사: 앞 버전의 거짓 불가를 읽어도 이번 수정 번호를 붙이지 않음'
        }
        else {
            $before = Get-EditCourseRecord $m 2 $m.Assign $m.LeaderGroup
            $v = Invoke-R3Edit $r3Mode $v 'e2' (New-R3Swap 4 13 5 15)
            $v3 = (Read-Version $w22 $r3Mode 'v003' $v.digest).review
            Read-VersionAssignment $m $v3
            $after = Get-EditCourseRecord $m 2 $m.Assign $m.LeaderGroup
            $key = $m.KeyIds['c:다솜']
            Assert-True (($m.LeaderGroup -join ',') -ceq ($prev.leaders -join ',') -and
                ($before.keys[$key] -join ',') -ceq '2,10' -and ($after.keys[$key] -join ',') -ceq '2,8' -and
                (Get-LexLess $after.vec $before.vec 5)) '291 직접 수정: 조장은 그대로이고 다솜 몰림 10에서 8, 과정 목표도 개선'
        }
    }

    $seedCases = @(
        @{ seed = '1011'; roster = $roster1011; leaders = $leaders1011; groups = '과정생=2,희망반=1'; course = 0
            sig = '4|2|c:다솜'; key = 'c:다솜'; before = '1,4'; after = '0,2'; example = (New-R3Swap 2 0 1 3)
            edits = @(@{ op = 'leader'; group = 2; name = '합성조장000' }, (New-R3Swap 1 2 3 5),
                @{ op = 'leader'; group = 3; name = '합성조장000' }, @{ op = 'leader'; group = 3; name = '합성조장001' }) },
        @{ seed = '119'; roster = $roster119; leaders = $leaders119; groups = '과정생=3,희망반=3'; course = 1
            sig = '4|6|c:가람'; key = 'c:가람'; before = '3,14'; after = '3,12'; example = (New-R3Swap 4 3 5 4)
            edits = @(@{ op = 'leader'; group = 1; name = '합성조장001' },
                @{ op = 'move'; person = @{ group = 4; name = '합성참가009' }; to = 5 },
                @{ op = 'leader'; group = 2; name = '합성조장001' }, @{ op = 'leader'; group = 1; name = '합성조장000' }) })
    foreach ($seedCase in $seedCases) {
        $round = 'seed' + $seedCase.seed
        $v = Invoke-Tool $w22 'Draft' 0 @('-Round', $round, '-Roster', $seedCase.roster, '-Leaders', $seedCase.leaders, '-Groups', $seedCase.groups, '-EventDate', '2027-03-06')
        $step = 0
        foreach ($edit in $seedCase.edits) { $step++; $v = Invoke-R3Edit $round $v "e$step" $edit }
        $v5 = (Read-Version $w22 $round 'v005' $v.digest).review
        $r5 = @($v5.violations | Where-Object { $_.signature -ceq $seedCase.sig })
        Assert-True ($r5.Count -eq 1 -and $r5[0].kind -cne 'unavoidable' -and $r5[0].basis -ceq 'witness') "$round v005: 과정 합 하한 밖에서 직접 개선 가능한 줄"
        $m = (Get-Inputs $w22 $round @{ roster = $seedCase.roster; leaders = $seedCase.leaders } '2027-03-06').model
        Restore-Layout $m $v5
        Read-VersionAssignment $m $v5
        $leadersBefore = $m.LeaderGroup -join ','
        $before = Get-EditCourseRecord $m $seedCase.course $m.Assign $m.LeaderGroup
        $v = Invoke-R3Edit $round $v 'e5' $seedCase.example
        Read-VersionAssignment $m (Read-Version $w22 $round 'v006' $v.digest).review
        $after = Get-EditCourseRecord $m $seedCase.course $m.Assign $m.LeaderGroup
        $key = $m.KeyIds[$seedCase.key]
        Assert-True (($m.LeaderGroup -join ',') -ceq $leadersBefore -and ($before.keys[$key] -join ',') -ceq $seedCase.before -and
            ($after.keys[$key] -join ',') -ceq $seedCase.after -and (Get-LexLess $after.vec $before.vec 5)) "$round v006: 실제 맞바꿈의 묶음·과정 개선"
    }
    # 조장 교체 예의 한 과정만 같으면, 앞 버전의 다른 두 과정에 참가자가 섞여 있어도 같은 수가 통합니다.
    $leaderReplayPeople = @(
        (New-LinvPerson 29301 '남' 1961 '과정생' '가람센터'), (New-LinvPerson 29302 '여' 1988 '과정생' '가람센터'),
        (New-LinvPerson 29303 '남' 1961 '희망반' '누리센터'), (New-LinvPerson 29304 '여' 1988 '행복반' '별빛센터'))
    $leaderReplayRoster = Join-Path $inputs 'r3-replay-roster.csv'
    Write-FakeCsv $leaderReplayRoster $leaderReplayPeople @('이름', '성별', '생년월일', '과정', '센터')
    $leaderReplayRows = @(
        (New-LinvLeader 29311 '가람센터' '과정생'), (New-LinvLeader 29312 '다솜센터' '과정생'),
        (New-LinvLeader 29313 '다솜센터' '희망반'), (New-LinvLeader 29314 '다솜센터' '행복반'))
    $leaderReplayPath = Join-Path $inputs 'r3-replay-leaders.csv'
    Write-FakeCsv $leaderReplayPath $leaderReplayRows @('이름', '센터', '과정')
    $m = (Get-Inputs $w22 'leader-replay' @{ roster = $leaderReplayRoster; leaders = $leaderReplayPath } '2027-03-06').model
    Set-GroupLayout $m (Get-GroupDecision $m '과정생=1,희망반=1,행복반=1' 0).groups
    Invoke-Assignment $m
    $g1Leader = [int]@((0..($m.Leaders.Count - 1)) | Where-Object { $m.Leaders[$_].Display -ceq (Get-FakeName 29311) })[0]
    $null = Invoke-EditChange $m @{ op = 'leader'; group = 1; name = $m.Leaders[$g1Leader].Display } 'v002 수정 1'
    $checked = Test-GroupCriteria $m
    $sig = '4|1|c:가람'
    $leaderReplayRow = @($checked.rows | Where-Object { $_.signature -ceq $sig })[0]
    Assert-True ($leaderReplayRow.basis -ceq 'leader_witness') '조장 교체 재검사: 1조의 남는 조장 교체 예가 필요함'
    foreach ($otherCourse in @(3, 1)) {
        $beforeModel = $m.Clone()
        $beforeModel.Assign = [int[]]$m.Assign.Clone()
        $a = [Array]::IndexOf($m.Assign, 2)
        $b = [Array]::IndexOf($m.Assign, $otherCourse)
        $beforeModel.Assign[$a] = $otherCourse; $beforeModel.Assign[$b] = 2
        $oldLine = @{ signature = $sig; what = $leaderReplayRow.what; kind = 'unavoidable' }
        $snapshot = Get-EditSnapshot $beforeModel @($oldLine)
        $sameImprovement = ($otherCourse -eq 3)
        Assert-True ((Test-EditWitnessImprovement $m $leaderReplayRow $checked.witnesses[$sig] $snapshot.assign $snapshot.leaders) -eq $sameImprovement) '조장 교체 재검사: 교체에 닿는 과정의 참가자가 같아야 함'
        $current = Test-GroupCriteria $m
        Set-EditClassification $m $current $snapshot @(@{ label = 'v003 수정 1'; groups = @(2, $otherCourse) }) 'v003'
        $leaderReplayClassified = @($current.rows | Where-Object { $_.signature -ceq $sig })[0]
        if ($sameImprovement) {
            Assert-True ($leaderReplayClassified.kind -ceq 'not_found' -and -not $leaderReplayClassified.edit) '조장 교체 재검사: 다른 두 과정만 바로잡은 수정 번호를 붙이지 않음'
        }
        else {
            Assert-True ($leaderReplayClassified.kind -ceq 'staff_edit' -and $leaderReplayClassified.edit -ceq 'v003 수정 1') '조장 교체 재검사: 실제로 새로 가능해진 경우 수정 번호를 붙임'
        }
    }
    Pass '22 재검수 r3: 씨앗 291 두 모드, 앞 버전의 잘못된 불가를 다시 읽는 경우, 씨앗 1011·119의 직접 개선, 조장 교체 예를 앞 배치에서 확인'

    # ---------- 10. 개인정보: 출력과 결과 폴더 전체 ----------
    $texts = New-Object System.Collections.Generic.List[string]
    foreach ($text in $script:allOutput) { $texts.Add($text) }
    $allWorks = @(Get-ChildItem -LiteralPath $base -Directory | Where-Object { $_.Name -cne '받은자료' } | ForEach-Object { $_.FullName })
    foreach ($work in $allWorks) {
        foreach ($folder in @('결과', '.상태')) {
            $dir = Join-Path $work $folder
            if (-not (Test-Path -LiteralPath $dir)) { continue }
            foreach ($file in (Get-ChildItem -LiteralPath $dir -Recurse -File)) {
                if ($file.Name -eq 'write.lock') { continue }
                $texts.Add([IO.File]::ReadAllText($file.FullName, [Text.Encoding]::UTF8))
            }
        }
    }
    $birthStrings = New-Object System.Collections.Generic.List[string]
    foreach ($group in @('normalPeople', 'hardPeople', 'largePeople', 'unevenPeople', 'e9People', 'e8People')) { foreach ($person in (Get-Variable -Name $group -ValueOnly)) { $birthStrings.Add($person['생년월일']) } }
    foreach ($item in $edgeData) { if ($item[2] -match '\d{4}-\d{2}-\d{2}|\d{6,8}|\d{4}\.\d') { $birthStrings.Add($item[2]) } }
    $hits = 0
    foreach ($text in $texts) {
        foreach ($marker in @('PHONE-MARKER', 'ADDR-MARKER', 'COUNSEL-MARKER', '연습 메모', 'PHN', 'ADDRMARK', 'COUNSELMARK', 'MAILMARK')) { if ($text.Contains($marker)) { $hits++ } }
        foreach ($birth in $birthStrings) { if ($text.Contains($birth)) { $hits++ } }
        if ($text -match '"(?:birth|age|birth_year|ages?|age_value|생년월일값)"\s*:') { $hits++ }
    }
    Assert-True ($hits -eq 0) "출력이나 결과 파일에 생년월일·연락처·주소·상담 값이 {0}건 있습니다." -f $hits
    Pass ('10 개인정보: 출력 {0}건과 결과 파일에서 생년월일·나이 칸·연락처·주소·상담 표식 0건' -f $script:allOutput.Count)

    Write-Output ('조 배정 시험 통과 (도구 호출 {0}건).' -f $script:calls)
    foreach ($name in $script:passed) { Write-Output ('- ' + $name) }
    foreach ($key in $script:timings.Keys) { Write-Output ('- {0}: {1}' -f $key, $script:timings[$key]) }
}
finally {
    if (Test-Path -LiteralPath $base) { Remove-Item -LiteralPath $base -Recurse -Force }
}
