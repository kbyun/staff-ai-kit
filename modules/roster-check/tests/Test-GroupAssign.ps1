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
    Assert-True (@($draft2.violations | Where-Object { $_.criterion -eq '5' -and $_.what -ceq '조장 없음' -and $_.kind -ceq 'unavoidable' }).Count -eq $draft2.groups.Count) '조장 목록 없음 표시'
    Pass '2 과정 인원 안 맞음: 과정 안 섞임, 조 인원 차 1 이하'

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
    Assert-True ($review3.center_excess.center_excess_minimum -eq 6) "비둘기집 최소 위반 수(가람 7명→3조: 4, 나래 4명→2조: 2) 최소 위반 수: $($review3.center_excess.center_excess_minimum)"
    Assert-True ($review3.center_excess.center_excess_total -eq $review3.center_excess.center_excess_minimum) '보고한 센터 겹침 수가 최소와 다릅니다.'
    $centerRows = @(Get-Rows $draft3 '4' | Where-Object { $_.what -notmatch '센터 모름' })
    Assert-True (@($centerRows | Where-Object { $_.kind -cne 'unavoidable' }).Count -eq 0) '피할 수 있는 센터 겹침이 남았습니다.'
    Assert-True (@($centerRows | Where-Object { $_.what -match '가람' }).Count -eq 3) '가람 센터 겹침 조 수'
    $leaderRows = @(Get-Rows $draft3 '5' | Where-Object { $_.what -match '같은 센터' })
    $happyGroups = @($draft3.groups | Where-Object { $_.course -ceq '행복반' })
    $naraeLeaderGroup = @($happyGroups | Where-Object { $_.leader -eq ($hardPeople.Count -ge 0 -and (Get-FakeName 605)) })
    Assert-True ($leaderRows.Count -eq 1 -and $leaderRows[0].kind -ceq 'unavoidable') ('조장과 같은 센터(피할 수 없음) 줄: ' + ($leaderRows | ForEach-Object { $_.group + ' ' + $_.what }) -join ' / ')
    Assert-True ($leaderRows[0].what -match (Get-FakeName 605) -and $leaderRows[0].what -match '참가자 2명') '조장과 같은 센터 줄의 조장·인원'
    $leaderGroupOf = @($happyGroups | Where-Object { $_.leader -ceq (Get-FakeName 605) })
    Assert-True ($leaderGroupOf.Count -eq 1 -and $leaderRows[0].group -ceq ('{0}조' -f $leaderGroupOf[0].group)) '조장과 같은 센터 줄의 조 번호'
    Assert-True (@($draft1.violations | Where-Object { $_.criterion -eq '5' }).Count -eq 0) '정상 자료에서 피할 수 있는 조장 센터 겹침이 남았습니다.'
    Pass '3 남녀 쏠림: 피할 수 없음으로 조마다 보고, 최소보다 나쁜 조 없음'
    Pass '4 같은 센터 다수: 비둘기집 최소 6(4+2) = 보고 6, 피할 수 있는 겹침 0'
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
    Assert-True ($blocked.code -ceq 'needs_column' -and @($blocked.detail.first_row).Count -eq 3) 'needs_column 과 머리글 목록'
    Assert-True (-not ($blocked | ConvertTo-Json -Depth 6).Contains((Get-FakeName 0))) 'needs_column 에 셀 값이 나왔습니다.'
    $plan6e = Invoke-Tool $w6 'Plan' 0 @('-Round', '연습', '-Roster', $oddCsv, '-Columns', '이름=A;성별=B')
    Assert-True ($plan6e.roster.participants -eq 80 -and $plan6e.roster.columns.'성별'.column -ceq 'B') '열 위치로 지정'
    Pass '6 빈칸·이상값·3행 머리글·엑셀 일련번호·CP949·XLSX·나이 칸·칸 지정'

    # ---------- 7. 산하단체 묶음, 따로 둘 묶음 칸, 따로둘사람.csv ----------
    $w7 = New-Work 'apart'
    $apartRows = New-Object System.Collections.Generic.List[object]
    $apartData = @(
        @('가람지부', ''), @('가람모임', ''), @('나래센터', '가족1'), @('다온센터', '가족1'), @('라온센터', ''), @('마루센터', ''),
        @('바른센터', ''), @('사랑센터', ''))
    $n = 0
    foreach ($item in $apartData) {
        $n++
        $apartRows.Add([ordered]@{ '이름' = (Get-FakeName (700 + $n)); '성별' = @('남', '여')[$n % 2]; '생년월일' = ('{0}-01-01' -f (1950 + $n * 5)); '과정' = '행복반'; '센터' = $item[0]; '따로둘묶음' = $item[1] })
    }
    $apartCsv = Join-Path $inputs '묶음_최종명단.csv'
    Write-FakeCsv $apartCsv $apartRows @('이름', '성별', '생년월일', '과정', '센터', '따로둘묶음')
    $apartFile = Join-Path (Join-Path (Join-Path (Join-Path $w7 '지식') '조배정') '3차') '따로둘사람.csv'
    Write-FakeText $apartFile ("# 함께 두지 않을 사람`r`n{0},{1}`r`n" -f (Get-FakeName 705), (Get-FakeName 706)) 'utf8bom'
    $draft7 = Invoke-Tool $w7 'Draft' 0 @('-Round', '3차', '-Roster', $apartCsv, '-EventDate', '2027-03-06', '-Groups', '2')
    $assign7 = Get-Assignments $w7 '3차' 'v001'
    $groupOf = @{}
    foreach ($row in $assign7) { $groupOf[$row['이름']] = $row['조'] }
    Assert-True ($groupOf[(Get-FakeName 701)] -cne $groupOf[(Get-FakeName 702)]) '산하단체 묶음(가람지부·가람모임)이 같은 조'
    Assert-True ($groupOf[(Get-FakeName 703)] -cne $groupOf[(Get-FakeName 704)]) '따로 둘 묶음 칸이 같은 조'
    Assert-True ($groupOf[(Get-FakeName 705)] -cne $groupOf[(Get-FakeName 706)]) '따로둘사람.csv 가 같은 조'
    Assert-True (@(Get-Rows $draft7 '4').Count -eq 0) '묶음 자료의 기준 4 어긋남'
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
    Pass '7 산하단체 묶음·따로 둘 묶음 칸·따로둘사람.csv'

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
    Assert-True ($notice.Contains('## 1. 인쇄 담당 (사람)') -and $notice.Contains('## 2. 조장방 (방)') -and $notice.Contains('이름 목록은 첨부 파일로 확인') -and $notice.Contains('3. 자리표')) '알림 초안의 받는 곳 순서와 이어서 고칠 것'
    Assert-True ($confirm.delivery -ceq 'not_sent' -and -not (Test-Path -LiteralPath (Join-Path (Join-Path $w1 '결과') '공지'))) '발송 흔적 없음'
    $after = Invoke-Tool $w1 'Status' 0 @('-Round', '3차')
    Assert-True ($after.state -ceq 'confirmed' -and $after.confirmed.version -ceq 'v005') '확정 뒤 Status'
    # 연쇄순서가 없으면 「알릴 곳 확인 필요」
    $confirm7 = Invoke-Tool $w7 'Confirm' 0 @('-Round', '3차', '-Version', 'v001', '-Digest', $draft7.digest)
    Assert-True ($confirm7.routing.problem -and ([IO.File]::ReadAllText((Join-Path $w7 ($confirm7.notice_draft -replace '/', [IO.Path]::DirectorySeparatorChar)), [Text.Encoding]::UTF8)).Contains('알릴 곳 확인 필요')) '연쇄순서 없음 → 알릴 곳 확인 필요'
    Pass '11 수정(swap·move·leader)·생긴/없어진 어긋남·digest·버전·취소·확정·알림 초안'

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
    Pass ('13 200명 성능: {0}초' -f $script:timings['200명 Draft 초'])

    # ---------- 10. 개인정보: 출력과 결과 폴더 전체 ----------
    $texts = New-Object System.Collections.Generic.List[string]
    foreach ($text in $script:allOutput) { $texts.Add($text) }
    foreach ($work in @($w1, $w2, $w3, $w6, $w7, $w9, $w9b, $w13)) {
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
    foreach ($group in @('normalPeople', 'hardPeople', 'largePeople', 'unevenPeople')) { foreach ($person in (Get-Variable -Name $group -ValueOnly)) { $birthStrings.Add($person['생년월일']) } }
    foreach ($item in $edgeData) { if ($item[2] -match '\d{4}-\d{2}-\d{2}|\d{6,8}|\d{4}\.\d') { $birthStrings.Add($item[2]) } }
    $hits = 0
    foreach ($text in $texts) {
        foreach ($marker in @('PHONE-MARKER', 'ADDR-MARKER', 'COUNSEL-MARKER', '연습 메모')) { if ($text.Contains($marker)) { $hits++ } }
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
