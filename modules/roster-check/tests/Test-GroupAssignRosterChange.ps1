# 합성 명단으로 현재과정과 분반 선택, 앞 확정에서 이어 쓰기, 확정 파일 검사를 확인합니다.
$ErrorActionPreference = 'Stop'
# Child group-assign emits UTF-8 JSON; match its encoding even in a CP949 host.
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
. (Join-Path $PSScriptRoot 'New-GroupFixtures.ps1')
$tool = Join-Path (Split-Path $PSScriptRoot) 'skills/staff-group-assign/group-assign.ps1'
$engine = (Get-Process -Id $PID).Path
$temp = [IO.Path]::GetTempPath()
if ($temp.StartsWith('/var/')) { $temp = '/private' + $temp }
$work = Join-Path $temp ('group-roster-change-' + [Guid]::NewGuid().ToString('N'))
$null = [IO.Directory]::CreateDirectory($work)
$calls = 0

function Check($Condition, [string]$Message) {
    if (-not $Condition) { throw ('시험 실패: ' + $Message) }
}

function Run-Group([string]$Action, [string[]]$Options, [string]$Code = '', [string]$Root = $work) {
    $script:calls++
    $lines = & $engine -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $tool -Action $Action -WorkDir $Root @Options 2>&1
    $exit = $LASTEXITCODE
    $json = $lines -join "`n"
    $result = $json | ConvertFrom-Json
    if ($Code) { Check ($exit -eq 2 -and $result.code -ceq $Code) ("{0}: {1}, 기대 {2}" -f $Action, $json, $Code) }
    else { Check ($exit -eq 0) ("{0}: {1}" -f $Action, $json) }
    return $result
}

function Get-CsvRows([string]$Round, [string]$Version) {
    return @(Import-Csv -LiteralPath (Join-Path $work ("결과/조배정/{0}/{1}/조편성표.csv" -f $Round, $Version)) -Encoding UTF8)
}

function Get-GroupHash([string]$Path) { return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }

function Get-GroupFiles([string]$Folder) {
    $hashes = @{}
    foreach ($file in (Get-ChildItem -LiteralPath $Folder -File)) { $hashes[$file.Name] = Get-GroupHash $file.FullName }
    return $hashes
}

function Verify-Files([string]$Folder, $Before) {
    $after = Get-GroupFiles $Folder
    Check ($after.Count -eq $Before.Count) '확정 파일 수 보존'
    foreach ($name in $Before.Keys) { Check ($Before[$name] -ceq $after[$name]) ('원본 보존 ' + $name) }
}

function Version-Args([string]$Round, $Version) { return @('-Round', $Round, '-Version', $Version.version, '-Digest', $Version.digest) }

try {
    $institution = Join-Path $work '기관설정/조배정_기준.json'
    Write-FakeText $institution '{"require_division":true}' 'utf8'
    Write-FakeText (Join-Path $work '내설정/조배정_기준.json') '{"require_division":false}' 'utf8'
    $path = Join-Path $work '명단.csv'
    $path2 = Join-Path $work '변동.csv'
    $leadersPath = Join-Path $work '조장.csv'
    $leadersPath2 = Join-Path $work '조장변동.csv'
    $common = @('-Round', '분반', '-Roster', $path, '-EventDate', '2027-03-06')
    $people = New-FakePeople @(@{ course = '가과정'; count = 8 }, @{ course = '나과정'; count = 4 }) 40
    $people[8]['이름'] = $people[0]['이름'] # 이름이 같아도 과정과 센터가 달라 정확히 이을 수 있습니다.
    $columns = $script:FakeRosterColumns
    foreach ($title in @(' 참가자1 : 과정 선택 ', '과 정 선 택', '분 반')) {
        foreach ($person in $people) { $person[$title] = '시험가분반' }
        Write-FakeCsv $path $people ($columns + $title)
        $plan = Run-Group 'Plan' $common
        Check ($plan.roster.columns.'분반'.column -ceq 'J' -and $plan.config.require_division) '정확한 이름과 공백 정규화'
        Check (-not (($plan | ConvertTo-Json -Depth 10).Contains('시험가분반'))) '분반 값이 Plan에 나오지 않음'
        foreach ($person in $people) { $person.Remove($title) }
    }

    foreach ($person in $people) { $person['과정 선택 안내'] = '시험가분반'; $person['선택표시'] = '시험나분반' }
    Write-FakeCsv $path $people ($columns + @('과정 선택 안내', '선택표시'))
    $missing = Run-Group 'Plan' $common 'needs_column'
    Check ($missing.detail.field -ceq '분반') '부분 이름은 선택하지 않고 개인 설정으로 우회하지 않음'
    foreach ($spec in @('분반=K', '분반=선택표시')) {
        Check ((Run-Group 'Plan' ($common + @('-Columns', $spec))).roster.columns.'분반'.column -ceq 'K') '명시 열과 명시 제목'
    }
    foreach ($spec in @('분반=선택', '분반=ZZZ')) { $null = Run-Group 'Plan' ($common + @('-Columns', $spec)) 'needs_column' }
    foreach ($spec in @('분반=연락처', '분반=생년월일', '분반=상담메모', '분반=E')) {
        $null = Run-Group 'Plan' ($common + @('-Columns', $spec)) 'sensitive_column'
    }
    foreach ($spec in @('분반=F', '과정=K;분반=K', '분반=K;분반=J')) {
        $null = Run-Group 'Plan' ($common + @('-Columns', $spec)) 'invalid_arguments'
    }
    $people[0]['선택표시'] = ' '
    Write-FakeCsv $path $people ($columns + @('과정 선택 안내', '선택표시'))
    $blank = Run-Group 'Draft' ($common + @('-Columns', '분반=K', '-Groups', '3')) 'division_blank'
    Check ($blank.detail.column -ceq 'K' -and $blank.detail.rows.Count -eq 1 -and $blank.detail.rows[0] -eq 2) '빈 값은 위치만 반환'
    foreach ($value in @('1970-01-01', ('0' + '10-0000-1234'), 'fake@example.com', '가람로 12', '=A1')) {
        $people[0]['선택표시'] = $value
        Write-FakeCsv $path $people ($columns + @('과정 선택 안내', '선택표시'))
        $blocked = Run-Group 'Plan' ($common + @('-Columns', '분반=K')) 'sensitive_column'
        Check (-not (($blocked | ConvertTo-Json -Depth 10).Contains($value))) '잘못 고른 칸 값 가림'
    }
    foreach ($person in $people) { $person['분반'] = '시험가분반'; $person['과정 선택'] = '시험나분반' }
    Write-FakeCsv $path $people ($columns + @('분반', '과정 선택'))
    $duplicate = Run-Group 'Plan' $common 'needs_column'
    Check ($duplicate.detail.field -ceq '분반' -and ($duplicate.detail.columns -join ',') -ceq 'J,K') '둘 중 자동 선택 금지'
    $null = Run-Group 'Plan' ($common + @('-Columns', '분반=K'))
    Write-FakeCsv $path $people ($columns + @('분반', ' 분 반 '))
    $null = Run-Group 'Plan' ($common + @('-Columns', '분반=분반')) 'needs_column'
    $null = Run-Group 'Plan' ($common + @('-Columns', '분반=J'))
    Write-FakeCsv $path $people $columns
    $legacyRoot = Join-Path $work '비분반업무'
    $null = [IO.Directory]::CreateDirectory($legacyRoot)
    $null = Run-Group 'Draft' ($common + @('-Groups', '3')) '' $legacyRoot
    $legacyPath = Join-Path $legacyRoot '결과/조배정/분반/v001/조편성표.csv'
    Check (@(Import-Csv -LiteralPath $legacyPath -Encoding UTF8 | Where-Object { $_.'분반' }).Count -eq 0) '비분반 업무는 빈 분반 칸으로 종전처럼 배정'

    # 엑셀 명단에도 같은 선택과 값을 적용합니다. 조장 목록에는 분반이 없습니다.
    $xlsx = Join-Path $work '명단.xlsx'
    Write-FakeXlsx $xlsx $people ($columns + '분반')
    $xlsxPlan = Run-Group 'Plan' @('-Round', '엑셀', '-Roster', $xlsx)
    Check ($xlsxPlan.roster.columns.'분반'.column -ceq 'J') '엑셀 분반 열'
    $leaders = New-FakeLeaders @(@{ course = '가과정'; center = '라온센터' }, @{ course = '가과정'; center = '나래센터' }, @{ course = '나과정'; center = '하람센터' })
    Write-FakeCsv $leadersPath $leaders $script:FakeLeaderColumns

    # 최고과정과 분반에도 과정 값이 들어 있어도 기관 명단의 현재과정으로 대신 쓰지 않습니다.
    $strictConfig = '{"require_division":true,"roster_course_header":"현재과정","columns":{"course":["과정","대상과정"]}}'
    Write-FakeText $institution $strictConfig 'utf8'
    $coursePath = Join-Path $work '현재과정.csv'
    $courseArgs = @('-Round', '현재과정', '-Roster', $coursePath, '-EventDate', '2027-03-06')
    $courseBase = @($columns | Where-Object { $_ -cne '과정' }) + @('최고과정', '참가자1: 과정 선택')
    $courseHeaders = $courseBase + @('현재과정 안내', '진행단계', '현 재 과 정')
    foreach ($person in $people) {
        $person['최고과정'] = '9과정'
        $person['참가자1: 과정 선택'] = '2과정'
        $person['현재과정 안내'] = '9과정'
        $person['진행단계'] = $person['과정']
        $person['현 재 과 정'] = $person['과정']
        $person['현재과정'] = $person['과정']
    }
    Write-FakeCsv $coursePath $people $courseHeaders
    $exact = Run-Group 'Plan' $courseArgs
    Check ($exact.roster.columns.'과정'.column -ceq 'M' -and $exact.roster.columns.'분반'.column -ceq 'J' -and
        ($exact.courses.people -join ',') -ceq '8,4') '최고과정과 분반과 구별하여 현재과정만 사용'
    Write-FakeCsv $coursePath $people $courseBase
    $missing = Run-Group 'Plan' $courseArgs 'needs_column'
    Check ($missing.detail.field -ceq '과정' -and $missing.detail.columns -ccontains 'I' -and
        -not $missing.recommendation) '현재과정이 빠지면 최고과정이 있어도 조 수를 추천하지 않음'
    $null = Run-Group 'Draft' ($courseArgs + @('-Groups', '3')) 'needs_column'
    $legacyPlan = Run-Group 'Plan' $courseArgs '' $legacyRoot
    Check ($legacyPlan.roster.columns.'과정'.column -ceq 'I' -and $legacyPlan.courses[0].course -ceq '9과정') '비설정 일반 업무는 기존 포함 일치'
    Write-FakeText (Join-Path $legacyRoot '내설정/조배정_기준.json') '{"roster_course_header":"현재과정"}' 'utf8'
    Check ((Run-Group 'Plan' $courseArgs '' $legacyRoot).roster.columns.'과정'.column -ceq 'I') '내 설정의 키는 일반 업무에 적용하지 않음'

    $alternateHeaders = $courseBase + @('현재과정 안내', '진행단계')
    Write-FakeCsv $coursePath $people $alternateHeaders
    $null = Run-Group 'Plan' $courseArgs 'needs_column'
    foreach ($spec in @('과정=L', '과정=진행 단계', '과정=L;머리글=1')) {
        $manual = Run-Group 'Plan' ($courseArgs + @('-Columns', $spec))
        Check ($manual.roster.columns.'과정'.column -ceq 'L' -and ($manual.courses.people -join ',') -ceq '8,4') '직원이 확인한 현재과정 대체 열'
    }
    foreach ($spec in @('과정=최고과정', '과정=I', '과정=J', '과정=A', '과정=F', '과정=L;분반=L', '센터=L;과정=L', '과정=L;과정=I')) {
        $null = Run-Group 'Plan' ($courseArgs + @('-Columns', $spec)) 'invalid_arguments'
    }
    foreach ($spec in @('과정=연락처', '과정=상담메모', '과정=C')) {
        $null = Run-Group 'Plan' ($courseArgs + @('-Columns', $spec)) 'sensitive_column'
    }
    foreach ($spec in @('과정=단계', '과정=ZZZ', '이름=A;과정=L;머리글=0')) {
        $null = Run-Group 'Plan' ($courseArgs + @('-Columns', $spec)) 'needs_column'
    }
    $people[0]['진행단계'] = 'fake@example.com'
    Write-FakeCsv $coursePath $people $alternateHeaders
    $sensitive = Run-Group 'Plan' ($courseArgs + @('-Columns', '과정=L')) 'sensitive_column'
    Check (-not (($sensitive | ConvertTo-Json -Depth 10).Contains('fake@example.com'))) '대체 열의 민감한 값 가림'
    $people[0]['진행단계'] = $people[0]['과정']

    Write-FakeCsv $coursePath $people ($courseHeaders + '현재과정')
    $duplicate = Run-Group 'Plan' $courseArgs 'needs_column'
    Check ($duplicate.detail.field -ceq '과정' -and ($duplicate.detail.columns -join ',') -ceq 'M,N') '정규화 후 복수 과정 후보는 열 문자만 반환'
    $null = Run-Group 'Plan' ($courseArgs + @('-Columns', '과정=현재과정')) 'needs_column'
    Check ((Run-Group 'Plan' ($courseArgs + @('-Columns', '과정=N'))).roster.columns.'과정'.column -ceq 'N') '복수 후보에서 직원이 열 문자로 선택'
    Write-FakeCsv $coursePath $people $courseHeaders
    $null = Run-Group 'Plan' ($courseArgs + @('-Columns', '센터=M')) 'invalid_arguments'

    $courseXlsx = Join-Path $work '현재과정.xlsx'
    foreach ($person in $people) { $person['cUrReNt CoUrSe'] = $person['과정'] }
    Write-FakeText $institution '{"require_division":true,"roster_course_header":"Current Course"}' 'utf8'
    Write-FakeXlsx $courseXlsx $people ($courseBase + 'cUrReNt CoUrSe')
    $xlsxPlan = Run-Group 'Plan' @('-Round', '현재과정엑셀', '-Roster', $courseXlsx)
    Check ($xlsxPlan.roster.columns.'과정'.column -ceq 'K' -and $xlsxPlan.roster.columns.'분반'.column -ceq 'J') '엑셀 과정 머리글의 공백과 대소문자 정규화'
    foreach ($value in @('""', 'null', 'true', '["현재과정"]', '"최고과정"', '"과정 선택"', '"연락처"')) {
        Write-FakeText $institution ('{"roster_course_header":' + $value + '}') 'utf8'
        $null = Run-Group 'Plan' $courseArgs 'config_invalid'
    }
    Write-FakeText $institution $strictConfig 'utf8'

    $leaderAlias = Join-Path $work '별도조장.csv'
    foreach ($leader in $leaders) { $leader['대상과정 안내'] = $leader['과정'] }
    Write-FakeCsv $leaderAlias $leaders @('이름', '센터', '대상과정 안내', '연락처', '조')
    $leaderPlan = Run-Group 'Plan' ($courseArgs + @('-Leaders', $leaderAlias))
    Check ($leaderPlan.leaders.columns.'과정'.column -ceq 'C' -and ($leaderPlan.courses.leaders -join ',') -ceq '2,1') '별도 조장 목록은 설정 별칭과 포함 일치를 계속 사용'

    $columns = @($columns | ForEach-Object { if ($_ -ceq '과정') { '현재과정' } else { $_ } })
    Write-FakeCsv $path $people ($columns + '분반')
    $initialHash = Get-GroupHash $path
    $initialLeaderHash = Get-GroupHash $leadersPath
    $round = '이어쓰기'
    $baseArgs = @('-Round', $round, '-Roster', $path, '-Leaders', $leadersPath, '-EventDate', '2027-03-06', '-Groups', '가과정=2,나과정=1')
    $v1 = Run-Group 'Draft' $baseArgs
    $rows1 = Get-CsvRows $round $v1.version
    Check (($rows1[0].PSObject.Properties.Name -join ',') -ceq '조,역할,이름,과정,성별,연령그룹,센터,명단 행,분반') 'CSV의 기존 열 순서와 마지막 분반'
    Check (@($rows1 | Where-Object { $_.'역할' -ceq '조장' -and $_.'분반' }).Count -eq 0) '조장 분반은 빔'
    Check (@($rows1 | Where-Object { $_.'역할' -ceq '참가자' -and $_.'분반' -ceq '시험가분반' }).Count -eq 12) '참가자 분반 값 보존'
    Check (-not (($v1 | ConvertTo-Json -Depth 12).Contains('시험가분반'))) '분반 값이 Draft JSON에 나오지 않음'
    Check (-not (Run-Group 'Status' @('-Round', $round)).confirmed_current) '미확정 버전은 사용 불가'
    $confirm1 = Run-Group 'Confirm' (Version-Args $round $v1)
    $roundDir = Join-Path $work "결과/조배정/$round"
    $dir1 = Join-Path $roundDir 'v001'
    $receiptDir1 = Join-Path $roundDir '확정/v001'
    $reviewPath1 = Join-Path $dir1 'review.json'
    $review1 = Get-Content -LiteralPath $reviewPath1 -Raw -Encoding UTF8 | ConvertFrom-Json
    $receiptPath1 = Join-Path $work $confirm1.confirmation
    $receipt1 = Get-Content -LiteralPath $receiptPath1 -Raw -Encoding UTF8 | ConvertFrom-Json
    $csv1 = Join-Path $dir1 '조편성표.csv'
    Check ($receipt1.digest -ceq (Get-GroupHash $reviewPath1) -and $receipt1.csv_sha256 -ceq (Get-GroupHash $csv1) -and
        $review1.division.csv_sha256 -ceq $receipt1.csv_sha256 -and $receipt1.division.column -ceq 'J' -and
        $confirm1.confirmed.receipt_sha256 -ceq (Get-GroupHash $receiptPath1)) '확정과 검토와 분반이 든 CSV의 해시 연결'
    Check (-not ((Get-Content -LiteralPath $reviewPath1 -Raw -Encoding UTF8).Contains('시험가분반'))) '검토 기록은 실제 분반 값을 복제하지 않음'
    $files1 = Get-GroupFiles $dir1
    $receipts1 = Get-GroupFiles $receiptDir1

    # 한번 필수로 확정한 회차는 설정을 내리더라도 분반 없이 새 판을 만들 수 없습니다.
    Write-FakeText $institution ($strictConfig.Replace('"require_division":true', '"require_division":false')) 'utf8'
    $null = Run-Group 'Draft' $baseArgs 'config_invalid'
    $downgraded = Run-Group 'Status' @('-Round', $round)
    Check (-not $downgraded.confirmed_current -and $downgraded.code -ceq 'basis_changed') '분반 의무를 내린 설정으로 확정을 사용할 수 없음'
    Write-FakeText $institution $strictConfig 'utf8'

    $people[0]['분반'] = '시험나분반'
    $reversed = $people.ToArray()
    [Array]::Reverse($reversed)
    Write-FakeCsv $path2 $reversed ($columns + '분반')
    $leaderReverse = $leaders.ToArray()
    [Array]::Reverse($leaderReverse)
    Write-FakeCsv $leadersPath2 $leaderReverse $script:FakeLeaderColumns
    $currentArgs = @('-Round', $round, '-Roster', $path2, '-Leaders', $leadersPath2)
    $v2 = Run-Group 'Draft' $currentArgs
    Check ($v2.version -ceq 'v002' -and $v2.roster_change.previous_version -ceq 'v001' -and $v2.roster_change.moved -eq 0 -and
        $v2.roster_change.added -eq 0 -and $v2.roster_change.removed -eq 0 -and $v2.roster_change.leader_moved -eq 0 -and
        $v2.roster_change.division_changed -eq 1 -and $v2.roster_change.division_changed_rows[0] -eq 13) '행이 바뀌어도 분반만 반영하고 조와 조장 유지'
    $rows2 = Get-CsvRows $round $v2.version
    foreach ($old in $rows1) {
        $same = @($rows2 | Where-Object { $_.'이름' -ceq $old.'이름' -and $_.'센터' -ceq $old.'센터' -and $_.'역할' -ceq $old.'역할' })
        Check ($same.Count -eq 1 -and $same[0].'조' -ceq $old.'조') '조편성표에서 직접 확인한 사람과 조장 유지'
    }
    $status = Run-Group 'Status' @('-Round', $round)
    Check (-not $status.confirmed_current -and $status.confirmed.version -ceq 'v001' -and $status.version -ceq 'v002') '과거 확정과 검토 중 버전을 구별'
    $null = Run-Group 'Confirm' (Version-Args $round $v1) 'review_not_current'
    $null = Run-Group 'Cancel' (Version-Args $round $v2)

    # 이름이 겹친 채 복합키가 달라지거나 양쪽 어디든 복합키가 중복되면 중단합니다.
    $oldCenter = $people[0]['센터']
    $people[0]['센터'] = '지은센터'
    Write-FakeCsv $path2 $people ($columns + '분반')
    $ambiguous = Run-Group 'Draft' $currentArgs 'ambiguous_roster_change'
    Check ($ambiguous.detail.rows[0] -eq 2 -and $ambiguous.detail.previous_rows[0] -eq 2) '같은 이름의 불일치에 두 명단 행을 알림'
    $people[0]['센터'] = $oldCenter
    Write-FakeCsv $path2 ($people.ToArray() + $people[0]) ($columns + '분반')
    $null = Run-Group 'Draft' $currentArgs 'ambiguous_roster_change'
    $oldDupArgs = @('-Round', '중복', '-Roster', $path2, '-Groups', '3')
    $oldDup = Run-Group 'Draft' $oldDupArgs
    $null = Run-Group 'Confirm' (Version-Args '중복' $oldDup)
    $null = Run-Group 'Draft' @('-Round', '중복', '-Roster', $path) 'ambiguous_roster_change'

    # 4명씩 두 조에서 같은 조의 두 사람이 빠지면 3명씩 되도록 기존 한 사람만 옮깁니다.
    $drop = @($rows1 | Where-Object { $_.'조' -eq '1' -and $_.'역할' -eq '참가자' } | Select-Object -First 2)
    $people[[int]$drop[0].'명단 행' - 2]['상태'] = '취소'
    $deletedName = $drop[1].'이름'
    $deletedCenter = $drop[1].'센터'
    $newPerson = (New-FakePeople @(@{ course = '나과정'; count = 1 }) 200)[0]
    $newPerson['분반'] = '시험가분반'
    $newPerson['현재과정'] = $newPerson['과정']
    $updated = @($newPerson) + @($reversed | Where-Object { $_['이름'] -cne $deletedName -or $_['센터'] -cne $deletedCenter })
    Write-FakeCsv $path2 $updated ($columns + '분반')
    $updatedHash = Get-GroupHash $path2
    $updatedLeaderHash = Get-GroupHash $leadersPath2
    $v3 = Run-Group 'Draft' $currentArgs
    Check ($v3.version -ceq 'v003' -and $v3.roster_change.previous_version -ceq 'v001' -and $v3.roster_change.added -eq 1 -and
        $v3.roster_change.removed -eq 2 -and $v3.roster_change.moved -eq 1 -and $v3.roster_change.moved_rows[0].reason -ceq 'balance') '취소와 삭제와 추가, 인원 차이 때문에 필요한 최소 이동'
    Check ($v3.roster_change.added_rows[0] -eq 2 -and
        (($v3.roster_change.removed_previous_rows | Sort-Object) -join ',') -ceq (($drop.'명단 행' | ForEach-Object { [int]$_ } | Sort-Object) -join ',')) '추가·제외 행은 각각 현재와 직전 확정의 위치'
    $aGroups = @($v3.groups | Where-Object { $_.course -ceq '가과정' })
    Check ($aGroups.Count -eq 2 -and $aGroups[0].size -eq 3 -and $aGroups[1].size -eq 3) '인원 기준 준수'
    Check (@($v3.violations | Where-Object { $_.criterion -in @('1', '인원') }).Count -eq 0) '과정과 인원 기준 어긋남 없음'
    Check ($v3.roster_change.leader_moved -eq 0) '조장 유지'

    foreach ($file in @($reviewPath1, $csv1, $receiptPath1)) {
        $saved = [IO.File]::ReadAllBytes($file)
        [IO.File]::AppendAllText($file, ' ')
        try {
            $unsafe = Run-Group 'Status' @('-Round', $round)
            Check ($unsafe.code -ceq 'version_changed' -and -not $unsafe.confirmed -and -not $unsafe.confirmed_current) '앞 확정이 바뀌면 상태에서 사용 표시를 내림'
            $null = Run-Group 'Confirm' (Version-Args $round $v3) 'version_changed'
        }
        finally { [IO.File]::WriteAllBytes($file, $saved) }
    }
    $c3 = Run-Group 'Confirm' (Version-Args $round $v3)
    Check ($c3.confirmed_current -and (Run-Group 'Status' @('-Round', $round)).confirmed_current) '새로 확정된 버전이 현재 확정'
    $saved = [IO.File]::ReadAllBytes($csv1)
    [IO.File]::AppendAllText($csv1, ' ')
    try { $null = Run-Group 'Draft' $currentArgs 'version_changed' }
    finally { [IO.File]::WriteAllBytes($csv1, $saved) }

    # 이미 확정한 변동 초안을 수정하고 다시 확정해도 같은 변동 근거를 확인합니다.
    $rows3 = Get-CsvRows $round $v3.version
    $a = @($rows3 | Where-Object { $_.'조' -ceq '1' -and $_.'역할' -ceq '참가자' })[0]
    $b = @($rows3 | Where-Object { $_.'조' -ceq '2' -and $_.'역할' -ceq '참가자' })[0]
    $body = @{ changes = @(@{ op = 'swap'; a = @{ name = $a.'이름'; row = [int]$a.'명단 행' }
        b = @{ name = $b.'이름'; row = [int]$b.'명단 행' } }) } | ConvertTo-Json -Depth 5 -Compress
    Write-FakeText (Join-Path $roundDir '요청/swap.json') $body 'utf8'
    $v4 = Run-Group 'Revise' ((Version-Args $round $v3) + @('-Request', 'swap'))
    Check ($v4.roster_change.previous_version -ceq 'v001' -and $v4.roster_change.moved -ge 1) '수정 버전에도 직전 다른 명단으로부터의 변동을 기록'
    $null = Run-Group 'Confirm' (Version-Args $round $v4)
    Check ((Run-Group 'Status' @('-Round', $round)).confirmed_current) '수정 확정 뒤 근거 검증'
    Check ((Get-GroupHash $path) -ceq $initialHash -and (Get-GroupHash $leadersPath) -ceq $initialLeaderHash -and
        (Get-GroupHash $path2) -ceq $updatedHash -and (Get-GroupHash $leadersPath2) -ceq $updatedLeaderHash) '명단과 조장 원본 불변'
    Verify-Files $dir1 $files1
    Verify-Files $receiptDir1 $receipts1
    $v5 = Run-Group 'Draft' ($currentArgs + @('-Groups', '가과정=1,나과정=2'))
    $aOne = @($v5.groups | Where-Object { $_.course -ceq '가과정' })
    $bTwo = @($v5.groups | Where-Object { $_.course -ceq '나과정' })
    Check ($v5.roster_change.previous_version -ceq 'v004' -and $v5.roster_change.moved -eq 5 -and $aOne.Count -eq 1 -and
        $bTwo.Count -eq 2 -and (($bTwo.group | Sort-Object) -join ',') -ceq '3,4') '조 수가 바뀌어도 조 번호를 다시 매기지 않고 최소 인원 이동'
    $null = Run-Group 'Confirm' (Version-Args $round $v5)
    Check ((Run-Group 'Status' @('-Round', $round)).confirmed_current) '여러 번 확정한 뒤 모든 앞 근거 검증'
    $cross = '과정복구'
    $crossArgs = @('-Round', $cross, '-Roster', $path, '-Leaders', $leadersPath)
    $x1 = Run-Group 'Draft' ($crossArgs + @('-Groups', '가과정=2,나과정=1'))
    $origin = @(Get-CsvRows $cross $x1.version | Where-Object { $_.'조' -ceq '1' -and $_.'역할' -ceq '참가자' })[0]
    $crossEdit = @{ changes = @(@{ op = 'move'; person = @{ name = $origin.'이름'; row = [int]$origin.'명단 행' }; to = 3 }) } |
        ConvertTo-Json -Depth 5 -Compress
    Write-FakeText (Join-Path $work "결과/조배정/$cross/요청/cross.json") $crossEdit 'utf8'
    $x2 = Run-Group 'Revise' ((Version-Args $cross $x1) + @('-Request', 'cross'))
    $null = Run-Group 'Confirm' (Version-Args $cross $x2)
    $x3 = Run-Group 'Draft' $crossArgs
    Check ($x3.roster_change.moved -eq 1 -and $x3.roster_change.moved_rows[0].reason -ceq 'course' -and
        $x3.roster_change.moved_rows[0].row -eq [int]$origin.'명단 행' -and
        @($x3.violations | Where-Object { $_.criterion -in @('1', '인원') }).Count -eq 0) '앞 확정의 과정 위반을 한 사람만 옮겨 바로잡음'

    Write-Output ("조 배정 분반·변동 시험 통과 ({0}회 도구 호출)." -f $calls)
}
finally {
    Remove-Item -LiteralPath $work -Recurse -Force
}
