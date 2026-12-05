$ErrorActionPreference = 'Stop'
$entry = Join-Path (Split-Path -Parent $PSScriptRoot) 'skills/staff-notice-send/notice.ps1'
. (Join-Path (Split-Path -Parent $entry) 'notice-common.ps1')
$workName = '○○캠프'
$bundleId = '시험_공지'
$sessionId = '이번_회차'
$previousId = '지난_회차'
$today = [datetime]::Today
$baseDate = $today.AddDays(35)
$previousDate = $today.AddDays(-8)
$originalDate = $today.AddDays(-37)
$emoji = '😀 ❤️ 👨‍👩‍👧 🇰🇷'
$chainText = @'
## 업무: ○○캠프

### 알릴 곳

> 합성 시험에 쓰는 알릴 곳입니다.

| 넣을 내용 | 종류 | 알릴 곳 | 언제 | 넣지 않을 것 |
|---|---|---|---|---|
| 바뀐 조 | 방 | 조장방 | 바뀌면 | 연락처 |
| 일정 | 방 | 강사방 | 바뀌면 | 상담 내용 |
| 수량 | 사람 | 행정 담당 | 바뀌면 | 사유 |
| 자리 | 방 | 미등록 방 | 바뀌면 | 연락처 |
| 시간 | 방 | 꺼진 방 | 바뀌면 | 연락처 |
| 인원 |  | 뜻 모를 곳 | 바뀌면 | 연락처 |

## 변경 종류별 알릴 곳

| 알릴 곳(차례대로) | 변경 |
|---|---|
| 조장방 → 행정 담당 | 분반 변동 |
| 강사방, 미등록 방 | 인원 변동 |
'@
$settings = [ordered]@{
    notice_send_enabled = $true; notice_max_rooms = 8; notice_max_chars = 1500
    rooms = @(
        [ordered]@{ name = '○○ 조장 시험방'; members = 6; notice = $true; notice_name = '조장방' }
        [ordered]@{ name = '○○ 강사 시험방'; members = 4; notice = $true; notice_name = '강사방' }
        [ordered]@{ name = '○○ 중지 시험방'; members = 3; notice = $false; notice_name = '꺼진 방' }
    )
}

function Assert-NoticeEqual {
    param($Actual, $Expected, [string]$Label)
    if ($Actual -cne $Expected) { throw "$script:testName ($Label) 기대 [$Expected], 실제 [$Actual]" }
}

function New-FixtureFile {
    param([string]$Relative, [string]$Text, $Encoding = $script:NoticeUtf8)
    $path = Join-Path $root $Relative
    $null = [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path, $Text, $Encoding)
}

function New-FixtureJson {
    param([string]$Relative, $Data)
    New-FixtureFile $Relative (ConvertTo-Json -InputObject $Data -Depth 18)
}

function Invoke-NoticeTest {
    param([hashtable]$Arguments, [int]$ExitCode = 0, [string]$ErrorCode = '')
    $output = @(& $entry -WorkDir $root @Arguments -Verbose 4>&1)
    $actual = $LASTEXITCODE
    $json = @($output | Where-Object { $_ -is [string] })
    $verbose = @($output | Where-Object { $_ -isnot [string] })
    Assert-NoticeEqual $json.Count 1 "$($Arguments.Action) JSON 1개"
    $result = $json[0] | ConvertFrom-Json
    if ($actual -ne $ExitCode) { throw "$script:testName ($($Arguments.Action)) 종료 $actual, 기대 $ExitCode. $($result.error) $($result.message) $($result.findings.message -join " / ") $verbose" }
    Assert-NoticeEqual ([string]$result.error) $ErrorCode "$($Arguments.Action) 오류 코드"
    Assert-NoticeEqual $result.ok ($ExitCode -eq 0) "$($Arguments.Action) 성공 여부"
    return $result
}

function Assert-NoticeFinding {
    param($Result, [string]$Code, [int]$Number = 1)
    $findings = $Result.findings
    if ($Result.items) { $findings = ($Result.items | Where-Object no -eq $Number).findings }
    if ($Code -cnotin $findings.code) { throw "$script:testName 항목 $Number 에 $Code 없음. 받은 결과 [$($findings.code -join ', ')]" }
}

function New-FixtureMessage {
    param([int]$No, [string]$Target, [int]$Start, [int]$End, $Fills = @())
    return [ordered]@{ no = $No; title = "안내 $No"; target = $Target; lines = @($Start,$End); fills = @($Fills) }
}

function New-FixtureBundle {
    param([string]$Id = $bundleId, [string]$Place = '지식')
    $source = @(
        "첫 글 $emoji"
        ''
        "`t  $(Format-NoticeDate $originalDate 'M월 d일(요일)') / $(Format-NoticeDate $originalDate 'M/d(요일)')"
        "$(Format-NoticeDate $originalDate 'yyyy.MM.dd') $(Format-NoticeDate $originalDate '요일명')"
        '본관 및 본관  '
        '강사 안내'
        '행정 담당 안내'
        '미등록 방 안내'
        '꺼진 방 안내'
        '차수가 바뀌었습니다.'
    ) -join "`n"
    $sourceRel = "원본/$Id/20270101-123456.txt"
    New-FixtureFile "$Place/공지/$sourceRel" $source
    $fills = @(foreach ($pattern in @('M월 d일(요일)','M/d(요일)','yyyy.MM.dd','요일명')) {
        [ordered]@{ blank = '시작날짜'; format = $pattern; original = Format-NoticeDate $originalDate $pattern; occurrence = 'all' }
    })
    $fills += [ordered]@{ blank = '장소'; original = '본관'; occurrence = 'all' }
    $messages = @(
        (New-FixtureMessage 1 '조장방' 1 5 $fills)
        (New-FixtureMessage 2 '강사방' 6 6)
        (New-FixtureMessage 3 '행정 담당' 7 7)
        (New-FixtureMessage 4 '미등록 방' 8 8)
        (New-FixtureMessage 5 '꺼진 방' 9 9)
        (New-FixtureMessage 6 '조장방' 6 6)
        (New-FixtureMessage 7 '조장방' 10 10 @([ordered]@{ blank = '차수'; original = '차수'; occurrence = [object[]]@(1) }))
    )
    $messages[0].when = 'D0 12:00'
    $messages[6].change = '분반 변동'
    $definition = [ordered]@{
        format = 'staff-notice-bundle/1'; id = $Id; name = '○○ 합성 공지'; work = $workName
        source = $sourceRel; source_sha256 = Get-NoticeTextHash $source
        source_values = [ordered]@{ 시작날짜 = $originalDate.ToString('yyyy-MM-dd'); 장소 = '본관'; 차수 = '차수' }
        base_date = '시작날짜'
        blanks = @(@{ name = '시작날짜'; type = 'date' }, @{ name = '장소'; type = 'text' }, @{ name = '차수'; type = 'text' })
        messages = $messages; created = [datetimeoffset]::Now.ToString('o')
    }
    New-FixtureJson "$Place/공지/템플릿/$Id/묶음.json" $definition
    return @{ data = $definition; text = $source; path = "$Place/공지/템플릿/$Id/묶음.json"; origin = "$Place/공지/$sourceRel" }
}

function Set-FixtureSession {
    param([string]$Id = $sessionId, [string]$Location = '○○수련원 별관', [datetime]$Date = $baseDate)
    New-FixtureJson "지식/공지/회차/$Id.json" ([ordered]@{
        format = 'staff-notice-session/1'; id = $Id; work = $workName
        values = @{ 시작날짜 = $Date.ToString('yyyy-MM-dd'); 장소 = $Location; 차수 = '3차' }
        updated = [datetimeoffset]::Now.ToString('o')
    })
}

function Get-FixtureDraft {
    param([string]$Numbers = '1', [int]$ExitCode = 0)
    Invoke-NoticeTest @{ Action = 'draft'; Bundle = $bundleId; Session = $sessionId; Only = $Numbers } $ExitCode
}

function Update-FixtureDraft {
    param($Draft, [string]$Text, [int]$No = 1)
    $file = ($Draft.items | Where-Object no -eq $No).file
    New-FixtureFile "$($Draft.dir)/$file" $Text
}

function Get-FixtureCheck {
    param($Draft, [int]$ExitCode, [string[]]$Keep = @())
    Invoke-NoticeTest @{ Action = 'check'; Dir = $Draft.dir; Keep = $Keep } $ExitCode
}

$outer = Join-Path ([IO.Path]::GetTempPath()) ('staff-notice-tests-' + [Guid]::NewGuid().ToString('N'))
$tests = [ordered]@{
    N1 = {
        if ('System.Text.CodePagesEncodingProvider' -as [type]) {
            [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
        }
        $encodings = @([Text.UTF8Encoding]::new($true), [Text.UTF8Encoding]::new($false),
                       [Text.UnicodeEncoding]::new($false,$true), [Text.UnicodeEncoding]::new($true,$true), [Text.Encoding]::GetEncoding(949))
        $expected = "한글  `n다음 줄`n끝`t"
        $first = $null
        foreach ($encoding in $encodings) {
            $text = "한글  `r`n다음 줄`r끝`t"
            if ($encoding.CodePage -ne 949) { $text = $text.Normalize([Text.NormalizationForm]::FormD) }
            New-FixtureFile '지식/받은자료/시험.txt' $text $encoding
            $result = Invoke-NoticeTest @{ Action = 'save-source'; Bundle = $bundleId; From = '지식\받은자료\시험.txt' }
            Assert-NoticeEqual ([IO.File]::ReadAllText((Join-Path $root $result.path))) $expected '원본 정규화와 공백'
            Assert-NoticeEqual $result.preview[1].line 2 '미리 보기 번호'
            Assert-NoticeEqual $result.sha256 (Get-NoticeTextHash $expected) '원본 해시'
            if ($first) { Assert-NoticeEqual $result.path $first '같은 원본 중복 등록' } else { $first = $result.path }
        }
        Assert-NoticeEqual @(Get-ChildItem (Join-Path $root "지식/공지/원본/$bundleId") -File).Count 1 '파일 1개'
    }
    N2 = {
        foreach ($extension in @('csv','tsv')) {
            $delimiter = if ($extension -ceq 'csv') { ',' } else { "`t" }
            $content = "번호${delimiter}공지`n1${delimiter}`"첫 줄`n`n다음 `"`"말`"`"  `"`n2${delimiter}`n3${delimiter}끝"
            $path = "지식/받은자료/시험.$extension"
            New-FixtureFile $path $content
            $result = Invoke-NoticeTest @{ Action = 'save-source'; Bundle = $bundleId; From = $path; Column = '공지' }
            Assert-NoticeEqual ([IO.File]::ReadAllText((Join-Path $root $result.path))) "첫 줄`n`n다음 `"말`"  `n=====`n끝" '칸 내용'
            Assert-NoticeEqual "$($result.blocks[0].from)-$($result.blocks[0].to),$($result.blocks[1].from)-$($result.blocks[1].to)" '1-3,5-5' '칸별 범위'
            New-FixtureFile $path "번호${delimiter}공지`n1${delimiter}`"글`n=====`n끝`""
            $null = Invoke-NoticeTest @{ Action = 'save-source'; Bundle = $bundleId; From = $path; Column = '공지' } 2 'source_separator_conflict'
        }
    }
    N3 = {
        $original = @(($fixture.text -split "`n")[0..4]) -join "`n"
        $file = Join-Path $root "지식/공지/템플릿/$bundleId/01.txt"
        $template = [IO.File]::ReadAllText($file)
        Assert-NoticeEqual ($template.Contains('{{장소}} 및 {{장소}}')) $true '본문 빈칸'
        Assert-NoticeEqual ($template.Contains("$emoji`n`n`t  ")) $true '이모지와 줄바꿈'
        $roundtrip = Expand-NoticeTemplate $template ([pscustomobject]$fixture.data.source_values) $fixture.data.messages[0].fills
        Assert-NoticeEqual $roundtrip $original.TrimEnd(' ') '왕복 글자 일치'
        $written = [IO.File]::GetLastWriteTimeUtc($file)
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        Assert-NoticeEqual ([IO.File]::GetLastWriteTimeUtc($file)) $written '같은 템플릿 재작성 없음'
        $pattern = "M월 d일}`n다음"
        $literal = Format-NoticeDate $originalDate $pattern
        $mutated = $fixture.text.Replace('강사 안내', $literal)
        $fixture.data.messages[1].lines = @(6,7)
        foreach ($message in $fixture.data.messages[2..6]) {
            $message.lines = @(($message.lines[0] + 1),($message.lines[1] + 1))
        }
        $fixture.data.messages[1].fills = @(@{ blank = '시작날짜'; format = $pattern; original = $literal; occurrence = 'all' })
        $fixture.data.source_sha256 = Get-NoticeTextHash $mutated
        New-FixtureFile $fixture.origin $mutated
        New-FixtureJson $fixture.path $fixture.data
        $result = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        Assert-NoticeEqual $result.messages[1].preview '【시작날짜】' '여러 줄 날짜 형식과 중괄호'
    }
    N4 = {
        $date = [datetime]::new(2027,1,8)
        foreach ($pair in @(
            @('M월 d일(요일)','1월 8일(금)'), @('M/d(요일)','1/8(금)'), @('yyyy.MM.dd','2027.01.08'), @('요일명','금요일')
        )) { Assert-NoticeEqual (Format-NoticeDate $date $pair[0]) $pair[1] '날짜 형식' }
        $fixture.data.messages[0].fills[0].original = '다른 날짜'
        New-FixtureJson $fixture.path $fixture.data
        $result = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId } 1
        Assert-NoticeFinding $result 'fill_value_mismatch'
    }
    N5 = {
        $fill = $fixture.data.messages[0].fills[-1]
        $fill.occurrence = @(2)
        New-FixtureJson $fixture.path $fixture.data
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        $file = Join-Path $root "지식/공지/템플릿/$bundleId/01.txt"
        Assert-NoticeEqual ([IO.File]::ReadAllText($file).EndsWith('본관 및 {{장소}}')) $true '두 번째 자리'
        $fill.occurrence = @(3)
        New-FixtureJson $fixture.path $fixture.data
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId } 1) 'fill_not_found'
        $fill.occurrence = 'all'
        $fixture.data.messages[0].fills += $fill
        New-FixtureJson $fixture.path $fixture.data
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId } 1) 'fill_overlap'
    }
    N6 = {
        New-FixtureFile "지식/공지/템플릿/$bundleId/01.txt" '잘못 고친 글'
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'verify'; Bundle = $bundleId } 1) 'template_edited'
        $text = '{{' + $fixture.text
        New-FixtureFile $fixture.origin $text
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'verify'; Bundle = $bundleId } 1) 'source_changed'
        $fixture.data.source_sha256 = Get-NoticeTextHash $text
        New-FixtureJson $fixture.path $fixture.data
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId } 1) 'brace_in_source'
        $null = Invoke-NoticeTest @{ Action = 'draft'; Bundle = $bundleId; Session = $sessionId } 2 'bundle_blocked'
    }
    N7 = {
        $fixture.data.messages[0].fills = @()
        $fixture.data['참고'] = '모르는 필드'
        New-FixtureJson $fixture.path $fixture.data
        New-FixtureFile "지식/공지/템플릿/$bundleId/99.txt" '예전 글'
        $result = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        foreach ($code in @('unblanked_date','unblanked_value','unknown_field','orphan_template')) { Assert-NoticeFinding $result $code }
    }
    N8 = {
        $dir = Join-Path $root '기관설정/공지'
        Copy-Item -LiteralPath (Join-Path $root '지식/공지') -Destination $dir -Recurse
        $result = Invoke-NoticeTest @{ Action = 'verify'; Bundle = $bundleId }
        Assert-NoticeEqual $result.bundle.place '지식' '직원 묶음 먼저'
        Assert-NoticeFinding $result 'org_bundle_also_exists'
        $result = Invoke-NoticeTest @{ Action = 'verify'; Bundle = $bundleId; Org = $true }
        Assert-NoticeEqual $result.bundle.place '기관설정' '기관 것만'
        $result = Invoke-NoticeTest @{ Action = 'list-bundles' }
        Assert-NoticeEqual $result.bundles.Count 2 '묶음 두 곳'
        Remove-Item -LiteralPath (Join-Path $root "지식/공지/템플릿/$bundleId") -Recurse
        $result = Invoke-NoticeTest @{ Action = 'verify'; Bundle = $bundleId }
        Assert-NoticeEqual $result.bundle.place '기관설정' '기관 묶음 대체'
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId } 2 'org_bundle_readonly'
    }
    N9 = {
        $other = New-FixtureBundle '다른_묶음' '기관설정'
        $other.data.blanks += @{ name = '준비물'; type = 'text' }
        $other.data.source_values['준비물'] = '수건'
        New-FixtureJson $other.path $other.data
        $arg = @{ Action = 'new-session'; Session = '새_회차'; Work = $workName }
        $result = Invoke-NoticeTest $arg
        Assert-NoticeEqual $result.blanks.Count 4 '빈칸 합침'
        Assert-NoticeEqual $result.previous $null '기준 날짜를 모르면 지난 회차를 고르지 않음'
        $null = Invoke-NoticeTest $arg 2 'session_exists'
        $arg.Session = '날짜를_아는_회차'
        $arg.BaseDate = $baseDate.ToString('yyyy-MM-dd')
        Set-FixtureSession -Id '미래_예정' -Date $baseDate.AddDays(30)
        $result = Invoke-NoticeTest $arg
        Assert-NoticeEqual $result.previous.id $previousId '기준 날짜 당일과 미래 예정 제외'
        Assert-NoticeEqual $result.previous.values.장소 '본관' '지난 값'
        [IO.File]::Delete((Join-Path $root "지식/공지/회차/$sessionId.json"))
        [IO.File]::Delete((Join-Path $root "지식/공지/회차/$previousId.json"))
        $arg.Session = '처음_실습'
        $fallback = Invoke-NoticeTest $arg
        Assert-NoticeEqual $fallback.previous.values.장소 '본관' '직전 회차 없으면 원본 값'
        Assert-NoticeEqual $fallback.previous.id $null '원본 회차에 별도 회차 이름 없음'
        $other.data.blanks[1].type = 'date'
        $other.data.source_values['장소'] = $originalDate.ToString('yyyy-MM-dd')
        $other.data.messages[0].fills = @()
        New-FixtureJson $other.path $other.data
        $arg.Session = '종류_충돌'
        $null = Invoke-NoticeTest $arg 2 'blank_type_conflict'
    }
    N10 = {
        $result = Get-FixtureDraft '1·2 3,4,5'
        Assert-NoticeEqual ($result.items.target_status -join ',') 'room_ready,room_ready,person,room_unregistered,room_not_allowed' '방 상태'
        Assert-NoticeEqual $result.items[2].file '03_행정_담당.txt' '파일 이름'
        $text = [IO.File]::ReadAllText((Join-Path $root "$($result.dir)/$($result.items[0].file)"))
        Assert-NoticeEqual $text.Contains((Format-NoticeDate $baseDate 'M월 d일(요일)')) $true '요일 자동'
        Assert-NoticeEqual $text.Contains('○○수련원 별관') $true '회차 장소'
        $stem = $result.dir -replace '/[^/]+$',''
        # 다음 여러 초에 이름을 미리 잡아 같은 때 여러 초안이 만들어지는 경우를 재현한다.
        foreach ($offset in 0..5) {
            $id = [datetime]::Now.AddSeconds($offset).ToString('yyyyMMdd-HHmmss')
            $null = [IO.Directory]::CreateDirectory((Join-Path $root "$stem/$id"))
        }
        Set-FixtureSession -Location ''
        $result = Get-FixtureDraft '1' 1
        Assert-NoticeEqual ($result.dir -match '-2$') $true '이미 있는 시간 폴더'
        Assert-NoticeEqual $result.items.Count 1 '번호 선택'
        Assert-NoticeFinding $result 'blank_left'
        Set-FixtureSession -Location ("별관`r`n  다음 줄".Normalize([Text.NormalizationForm]::FormD))
        $result = Get-FixtureDraft
        $text = [IO.File]::ReadAllText((Join-Path $root "$($result.dir)/$($result.items[0].file)"))
        Assert-NoticeEqual $text.Contains("별관`n  다음 줄") $true '회차 값의 여러 줄 정규화'
    }
    N11 = {
        $result = Get-FixtureDraft
        foreach ($case in @(
            @('', 'empty'), @("제어$([char]1)", 'bad_char'), @("방향$([char]0x202E)", 'bad_char'),
            @("폭 없는 문자$([char]0x200B)", 'bad_char'), @("사용자 정의$([char]0xE000)", 'bad_char'),
            @(('길' * 1501), 'too_long'), @(('길' * 2001), 'too_long'),
            @('[AI가 답변드립니다] 안내','ai_prefix'), @('{{장소}}','blank_left'),
            @('[직접 입력: 이름]','manual_left'), @('[확인 필요: 날짜]','check_needed_left'), @('2월 30일','bad_date')
        )) {
            Update-FixtureDraft $result $case[0]
            Assert-NoticeFinding (Get-FixtureCheck $result 1) $case[1]
        }
        $path = Join-Path $root "$($result.dir)/$($result.items[0].file)"
        [IO.File]::WriteAllBytes($path, [byte[]]@(255,254,0,216))
        Assert-NoticeFinding (Get-FixtureCheck $result 1) 'bad_char'
        $testDate = [datetime]::new(2027,1,8)
        Set-FixtureSession -Date $testDate
        $result = Get-FixtureDraft '1' $(if ($testDate -lt $today) { 1 } else { 0 })
        Update-FixtureDraft $result '2027년 1월 8일(토) / 1월 8일(금)~10일(토) / 12월 28일(월)'
        $checked = Get-FixtureCheck $result 1
        $wrong = @($checked.items[0].findings | Where-Object code -ceq 'weekday_mismatch')
        Assert-NoticeEqual $wrong.Count 2 '요일 오류 두 건'
        Assert-NoticeEqual ($wrong.text -join '|') '2027년 1월 8일(토)|10일(토)' '범위 뒤와 연도 추정'
        Set-FixtureSession
        $result = Get-FixtureDraft
        Update-FixtureDraft $result "$(Format-NoticeDate $previousDate 'M월 d일(요일)') / 본관"
        $checked = Get-FixtureCheck $result 1
        Assert-NoticeFinding $checked 'past_date'
        $stale = @($checked.items[0].findings | Where-Object code -ceq 'stale_value')
        Assert-NoticeEqual ($stale.text -ccontains '본관') $true '원본 장소'
        Assert-NoticeEqual ($stale.text -ccontains (Format-NoticeDate $previousDate 'M월 d일')) $true '지난 회차 날짜'
    }
    N12 = {
        # 지난 회차의 본관은 이번 장소 전체에 포함되어 있는 경우만 가려진다.
        Set-FixtureSession -Location '○○수련원 본관'
        $result = Get-FixtureDraft
        Assert-NoticeEqual ($result.items[0].findings.code -ccontains 'stale_value') $false '새 장소 안의 예전 말'
        $fixture.data.source_values['차수'] = '45'
        $fixture.data.source_values['짧음'] = '곧'
        $fixture.data.blanks += @{ name = '짧음'; type = 'text' }
        $fixture.data.messages[0].fills += @(@{ blank = '차수'; original = '45'; occurrence = 'all' }, @{ blank = '짧음'; original = '곧'; occurrence = 'all' })
        $fixture.data.messages[6].fills = @()
        $text = $fixture.text.Replace('본관 및 본관  ', '본관 및 본관 45 곧')
        New-FixtureFile $fixture.origin $text
        $fixture.data.source_sha256 = Get-NoticeTextHash $text
        New-FixtureJson $fixture.path $fixture.data
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        $result = Get-FixtureDraft '1' 1
        Update-FixtureDraft $result '새 장소는 ○○수련원 본관입니다. 번호 45에 곧 도착합니다.'
        Assert-NoticeEqual ((Get-FixtureCheck $result 0).items[0].findings.code -ccontains 'stale_value') $false '짧은 숫자와 한 글자'
    }
    N13 = {
        Set-FixtureSession -Date $today.AddDays(3)
        $fixture.data.messages[0].when = 'D-7'
        New-FixtureJson $fixture.path $fixture.data
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        $result = Get-FixtureDraft '1,3'
        Assert-NoticeFinding $result 'send_day_passed'
        Assert-NoticeFinding $result 'target_not_sendable' 3
        $privateShapes = @('010','0000','0000') -join '-'
        $privateShapes += ' help@example.com ' + ('999999','1999999' -join '-')
        Update-FixtureDraft $result "$emoji`n   ~~~~`n$privateShapes"
        $checked = Get-FixtureCheck $result 1
        Assert-NoticeFinding $checked 'changed_from_template'
        $findings = $checked.items[0].findings
        Assert-NoticeEqual @($findings | Where-Object code -ceq 'private_shape').Count 3 '세 가지 개인정보 꼴'
        Assert-NoticeEqual (($findings | Where-Object code -ceq 'private_shape').level -join ',') 'block,block,block' '개인정보 꼴 막음'
        Assert-NoticeEqual (($findings | Where-Object code -ceq 'changed_from_template').diff -ccontains "+ $emoji") $true '줄 단위 확인'
        Assert-NoticeEqual ($findings.code -ccontains 'bad_char') $false '합자 이모지'
        Assert-NoticeEqual ([IO.File]::ReadAllText((Join-Path $root $checked.report_path)).Contains('~~~~~text')) $true '울타리 확장'
        Assert-NoticeEqual ([IO.File]::ReadAllText((Join-Path $root $checked.report_path)).Contains('## 살펴볼 것 — 확인하면 됩니다')) $true '점검표 낱말'
        $change = Invoke-NoticeTest @{ Action = 'change-start'; Work = $workName; Change = '인원 변동' } 1
        Assert-NoticeFinding $change 'ai_written'
    }
    N14 = {
        $result = Get-FixtureDraft
        $old = Format-NoticeDate $previousDate 'M월 d일(요일)'
        $day = Format-NoticeDate $previousDate 'M월 d일'
        $text = "$old 본관"
        Update-FixtureDraft $result "$text [확인 필요"
        $checked = Get-FixtureCheck $result 1 @("1=$old", "1=$day", '1=본관', '1=[확인 필요')
        Assert-NoticeEqual @($checked.items[0].findings | Where-Object kept).Count 4 '허용된 Keep만 유지'
        Assert-NoticeFinding $checked 'check_needed_left'
        $checked = Get-FixtureCheck $result 1
        Assert-NoticeEqual $checked.items[0].keeps.Count 3 '다음 점검에 남음'
        Update-FixtureDraft $result $text
        $checked = Get-FixtureCheck $result 1
        Assert-NoticeEqual $checked.items[0].keeps.Count 0 '글 바뀌면 사라짐'
    }
    N15 = {
        $arg = @{ Action = 'targets'; Work = $workName }
        $result = Invoke-NoticeTest $arg
        Assert-NoticeEqual ($result.changes -join ',') '분반 변동,인원 변동' '변경 목록'
        Assert-NoticeEqual $result.targets[0].include '바뀐 조' '칸 차례 바뀜'
        Assert-NoticeEqual $result.targets[-1].type 'unknown' '빈 종류'
        $arg.Change = '인원 변동'
        Assert-NoticeEqual ((Invoke-NoticeTest $arg).targets.name -join ',') '강사방,미등록 방' '변경별 차례'
        $local = $chainText.Replace('| 종류 | 알릴 곳 |','| 분류 | 받는 곳 |')
        New-FixtureFile '내설정/연쇄순서.md' $local
        Assert-NoticeEqual (Invoke-NoticeTest $arg).source '기관설정/연쇄순서.md' '기관 파일 먼저'
        [IO.File]::Delete((Join-Path $root '기관설정/연쇄순서.md'))
        Assert-NoticeEqual (Invoke-NoticeTest $arg).targets[0].type 'unknown' '옛 제목과 종류 없음'
        New-FixtureFile '내설정/연쇄순서.md' ($local.Replace('강사방, 미등록 방','강사방, 없는 곳'))
        $null = Invoke-NoticeTest $arg 2 'target_unknown'
        $null = Invoke-NoticeTest @{ Action = 'targets'; Work = '다른 업무' } 2 'work_missing'
        New-FixtureFile '내설정/연쇄순서.md' ($local -replace '## 변경 종류별 알릴 곳','## 그 밖의 표')
        $null = Invoke-NoticeTest $arg 2 'table_missing'
        [IO.File]::Delete((Join-Path $root '내설정/연쇄순서.md'))
        $null = Invoke-NoticeTest $arg 2 'chain_missing'
    }
    ActiveChainTables = {
        $path = '기관설정/연쇄순서.md'
        $args = @{ Action = 'targets'; Work = $workName; Change = '분반 변동' }
        $backtick = [string][char]96
        $examples = @(
            "<!--`n$($chainText)`n-->",
            "<!-- 앞 설명 --><!--`n$chainText`n-->",
            "<!--`n앞 설명`n--> <!-- 다음 주석`n$chainText`n-->",
            "<!-- 닫힘 --> <!-- 닫힘 --> <!-- 예시`n$chainText`n-->",
            "<pre><code>`n$chainText`n</code></pre>",
            ("<PRE title='</pre> >'>`n$chainText`n</PRE>"),
            "<script type='text/plain'>`n$chainText`n</SCRIPT>",
            "<style>`n$chainText`n</style>",
            "<textarea rows=10>`n$chainText`n</textarea>",
            "<code>`n$chainText`n</code>",
            "<div hidden>`n`n$chainText`n</div>",
            "<samp>`n$chainText`n</samp>",
            "<table>`n$chainText`n</table>",
            "<custom-example>`n`n$chainText`n</custom-example>",
            "<pre>첫 예시</pre><!-- 두 번째 예시`n$chainText`n-->",
            "<![CDATA[`n$chainText`n]]>",
            (($chainText -split '\r?\n' | ForEach-Object { "<!-- $_ -->" }) -join "`n"),
            (($chainText -split '\r?\n' | ForEach-Object { "    $_" }) -join "`n"),
            (($chainText -split '\r?\n' | ForEach-Object { "`t$_" }) -join "`n"),
            (($chainText -split '\r?\n' | ForEach-Object { "> $_" }) -join "`n"),
            (@(('   ' + ($backtick * 4) + 'markdown'), ($backtick * 3), $chainText, ($backtick * 5)) -join "`n"),
            (@('~~~markdown', '<!--', '~~~~ 글', $chainText, '~~~~') -join "`n"),
            ("<!--`n--> " + ($chainText -replace '\r?\n', "`n    ")),
            $chainText.Replace('## 업무:', '#<!-- 합성 --># 업무:')
        )
        for ($i = 0; $i -lt $examples.Count; $i++) {
            $script:testName = "ActiveChainTables $i"
            $example = $examples[$i]
            New-FixtureFile $path $example
            $null = Invoke-NoticeTest $args 2 'work_missing'
            New-FixtureFile $path ($example + "`n`n" + $chainText.Replace('조장방 | 바뀌면', '조장방<!-- 합성 | 보이지 않는 칸 --> | 바뀌면'))
            Assert-NoticeEqual ((Invoke-NoticeTest $args).targets.name -join ',') '조장방,행정 담당' '예시 뒤 실제 본문 표의 역할과 순서'
        }
        foreach ($rawBlock in @('<div>예시</div>', '<table></table>', '<hr>')) {
            New-FixtureFile $path ($rawBlock + "`n" + $chainText)
            $null = Invoke-NoticeTest $args 2 'work_missing'
            New-FixtureFile $path ($rawBlock + "`n`n" + $chainText)
            Assert-NoticeEqual ((Invoke-NoticeTest $args).targets.name -join ',') '조장방,행정 담당' '빈 줄로 분리한 실제 표'
        }
        New-FixtureFile $path "<div hidden>`n<!-- </div> -->`n`n$chainText`n</div>"
        $null = Invoke-NoticeTest $args 2 'work_missing'
        foreach ($example in @('<div><p>예시</p></div>', '<samp>예시</samp>', "<div>첫 예시</div>`n<div>둘째 예시</div>", "<div>예시</div>`n<!-- 주석 -->", "<div><!-- 예시`n</div> -->`n</div>")) {
            New-FixtureFile $path ($example + "`n`n" + $chainText)
            Assert-NoticeEqual ((Invoke-NoticeTest $args).targets.name -join ',') '조장방,행정 담당' '유효한 예시 뒤 실제 표'
        }
        foreach ($prefix in @(
            '<div>첫 예시</div><div hidden>',
            '<div hidden>\<div>예시</div>',
            '<div>첫 예시</div>\<div hidden>',
            '<div>첫 예시</div> `<div hidden>`',
            '<!-- 예시 --> \<div hidden>'
        )) {
            New-FixtureFile $path ($prefix + "`n`n" + $chainText + "`n</div>")
            $null = Invoke-NoticeTest $args 2 'work_missing'
        }
        $body = $chainText -replace '(?m)^## 업무:.*\n', ''
        $changes = [regex]::Match($chainText, '(?s)## 변경 종류별 알릴 곳.*').Value
        Assert-NoticeEqual ($changes.Length -gt 0) $true '시험 자료의 변경 표'
        foreach ($hidden in @(
            "<!-- 앞 설명 --> <!-- 예시`n$changes`n-->",
            "<!--`n앞 설명`n--> <!-- 예시`n$changes`n-->",
            "<pre><code>`n$changes`n</code></pre>"
        )) {
            New-FixtureFile $path ($chainText.Replace($changes, $hidden))
            $null = Invoke-NoticeTest $args 2 'table_missing'
        }
        $real = $chainText.Replace('조장방 | 바뀌면', '조장방<!-- 첫 주석 --><!-- 둘째 주석 --> | 바뀌면')
        $real = $real.Replace('바뀐 조', ('바뀐 조 <em><code>표기</code></em> ' + $backtick + '<pre> <!--' + $backtick))
        New-FixtureFile $path $real
        $parsed = Invoke-NoticeTest $args
        Assert-NoticeEqual ($parsed.targets.name -join ',') '조장방,행정 담당' '인라인 주석과 코드 표기는 실제 표를 숨기지 않음'
        Assert-NoticeEqual $parsed.targets[0].include ('바뀐 조 <em><code>표기</code></em> ' + $backtick + '<pre> <!--' + $backtick) '인라인에 적은 글 보존'

        New-FixtureFile $path ("## 업무: $workName`n<pre>`n$body`n</pre>")
        $null = Invoke-NoticeTest $args 2 'table_missing'
        New-FixtureFile $path ("<textarea rows=`n'5'>`n$chainText`n</textarea>`n$chainText")
        $null = Invoke-NoticeTest $args 2 'work_missing'
        New-FixtureFile $path ("<pre>`n<!--`n</pre>`n$chainText`n-->`n</pre>")
        $null = Invoke-NoticeTest $args 2 'work_missing'
        New-FixtureFile $path ("<script>`n<!-- <script>`n</script>`n$chainText`n</script>")
        $null = Invoke-NoticeTest $args 2 'work_missing'
        New-FixtureFile $path ("## 업무: $workName" + "`n~~~text`n" + $body)
        $null = Invoke-NoticeTest $args 2 'table_missing'
        New-FixtureFile $path ($chainText.Replace('| 일정 | 방 | 강사방 | 바뀌면 | 상담 내용 |', '<!-- | 예시 | 방 | 가짜 방 | 예시 | 예시 | -->'))
        Assert-NoticeEqual ((Invoke-NoticeTest @{ Action = 'targets'; Work = $workName } 2 'target_unknown').ok) $false '주석 속 표 행은 근거가 되지 않음'
    }
    RevisionBasis = {
        $draft = Get-FixtureDraft
        $sessionFile = Join-Path $root "지식/공지/회차/$sessionId.json"
        $oldSessionHash = (Get-FileHash -LiteralPath $sessionFile).Hash
        $oldManifest = Join-Path $root "$($draft.dir)/초안묶음.json"
        $oldManifestHash = (Get-FileHash -LiteralPath $oldManifest).Hash
        $oldBody = Join-Path $root "$($draft.dir)/$($draft.items[0].file)"
        $oldBodyHash = (Get-FileHash -LiteralPath $oldBody).Hash
        $newDate = $baseDate.AddDays(8)
        $edits = '결과/공지/수정_값.json'
        New-FixtureJson $edits @{ values = @{ 시작날짜 = $newDate.ToString('yyyy-MM-dd'); 장소 = '○○수련원 새 강당' } }
        $revised = Invoke-NoticeTest @{ Action = 'revise'; Dir = $draft.dir; Edits = $edits }
        Assert-NoticeEqual ($revised.dir -cne $draft.dir) $true '기준값을 고친 별도 후보'
        $newManifest = Join-Path $root "$($revised.dir)/초안묶음.json"
        $manifest = Read-NoticeJson $newManifest
        Assert-NoticeEqual $manifest.session $sessionId '회차 id 유지'
        Assert-NoticeEqual $manifest.session_overrides.장소 '○○수련원 새 강당' '새 후보의 독립 기준값'
        $newBody = Join-Path $root "$($revised.dir)/$($draft.items[0].file)"
        Assert-NoticeEqual ((Read-NoticeText $newBody).Contains((Format-NoticeDate $newDate 'M월 d일(요일)'))) $true '새 날짜와 요일로 다시 펼침'
        Assert-NoticeEqual ((Read-NoticeText $newBody).Contains('○○수련원 새 강당')) $true '새 장소로 다시 펼침'
        Assert-NoticeEqual ((Get-FileHash -LiteralPath $newBody).Hash -cne $oldBodyHash) $true '기준 변경으로 달라진 본문 지문'
        Assert-NoticeEqual ((Get-FileHash -LiteralPath $newManifest).Hash -cne $oldManifestHash) $true '기준 변경으로 달라진 묶음 지문'
        Assert-NoticeEqual (Get-FileHash -LiteralPath $oldBody).Hash $oldBodyHash '이전 본문 그대로'
        Assert-NoticeEqual (Get-FileHash -LiteralPath $oldManifest).Hash $oldManifestHash '이전 후보 지문 그대로'
        Assert-NoticeEqual (Get-FileHash -LiteralPath $sessionFile).Hash $oldSessionHash '회차 기준 파일 그대로'
        Assert-NoticeEqual (Invoke-NoticeTest @{ Action = 'review-list'; Dir = $draft.dir } 1).list_error 'draft_superseded' '기준값을 고치면 예전 후보 검토 불가'
        $review = Invoke-NoticeTest @{ Action = 'review-list'; Dir = $revised.dir; Items = '1' }
        $listFile = Join-Path $root $review.list_path
        $listData = Read-NoticeJson $listFile
        Assert-NoticeEqual $listData.draft_manifest_sha256 (Get-FileHash -LiteralPath $newManifest).Hash.ToLowerInvariant() '새 회차 기준은 새 묶음 지문에 고정'
        Assert-NoticeEqual ($listData.basis_files | Where-Object path -CEQ "지식/공지/회차/$sessionId.json").sha256 $oldSessionHash.ToLowerInvariant() '현재 회차 파일도 여전히 대조'
        New-FixtureJson $edits @{ values = @{ 시작날짜 = '잘못된 날짜' } }
        $null = Invoke-NoticeTest @{ Action = 'revise'; Dir = $revised.dir; Edits = $edits } 2 'edits_invalid'
        $null = Invoke-NoticeTest @{ Action = 'review-list'; Dir = $revised.dir; Items = '1' }

        Set-FixtureSession -Location '외부에서 바꾼 기준'
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'check'; Dir = $revised.dir } 1) 'draft_basis_changed'
        $refreshed = Invoke-NoticeTest @{ Action = 'revise'; Dir = $revised.dir; RefreshBasis = $true }
        $refreshedBody = Join-Path $root "$($refreshed.dir)/$($draft.items[0].file)"
        Assert-NoticeEqual ((Read-NoticeText $refreshedBody).Contains('○○수련원 새 강당')) $true '현재 기준을 읽으면서 의도한 별도 값 유지'
        Assert-NoticeEqual ((Get-FileHash -LiteralPath $newManifest).Hash.ToLowerInvariant()) $listData.draft_manifest_sha256 '다시 생성해도 앞 후보 보존'
    }
    ConfirmedSessionBasis = {
        $privacy = '기관설정/개인정보_규칙.md'
        New-FixtureFile $privacy '합성 공지 읽기 허용'
        $privacyHash = (Get-FileHash -LiteralPath (Join-Path $root $privacy)).Hash.ToLowerInvariant()
        New-FixtureJson '기관설정/카톡/방목록.json' @{ notice_send_enabled = $false; rooms = $settings.rooms }

        $draft = Get-FixtureDraft
        $sessionPath = Join-Path $root "지식/공지/회차/$sessionId.json"
        $bodyPath = Join-Path $root "$($draft.dir)/$($draft.items[0].file)"
        $originalHash = (Get-FileHash -LiteralPath (Join-Path $root $fixture.origin)).Hash
        $sessionHash = (Get-FileHash -LiteralPath $sessionPath).Hash
        $bodyHash = (Get-FileHash -LiteralPath $bodyPath).Hash
        $reviewArgs = @{ Action = 'review-content'; Dir = $draft.dir; PrivacySha256 = $privacyHash }
        $first = Invoke-NoticeTest $reviewArgs
        Assert-NoticeEqual $first.session_values.장소 '○○수련원 별관' '첫 회차 값'
        Assert-NoticeEqual $first.items[0].target_status 'room_not_allowed' '발송 비활성'
        Assert-NoticeEqual $first.list_path $null '내용 검토는 발송 목록 없음'
        $approve = @{ Action = 'confirm'; Dir = $draft.dir; PrivacySha256 = $privacyHash; ReviewSha256 = $first.review_sha256 }
        $firstConfirmed = Invoke-NoticeTest $approve
        Assert-NoticeEqual $firstConfirmed.result 'content_confirmed' '스위치가 꺼져도 내용 확정'
        $null = Invoke-NoticeTest $approve 2 'content_review_changed'

        $date = $baseDate.AddDays(8)
        $edits = '결과/공지/수정_확정.json'
        New-FixtureJson $edits @{ values = @{ 시작날짜 = $date.ToString('yyyy-MM-dd'); 장소 = '새 강당'; 차수 = '4차' } }
        $revised = Invoke-NoticeTest @{ Action = 'revise'; Dir = $draft.dir; Edits = $edits }
        $reviewArgs.Dir = $revised.dir
        $review = Invoke-NoticeTest $reviewArgs
        Assert-NoticeEqual ($review.items[0].text.Contains('새 강당')) $true '수정한 전체 글 검토'
        Assert-NoticeEqual $review.session_values.차수 '4차' '전문에 없는 회차 값도 확인'
        $approve.Dir = $revised.dir
        $approve.ReviewSha256 = $review.review_sha256
        $confirmed = Invoke-NoticeTest $approve
        $confirmedPath = Join-Path $root $confirmed.confirmed_path
        $history = Read-NoticeJson $confirmedPath
        Assert-NoticeEqual $history.revisions.Count 2 '앞 확정도 보존'
        Assert-NoticeEqual $history.revisions[0].values.장소 '○○수련원 별관' '이전 확정 내용 보존'
        Assert-NoticeEqual $history.revisions[1].values.시작날짜 $date.ToString('yyyy-MM-dd') '수정한 날짜 확정'
        Assert-NoticeEqual (Get-FileHash -LiteralPath $sessionPath).Hash $sessionHash '최초 회차 JSON 불변'
        Assert-NoticeEqual (Get-FileHash -LiteralPath $bodyPath).Hash $bodyHash '최초 초안 불변'
        Assert-NoticeEqual (Get-FileHash -LiteralPath (Join-Path $root $fixture.origin)).Hash $originalHash '등록한 원본 불변'

        $newDraft = Get-FixtureDraft
        $reviewArgs.Dir = $newDraft.dir
        $newReview = Invoke-NoticeTest $reviewArgs
        Assert-NoticeEqual $newReview.session_values.장소 '새 강당' '같은 회차 일반 draft는 확정 장소 사용'
        Assert-NoticeEqual $newReview.session_values.차수 '4차' '같은 회차 일반 draft는 확정 차수 사용'
        Assert-NoticeEqual ($newReview.items[0].text.Contains((Format-NoticeDate $date 'M월 d일(요일)'))) $true '확정 날짜 펼침'
        New-FixtureJson $edits @{ values = @{ 장소 = '미확정 장소'; 차수 = '5차' } }
        $pending = Invoke-NoticeTest @{ Action = 'revise'; Dir = $newDraft.dir; Edits = $edits }
        $reviewArgs.Dir = $pending.dir
        $replacedApproval = @{ Action = 'confirm'; Dir = $newDraft.dir; PrivacySha256 = $privacyHash; ReviewSha256 = $newReview.review_sha256 }
        $null = Invoke-NoticeTest $replacedApproval 2 'draft_superseded'
        $review = Invoke-NoticeTest $reviewArgs
        Assert-NoticeEqual $review.session_values.장소 '미확정 장소' '후보에만 수정 반영'
        $later = @{ Action = 'new-session'; Session = '다음_회차'; Work = $workName; BaseDate = $date.AddDays(1).ToString('yyyy-MM-dd') }
        $next = Invoke-NoticeTest $later
        Assert-NoticeEqual $next.previous.values.장소 '새 강당' '새 미확정 후보 제외'
        Assert-NoticeEqual $next.previous.values.시작날짜 $date.ToString('yyyy-MM-dd') '지난 회차 확정 날짜'
        Assert-NoticeEqual $next.previous.values.차수 '4차' '지난 회차 확정 차수'

        $approve.Dir = $pending.dir
        $approve.ReviewSha256 = $review.review_sha256
        $cancel = $approve.Clone()
        $cancel.Action = 'cancel-review'
        Assert-NoticeEqual (Invoke-NoticeTest $cancel).result 'content_cancelled' '후보 검토 명시 폐기'
        $null = Invoke-NoticeTest $approve 2 'content_review_changed'
        $later.Session = '그다음_회차'
        Assert-NoticeEqual (Invoke-NoticeTest $later).previous.values.장소 '새 강당' '취소 후보 제외'
        Assert-NoticeEqual (Read-NoticeJson $confirmedPath).revisions.Count 2 '취소 뒤 이전 확정 유지'
        Assert-NoticeEqual ([IO.File]::Exists((Join-Path $root '.상태/kakao-intake/sent.jsonl'))) $false '내용 확정과 취소는 발신 기록을 만들지 않음'
    }
    RevisionChangeDraft = {
        $args = @{ Action = 'change-start'; Work = $workName; Change = '분반 변동'; Session = $sessionId }
        $draft = Invoke-NoticeTest $args 1
        $path = '결과/공지/수정_변동.json'
        New-FixtureJson $path @{ texts = @{ '2' = '새 담당자에게 별도 안내합니다.' } }
        $filled = Invoke-NoticeTest @{ Action = 'revise'; Dir = $draft.dir; Edits = $path }
        Assert-NoticeEqual (Read-NoticeText (Join-Path $root "$($draft.dir)/$($draft.items[1].file)")).Trim() '' '변동 알림의 빈 초안 보존'
        Assert-NoticeEqual (Read-NoticeText (Join-Path $root "$($filled.dir)/$($filled.items[1].file)")).Trim() '새 담당자에게 별도 안내합니다.' '새 변동 후보만 내용 채움'
        New-FixtureFile '기관설정/개인정보_규칙.md' '합성 변동 알림 허용'
        $privacyHash = (Get-FileHash -LiteralPath (Join-Path $root '기관설정/개인정보_규칙.md')).Hash.ToLowerInvariant()
        $reviewArgs = @{ Action = 'review-content'; Dir = $filled.dir; PrivacySha256 = $privacyHash }
        $review = Invoke-NoticeTest $reviewArgs
        $confirmed = Invoke-NoticeTest @{ Action = 'confirm'; Dir = $filled.dir; PrivacySha256 = $privacyHash; ReviewSha256 = $review.review_sha256 }
        Assert-NoticeEqual $confirmed.result 'content_confirmed' '변동 알림 내용 확정'
        Assert-NoticeEqual ($confirmed.confirmed_path.StartsWith("$($filled.dir)/내용확정_")) $true '변동 후보에 확정 기록'
        Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '지식/공지/회차확정'))) $false '변동만 확정하면 회차 기준은 생기지 않음'

        New-FixtureJson $path @{ texts = @{ '1' = '[직접 입력: 이름]' } }
        $redacted = Invoke-NoticeTest @{ Action = 'revise'; Dir = $filled.dir; Edits = $path } 1
        Assert-NoticeFinding $redacted 'manual_left' 1
        $reviewArgs.Dir = $redacted.dir
        $blocked = Invoke-NoticeTest $reviewArgs 1
        Assert-NoticeEqual $blocked.content_blocked $true '내용 자체의 막음은 확정 불가'
        Assert-NoticeEqual $blocked.review_sha256 $null '막힌 내용에 승인 지문을 발급하지 않음'
        Assert-NoticeEqual (Invoke-NoticeTest @{ Action = 'review-list'; Dir = $redacted.dir } 1).list_error 'item_blocked' '가린 후보의 자동 발신 차단'
        Assert-NoticeEqual (Invoke-NoticeTest @{ Action = 'review-list'; Dir = $filled.dir } 1).list_error 'draft_superseded' '가리기 전 변동 후보의 재검토 차단'

        $changeTable = [regex]::Match($chainText, '(?s)## 변경 종류별 알릴 곳.*').Value
        New-FixtureFile '기관설정/연쇄순서.md' ($chainText.Replace($changeTable, "<!-- 앞 설명 --><!-- 예시`n$changeTable`n-->"))
        $null = Invoke-NoticeTest $args 2 'table_missing'
        $old = Invoke-NoticeTest @{ Action = 'check'; Dir = $filled.dir } 1
        Assert-NoticeFinding $old 'draft_basis_changed' 1
    }
    N16 = {
        New-FixtureJson '지식/공지/시험_변경.json' @{ values = @{ 차수 = '4차' } }
        $result = Invoke-NoticeTest @{ Action = 'change-start'; Work = $workName; Change = '분반 변동'; Session = $sessionId; Values = '지식/공지/시험_변경.json' } 1
        Assert-NoticeEqual $result.items.Count 2 '두 알릴 곳'
        Assert-NoticeEqual $result.items[1].target_type 'person' '사람 대상'
        Assert-NoticeFinding $result 'empty' 2
        Assert-NoticeEqual ([IO.File]::ReadAllText((Join-Path $root "$($result.dir)/$($result.items[0].file)"))) "4차가 바뀌었습니다.`n" '변경 값 우선'
        New-FixtureJson '지식/공지/시험_변경.json' @{ values = @{ 차수 = '4차'; 시작날짜 = $today.AddYears(2).ToString('yyyy-MM-dd') } }
        $result = Invoke-NoticeTest @{ Action = 'change-start'; Work = $workName; Change = '분반 변동'; Values = '지식/공지/시험_변경.json' } 1
        Update-FixtureDraft $result (Format-NoticeDate $today.AddDays(7) 'M월 d일(요일)')
        $checked = Get-FixtureCheck $result 1
        Assert-NoticeEqual ($checked.items[0].findings.code -ccontains 'weekday_mismatch') $false '회차 없는 변동은 오늘 기준'
    }
    N34 = {
        $work = '가상 별빛 워크숍'
        $person = '가상 인쇄 담당 하늘모형'
        $room = '가상 조장방'
        $chainPath = '기관설정/연쇄순서.md'
        $chain = @"
## 업무: $work

## 알릴 곳

| 알릴 곳 | 종류 | 언제 | 넣을 내용 | 넣지 않을 것 |
|---|---|---|---|---|
| $person | 사람 | 확정 때 | 인쇄할 자리표 | 개인정보 |
| $room | 방 | 요청 때 | 조별 위치 | 개인정보 |

## 변경 종류별 알릴 곳

| 변경 | 알릴 곳(차례대로) |
|---|---|
| 인원 변동 | $room, $person |
| 조 배정 확정 ||
| 자리표 확정 | $person |
| 자리표 조장방 안내 | $room |
"@
        Write-Output '빈 수신 셀과 별도 자리표 초안 합성 시험'
        New-FixtureFile $chainPath $chain
        $roomPath = '기관설정/카톡/방목록.json'
        New-FixtureJson $roomPath @{
            notice_send_enabled = $false
            rooms = @(@{ name = '가상 조장 연습방'; members = 4; adapter = 'fake'; notice = $false; notice_name = $room })
        }
        $roomHash = (Get-FileHash -LiteralPath (Join-Path $root $roomPath)).Hash
        $arg = @{ Action = 'targets'; Work = $work }
        $overview = Invoke-NoticeTest $arg
        Assert-NoticeEqual ($overview.changes -join ',') '인원 변동,조 배정 확정,자리표 확정,자리표 조장방 안내' '빈 행도 변경 목록에 등록'
        $arg.Change = '조배정 확정'
        $null = Invoke-NoticeTest $arg 2 'change_missing'
        $arg.Change = '조 배정 확정'
        $whitespaceChain = $chain.Replace('| 조 배정 확정 ||', "| 조 배정 확정 |`t $([char]0x3000) |")
        foreach ($table in @($chain, $whitespaceChain)) {
            New-FixtureFile $chainPath $table
            $none = Invoke-NoticeTest $arg
            Assert-NoticeEqual $none.change '조 배정 확정' '빈 행 정확 이름 조회'
            Assert-NoticeEqual ($none.targets -is [array]) $true '조회 결과의 실제 배열 형식'
            Assert-NoticeEqual $none.targets.Count 0 '조회 수신처 0곳'
            Assert-NoticeEqual $none.message '이 변경은 알릴 곳이 없습니다.' '조회 안내'
            $none = Invoke-NoticeTest @{ Action = 'change-start'; Work = $work; Change = $arg.Change }
            Assert-NoticeEqual $none.result 'no_targets' '알릴 곳 없는 요청의 성공 결과'
            Assert-NoticeEqual $none.message '이 변경은 알릴 곳이 없습니다.' '초안 없이 끝난 이유'
            Assert-NoticeEqual $none.change $arg.Change '요청한 변경을 반환'
            Assert-NoticeEqual ($none.targets -is [array]) $true '요청 결과의 실제 배열 형식'
            Assert-NoticeEqual $none.targets.Count 0 '요청 수신처 0곳'
            Assert-NoticeEqual $none.dir $null '초안 폴더 응답 없음'
            Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '결과'))) $false '초안·발송 목록·영수증 폴더 없음'
            Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '.상태/notice'))) $false '공지 상태 생성 없음'
        }

        $chainHash = (Get-FileHash -LiteralPath (Join-Path $root $chainPath)).Hash
        $arg.Change = '인원 변동'
        Assert-NoticeEqual ((Invoke-NoticeTest $arg).targets.name -join ',') "$room,$person" '정상 복수 수신처 그대로'
        $multiple = Invoke-NoticeTest @{ Action = 'change-start'; Work = $work; Change = $arg.Change } 1
        Assert-NoticeEqual ($multiple.items.target -join ',') "$room,$person" '정상 복수 초안과 순서 그대로'
        $draftCount = 1
        $edits = '결과/공지/가상_변동_문구.json'
        $changes = @(
            @{ name = '자리표 확정'; target = $person; type = 'person'; status = 'person'; body = '가상 자리표가 확정됐습니다. 인쇄용 자리표를 확인해 주세요.' }
            @{ name = '자리표 조장방 안내'; target = $room; type = 'room'; status = 'room_not_allowed'; body = '가상 조장님께 안내드립니다. 새 자리표에서 맡은 조의 위치를 확인해 주세요.' }
        )
        foreach ($change in $changes) {
            $arg.Change = $change.name
            $route = (Invoke-NoticeTest $arg).targets
            Assert-NoticeEqual $route.Count 1 '요청별 수신처 한 곳'
            Assert-NoticeEqual $route[0].name $change.target '요청별 수신처'
            Assert-NoticeEqual $route[0].target_status $change.status '사람 직접 전달 및 방 발송 꺼짐'
            $draft = Invoke-NoticeTest @{ Action = 'change-start'; Work = $work; Change = $change.name } 1
            Assert-NoticeFinding $draft 'empty'
            $draftPath = Join-Path $root $draft.dir
            $draftFile = Join-Path $draftPath $draft.items[0].file
            $priorHash = (Get-FileHash -LiteralPath $draftFile).Hash
            New-FixtureJson $edits @{ texts = @{ '1' = $change.body } }
            $revised = Invoke-NoticeTest @{ Action = 'revise'; Dir = $draft.dir; Edits = $edits }
            $draftCount += 2
            $revisedPath = Join-Path $root $revised.dir
            Assert-NoticeEqual @([IO.Directory]::GetFiles($draftPath, '*.txt')).Count 1 '첫 후보의 초안 파일 한 개'
            Assert-NoticeEqual @([IO.Directory]::GetFiles($revisedPath, '*.txt')).Count 1 '새 후보의 초안 파일 한 개'
            Assert-NoticeEqual $revised.items.Count 1 '새 후보의 항목 한 개'
            Assert-NoticeEqual $revised.items[0].target $change.target '별도 요청에 해당하는 초안만 생성'
            Assert-NoticeEqual $revised.items[0].target_type $change.type '초안 대상 종류'
            Assert-NoticeEqual $revised.items[0].target_status $change.status '발송 가능 상태 아님'
            Assert-NoticeEqual (Read-NoticeText (Join-Path $revisedPath $revised.items[0].file)) ($change.body + "`n") '완성 초안 전체'
            Assert-NoticeEqual (Read-NoticeText $draftFile).Trim() '' '첫 후보는 빈 초안'
            Assert-NoticeEqual (Get-FileHash -LiteralPath $draftFile).Hash $priorHash '첫 후보 보존'
            Assert-NoticeEqual @([IO.Directory]::GetDirectories((Join-Path $root '결과/공지/변동'))).Count $draftCount '명시 요청한 후보만 추가'
        }
        Assert-NoticeEqual (Get-FileHash -LiteralPath (Join-Path $root $chainPath)).Hash $chainHash '합성 연쇄순서 원본 보존'
        Assert-NoticeEqual (Get-FileHash -LiteralPath (Join-Path $root $roomPath)).Hash $roomHash '합성 방 목록 원본 보존'
        $sendState = Join-Path $root '.상태/kakao-intake'
        Assert-NoticeEqual (@(Get-ChildItem -LiteralPath $sendState -Force -Name) -join ',') 'lock' '발신 상태에 잠금만 있음'
        Assert-NoticeEqual @(Get-ChildItem -LiteralPath (Join-Path $root '결과') -Recurse -File -Force |
            Where-Object { $_.Name -match '^(보내기목록|보낸결과|직접보냄|.*영수증)' }).Count 0 '발송 목록과 영수증 없음'
        Assert-NoticeEqual (Invoke-NoticeTest @{ Action = 'history' }).rows.Count 0 '발신 기록 없음'

        New-FixtureFile $chainPath ($whitespaceChain.Replace("| 자리표 조장방 안내 | $room |", '| 자리표 조장방 안내 ||'))
        $stale = Get-FixtureCheck $revised 1
        Assert-NoticeFinding $stale 'draft_basis_changed'
        $null = Invoke-NoticeTest @{ Action = 'revise'; Dir = $revised.dir; RefreshBasis = $true } 2 'draft_basis_changed'
        Assert-NoticeEqual @([IO.Directory]::GetDirectories((Join-Path $root '결과/공지/변동'))).Count $draftCount '수신처가 없어진 앞 후보에서 새 후보 생성 금지'
    }
    N35 = {
        $chainPath = '기관설정/연쇄순서.md'
        $arg = @{ Action = 'targets'; Work = $workName; Change = '분반 변동' }
        $row = '| 강사방, 미등록 방 | 인원 변동 |'
        foreach ($invalid in @('등록되지 않은 곳','강사방,,미등록 방',',','강사방 →','→ 강사방')) {
            New-FixtureFile $chainPath ($chainText.Replace($row, "| $invalid | 인원 변동 |"))
            $null = Invoke-NoticeTest $arg 2 'target_unknown'
        }
        foreach ($invalid in @('| 강사방, 강사방 | 인원 변동 |','| 강사방 | 분반 변동 |','| 강사방 | |','| 강사방 | 인원 변동 | 덧칸 |')) {
            New-FixtureFile $chainPath ($chainText.Replace($row, $invalid))
            $null = Invoke-NoticeTest $arg 2 'table_invalid'
        }
        New-FixtureFile $chainPath ($chainText.Replace('| 시간 | 방 | 꺼진 방 | 바뀌면 | 연락처 |', '| 시간 | 방 | 조장방 | 바뀌면 | 연락처 |'))
        $null = Invoke-NoticeTest $arg 2 'table_invalid'
    }
    N36 = {
        $chainPath = '기관설정/연쇄순서.md'
        $changeHeading = '## 변경 종류별 알릴 곳'
        $header = '| 알릴 곳(차례대로) | 변경 |'
        $row = '| 조장방 → 행정 담당 | 분반 변동 |'
        $blankRow = '| | 분반 변동 |'
        $blankChain = $chainText.Replace($row, $blankRow)
        $secondTable = "### 변경 종류별 알릴 곳`n$header`n|---|---|`n$row"
        $threeColumnTable = "$changeHeading`n{0}`n|---|---|---|`n| 조장방 | | 분반 변동 |"
        $roles = $chainText.Substring(0, $chainText.IndexOf($changeHeading, [StringComparison]::Ordinal))
        $duplicateTable = $blankChain + "`n`n$secondTable"
        $invalidChains = [ordered]@{
            '중복 변경 표 제목' = $duplicateTable
            '중복 받는 곳 표 제목' = "$blankChain`n`n## 알릴 곳"
            '중복 수신 열' = $roles + ($threeColumnTable -f '| 알릴 곳(차례대로) | 알릴 곳(차례대로) | 변경 |')
            '같은 뜻의 두 수신 열' = $roles + ($threeColumnTable -f '| 알릴 곳 | 알릴 곳(차례대로) | 변경 |')
            '칸이 더 붙은 중복 변경 행' = $blankChain + "`n| 조장방 | 분반 변동 | 추가 칸 |"
        }
        foreach ($case in $invalidChains.Keys) {
            New-FixtureFile $chainPath $invalidChains[$case]
            foreach ($action in @('targets','change-start')) {
                $result = Invoke-NoticeTest @{ Action = $action; Work = $workName; Change = '분반 변동' } 2 'table_invalid'
                Assert-NoticeEqual ($result.result -ceq 'no_targets') $false "$case 빈 수신 성공을 반환하지 않음"
            }
            Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '결과'))) $false "$case 초안 및 발신 결과 없음"
            Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '.상태/notice'))) $false "$case 공지 상태 없음"
        }
        New-FixtureFile $chainPath ($blankChain.Replace($header, '| 알릴 곳 | 변경 |') + "`n`n## 업무: 별도 가상 업무`n$secondTable")
        $result = Invoke-NoticeTest @{ Action = 'change-start'; Work = $workName; Change = '분반 변동' }
        Assert-NoticeEqual $result.result 'no_targets' '다른 업무의 제목과 구식 수신 열은 정상 빈 행에 영향 없음'

        New-FixtureFile $chainPath $chainText
        $draft = Invoke-NoticeTest @{ Action = 'change-start'; Work = $workName; Change = '분반 변동' } 1
        Update-FixtureDraft $draft '가상 조 안내가 바뀌었습니다.'
        Update-FixtureDraft $draft '가상 기록을 갱신해 주세요.' 2
        $null = Get-FixtureCheck $draft 0
        New-FixtureFile $chainPath $duplicateTable
        Assert-NoticeFinding (Get-FixtureCheck $draft 1) 'draft_basis_changed'
        $null = Invoke-NoticeTest @{ Action = 'make-list'; Dir = $draft.dir; Items = '1' } 2 'item_blocked'
        $null = Invoke-NoticeTest @{ Action = 'revise'; Dir = $draft.dir; RefreshBasis = $true } 2 'table_invalid'
        Assert-NoticeEqual @([IO.Directory]::GetDirectories((Join-Path $root '결과/공지/변동'))).Count 1 '잘못된 표로 새 후보가 생기지 않음'
    }
    N37 = {
        $chainPath = '기관설정/연쇄순서.md'
        $workHeading = "## 업무: $workName"
        $changeHeading = '## 변경 종류별 알릴 곳'
        $variedWork = "   ##`t업무: $workName `t####`t"
        $variedChange = "  ###`t변경 종류별 알릴 곳 `t##`t"
        $blankChain = $chainText.Replace('| 조장방 → 행정 담당 | 분반 변동 |', '| | 분반 변동 |')
        $secondTable = [regex]::Match($chainText, '(?s)## 변경 종류별 알릴 곳.*').Value
        $varied = $blankChain.Replace($workHeading, $variedWork).Replace($changeHeading, $variedChange)
        $varied = $varied.Replace('### 알릴 곳', " ###`t알릴 곳 ###`t")
        $arg = @{ Action = 'targets'; Work = $workName; Change = '분반 변동' }

        foreach ($newline in @("`n","`r`n","`r")) {
            New-FixtureFile $chainPath ($varied -replace '\r\n|\r|\n', $newline)
            Assert-NoticeEqual (Invoke-NoticeTest $arg).targets.Count 0 '제목 변형과 줄바꿈이 다른 정상 빈 행'
        }
        New-FixtureFile $chainPath ("<div>예시</div>`n# 예시 설명`n`n" + $varied)
        Assert-NoticeEqual (Invoke-NoticeTest $arg).targets.Count 0 '원시 HTML 블록을 끝낸 빈 줄 뒤 정상 업무'
        foreach ($heading in @("$changeHeading ", "$changeHeading ##", $variedChange, ' #### 변경 종류별 알릴 곳 #')) {
            New-FixtureFile $chainPath ($blankChain + "`n`n" + $secondTable.Replace($changeHeading, $heading))
            $null = Invoke-NoticeTest $arg 2 'table_invalid'
            $null = Invoke-NoticeTest @{ Action = 'change-start'; Work = $workName; Change = $arg.Change } 2 'table_invalid'
        }
        New-FixtureFile $chainPath ($blankChain.Replace($changeHeading, '###### 변경 종류별 알릴 곳'))
        $null = Invoke-NoticeTest $arg 2 'table_invalid'
        New-FixtureFile $chainPath ($blankChain + "`n`n  ####`t알릴 곳 #")
        $null = Invoke-NoticeTest $arg 2 'table_invalid'
        foreach ($heading in @("$workHeading ", "$workHeading ##", $variedWork, " ###`t업무: $workName ##")) {
            New-FixtureFile $chainPath ($blankChain + "`n`n" + $chainText.Replace($workHeading, $heading))
            $null = Invoke-NoticeTest $arg 2 'work_duplicate'
        }
        New-FixtureFile $chainPath ($blankChain.Replace($workHeading, " ###`t업무: $workName ##"))
        $null = Invoke-NoticeTest $arg 2 'table_invalid'

        $hidden = $chainText.Replace($workHeading, $variedWork).Replace($changeHeading, $variedChange)
        $otherWork = $hidden.Replace("업무: $workName", '업무: 다른 모의 업무')
        $arg.Action = 'change-start'
        foreach ($example in @(
            $otherWork
            "<!-- 예시`n$hidden`n-->"
            "<div hidden>`n$hidden`n</div>"
            "~~~md`n$hidden`n~~~"
            ($hidden -replace '(?m)^', '> ')
            ($hidden -replace '(?m)^', '    ')
            ($hidden -replace '(?m)^', "`t")
            ($secondTable.Replace($changeHeading, '  ###<!-- 숨은 예시 --> 변경 종류별 알릴 곳 ##'))
            ($secondTable.Replace($changeHeading, '## 변경 종류별 알릴 곳#'))
            ($secondTable.Replace($changeHeading, '## 변경 종류별 알릴 곳 #<!-- 예시 -->'))
        )) {
            New-FixtureFile $chainPath ("$varied`n`n$example")
            Assert-NoticeEqual (Invoke-NoticeTest $arg).result 'no_targets' '별도 업무와 본문 밖 예시는 정상 빈 행과 구별'
        }
        Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '결과'))) $false '표 검증에서 초안 및 발신 결과 없음'
    }
    N17 = {
        $result = Get-FixtureDraft '1,2,3,4,5,6'
        $arg = @{ Action = 'make-list'; Dir = $result.dir; Items = '1,99' }
        $null = Invoke-NoticeTest $arg 2 'item_missing'
        foreach ($number in @('3','4','5')) {
            $arg.Items = $number
            $null = Invoke-NoticeTest $arg 2 'item_not_sendable'
        }
        $arg.Items = '1,6'
        $null = Invoke-NoticeTest $arg 2 'list_duplicate_room'
        $settings.notice_max_rooms = 1
        New-FixtureJson '기관설정/카톡/방목록.json' $settings
        $arg.Items = '2,1'
        $null = Invoke-NoticeTest $arg 2 'list_too_many_rooms'
        $settings.notice_max_rooms = 8
        New-FixtureJson '기관설정/카톡/방목록.json' $settings
        Update-FixtureDraft $result '[직접 입력]'
        $null = Invoke-NoticeTest $arg 2 'item_blocked'
        Update-FixtureDraft $result '본관'
        $null = Get-FixtureCheck $result 0 @('1=본관')
        $arg.Resend = '1'
        $list = Invoke-NoticeTest $arg
        $file = Join-Path $root $list.list_path
        $data = Get-Content -LiteralPath $file -Raw -Encoding UTF8 | ConvertFrom-Json
        Assert-NoticeEqual ($data.items.no -join ',') '2,1' '고른 순서'
        Assert-NoticeEqual $data.items[1].resend $true '다시 보냄 표시'
        Assert-NoticeEqual $data.items[1].text '본관' '글 본문'
        Assert-NoticeEqual $data.items[1].display.kept[0] '본관' '확인한 글자'
        Assert-NoticeEqual $list.items[1].display.first_line '본관' '첫 줄'
        Assert-NoticeEqual $list.items[1].display.chars 2 '글자 수'
        Assert-NoticeEqual $list.list_sha256 (Get-NoticeHash ([IO.File]::ReadAllBytes($file))) '목록 바이트 해시'
        Assert-NoticeEqual (([datetimeoffset]$data.expires_at) - ([datetimeoffset]$data.created_at)).TotalMinutes 30 '30분 만료'
        Assert-NoticeEqual @(Get-ChildItem -LiteralPath (Join-Path $root $result.dir) -Filter '보내기목록_*.json').Count 1 '성공한 목록만 저장'
    }
    N18 = {
        $result = Get-FixtureDraft '1,2'
        $arg = @{ Action = 'mark-sent'; Dir = $result.dir; Items = '1' }
        Assert-NoticeEqual (Invoke-NoticeTest $arg).marked.Count 1 '기록하기'
        Assert-NoticeEqual (Invoke-NoticeTest $arg).marked.Count 0 '중복 기록 방지'
        $stamp = [datetimeoffset]::Now.ToString('o')
        $id = [Guid]::NewGuid().ToString('N')
        New-FixtureJson "$($result.dir)/보낸결과_$id.json" @{
            format = 'staff-notice-result/1'; list_id = $id; dir = $result.dir; finished_at = $stamp
            items = @(@{ no = 2; target = '강사방'; room = '○○ 강사 시험방'; status = 'sent'; time = $stamp },
                      @{ no = 3; target = '행정 담당'; room = '○○ 행정 시험방'; status = 'not_attempted'; time = $null })
        }
        $history = Invoke-NoticeTest @{ Action = 'history'; Days = 1 }
        Assert-NoticeEqual (($history.rows.status | Sort-Object) -join ',') 'manual,not_sent,send_unconfirmed' '발신 기록부가 없는 보낸 결과는 확인 안 됨'
        Assert-NoticeEqual (Get-FixtureCheck $result 0).items[0].manual.Count 1 '점검표의 직접 보냄'
    }
    N19 = {
        $first = Get-FixtureDraft '1,2,3'
        $second = Get-FixtureDraft '1,2,3'
        foreach ($item in $first.items) {
            $left = Join-Path $root "$($first.dir)/$($item.file)"
            $right = Join-Path $root "$($second.dir)/$($item.file)"
            Assert-NoticeEqual (Get-NoticeHash ([IO.File]::ReadAllBytes($left))) (Get-NoticeHash ([IO.File]::ReadAllBytes($right))) '같은 초안 바이트'
        }
        $a = Get-Content -LiteralPath (Join-Path $root $first.check_path) -Raw -Encoding UTF8 | ConvertFrom-Json
        $b = Get-Content -LiteralPath (Join-Path $root $second.check_path) -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($name in @('drafts_id','checked_at')) { $a.PSObject.Properties.Remove($name); $b.PSObject.Properties.Remove($name) }
        Assert-NoticeEqual (ConvertTo-Json $a -Depth 18) (ConvertTo-Json $b -Depth 18) '점검 내용 결정성'
    }
    OrdinalBlankNames = {
        $zwsp = [string][char]0x200B
        $zwj = [string][char]0x200D
        $acute = [string][char]0x0301
        $fullwidthA = [string][char]0xFF21
        $variants = @(
            @('Ab', "A${zwsp}b"), @("A${zwj}bc", "Ab${zwj}c"), @('가A', "가${acute}A"),
            @('Ab', "${fullwidthA}b"), @('Ab', 'ab')
        )
        foreach ($pair in $variants) {
            $name = $pair[0]
            $variant = $pair[1]
            $fill = @(@{ blank = $name })
            $slot = '{{' + $name + '}}'
            $values = [pscustomobject]@{ $variant = '다른 이름의 값' }
            Assert-NoticeEqual (Expand-NoticeTemplate $slot $values $fill) $slot '다른 이름으로 빈칸을 채우지 않음'
            $values = @{ $variant = '다른 이름의 값' }
            Assert-NoticeEqual (Expand-NoticeTemplate $slot $values $fill) $slot '해시테이블에서도 글자 그대로 찾음'
            $values = [pscustomobject]@{ $name = '맞는 이름의 값' }
            Assert-NoticeEqual (Expand-NoticeTemplate $slot $values $fill) '맞는 이름의 값' '이름이 같은 값으로 빈칸 채움'
        }
        $keyValues = @{ Keys = '키 목록과 같은 이름의 값' }
        Assert-NoticeEqual (Expand-NoticeTemplate '{{Keys}}' $keyValues @(@{ blank = 'Keys' })) $keyValues['Keys'] 'Keys라는 빈칸 이름'
        Assert-NoticeEqual (Expand-NoticeTemplate '{{keys}}' $keyValues @(@{ blank = 'keys' })) '{{keys}}' 'Keys도 대소문자를 대조함'
        Assert-NoticeEqual (Test-NoticeValue $zwsp 'date') $false '폭 없는 공백을 빈 날짜로 보지 않음'
        Assert-NoticeEqual (Test-NoticeValue $zwj 'date') $false '결합용 문자를 빈 날짜로 보지 않음'
    }
    N20 = {
        foreach ($path in @('지식/받은자료/../시험.txt','결과/받은자료/시험.txt','지식/받은자료//시험.txt','지식/받은자료/시험 .txt.')) {
            $null = Invoke-NoticeTest @{ Action = 'save-source'; Bundle = $bundleId; From = $path } 2 'path_invalid'
        }
        $parent = Join-Path $root '지식/받은자료'
        $null = [IO.Directory]::CreateDirectory($parent)
        $target = Join-Path $root '연결대상'
        $null = [IO.Directory]::CreateDirectory($target)
        New-FixtureFile '연결대상/시험.txt' '가상 자료'
        $link = Join-Path $parent '연결'
        if ([IO.Path]::DirectorySeparatorChar -eq '\') {
            $null = New-Item -ItemType Junction -Path $link -Target $target
        } else {
            $null = New-Item -ItemType SymbolicLink -Path $link -Target $target
        }
        try {
            $null = Invoke-NoticeTest @{ Action = 'save-source'; Bundle = $bundleId; From = '지식/받은자료/연결/시험.txt' } 2 'path_invalid'
        } finally { [IO.Directory]::Delete($link) }
        Assert-NoticeEqual (Test-NoticeCloudReparseTag 2415919130) $true 'OneDrive 구름 자리표시자 허용'
        Assert-NoticeEqual (Test-NoticeCloudReparseTag 2415976474) $true 'OneDrive 구름 변형 허용'
        Assert-NoticeEqual (Test-NoticeCloudReparseTag 2147483681) $true '이전 OneDrive 자리표시자 허용'
        Assert-NoticeEqual (Test-NoticeCloudReparseTag 2684354572) $false '심볼릭 링크 태그 제외'
    }
    C3 = {
        $draft = Get-FixtureDraft
        $saved = Read-NoticeJson (Join-Path $root "$($draft.dir)/초안묶음.json")
        Assert-NoticeEqual $saved.session_sha256.Length 64 '회차 값 파일 해시 저장'
        Assert-NoticeEqual $saved.bundle.bundle_sha256.Length 64 '템플릿 묶음 해시 저장'
        Set-FixtureSession -Location '신관'
        Assert-NoticeFinding (Get-FixtureCheck $draft 1 @('1=본관')) 'draft_basis_changed'
        $null = Invoke-NoticeTest @{ Action = 'make-list'; Dir = $draft.dir; Items = '1' } 2 'item_blocked'
        $draft = Get-FixtureDraft
        New-FixtureFile $fixture.path ((Get-Content -LiteralPath (Join-Path $root $fixture.path) -Raw -Encoding UTF8) + "`n")
        Assert-NoticeFinding (Get-FixtureCheck $draft 1) 'draft_basis_changed'
        $draft = Get-FixtureDraft
        [IO.File]::Delete((Join-Path $root $fixture.origin))
        Assert-NoticeFinding (Get-FixtureCheck $draft 1) 'draft_basis_changed'
        [IO.File]::Delete((Join-Path $root "지식/공지/회차/$sessionId.json"))
        Assert-NoticeFinding (Get-FixtureCheck $draft 1) 'draft_basis_changed'
    }
    C4 = {
        $date = [datetime]::new($today.Year + 1, 1, 8)
        Set-FixtureSession -Date $date
        $draft = Get-FixtureDraft
        $year = $date.Year
        $previousYear = ($year - 1) % 100
        $wrong = Format-NoticeDate $date.AddDays(1) '요일'
        foreach ($case in @(
            @("$year-01-08($wrong)", 'weekday_mismatch'),
            @("$year-02-30", 'bad_date'),
            @("$year.02.30", 'bad_date'),
            @("${previousYear}년 1월 8일", 'year_mismatch'),
            @('２월 ３０일', 'bad_date')
        )) {
            $script:testName = "C4 $($case[0])"
            Update-FixtureDraft $draft $case[0]
            Assert-NoticeFinding (Get-FixtureCheck $draft 1) $case[1]
        }
        $draft = Get-FixtureDraft
        $text = [IO.File]::ReadAllText((Join-Path $root "$($draft.dir)/$($draft.items[0].file)"))
        $script:testName = 'C4 요일명'
        Update-FixtureDraft $draft $text.Replace((Format-NoticeDate $date '요일명'), "$($wrong)요일")
        Assert-NoticeFinding (Get-FixtureCheck $draft 1) 'weekday_mismatch'

        $pattern = 'yy년MM월dd일 요일명'
        $value = Format-NoticeDate $originalDate $pattern
        $origin = $fixture.text.Replace('강사 안내', "강사 안내 $value")
        New-FixtureFile $fixture.origin $origin
        $fixture.data.source_sha256 = Get-NoticeTextHash $origin
        $fixture.data.messages[1].fills = @(@{ blank = '시작날짜'; format = $pattern; original = $value; occurrence = 'all' })
        New-FixtureJson $fixture.path $fixture.data
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        $draft = Get-FixtureDraft '2'
        $script:testName = 'C4 날짜 형식의 전각 숫자'
        Update-FixtureDraft $draft ("강사 안내 " + (Format-NoticeDate $date $pattern).Replace('08일', '３２일')) 2
        Assert-NoticeFinding (Get-FixtureCheck $draft 1) 'bad_date' 2
    }
    C5 = {
        Set-FixtureSession -Id $previousId -Location '12차' -Date $previousDate
        Set-FixtureSession -Location '2차'
        $draft = Get-FixtureDraft
        Update-FixtureDraft $draft '12차 안내'
        Assert-NoticeFinding (Get-FixtureCheck $draft 1) 'stale_value'
        Set-FixtureSession -Id $previousId -Location '2차' -Date $previousDate
        Set-FixtureSession -Location '3차'
        $draft = Get-FixtureDraft
        Update-FixtureDraft $draft '12차 회의실'
        Assert-NoticeEqual ((Get-FixtureCheck $draft 0).items[0].findings.code -ccontains 'stale_value') $false '숫자 내부는 지난 회차 값이 아님'

        $origin = $fixture.text.Replace("첫 글 $emoji", "첫 글 $emoji — 차수")
        New-FixtureFile $fixture.origin $origin
        $fixture.data.source_sha256 = Get-NoticeTextHash $origin
        $fixture.data.messages[0].fills += @{ blank = '차수'; original = '차수'; occurrence = 'all' }
        New-FixtureJson $fixture.path $fixture.data
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        $sessionPath = "지식/공지/회차/$sessionId.json"
        $session = Read-NoticeJson (Join-Path $root $sessionPath)
        $session.values.차수 = '2차'
        New-FixtureJson $sessionPath $session
        $draft = Get-FixtureDraft
        $text = [IO.File]::ReadAllText((Join-Path $root "$($draft.dir)/$($draft.items[0].file)"))
        Update-FixtureDraft $draft ($text + '2차 안내')
        $finding = (Get-FixtureCheck $draft 1).items[0].findings | Where-Object { $_.code -ceq 'stale_value' -and $_.text -ceq '2차' }
        Assert-NoticeEqual $finding.count 1 '다른 빈칸의 현재 값은 빼고 본문에 남은 값만 막음'
    }
    C6 = {
        foreach ($private in @(('010','0000','0000' -join '-'), 'help@example.com', ('999999','1999999' -join '-'))) {
            New-FixtureFile '지식/받은자료/개인정보_시험.txt' "합성 공지 $private"
            $null = Invoke-NoticeTest @{ Action = 'save-source'; Bundle = '개인정보_시험'; From = '지식/받은자료/개인정보_시험.txt' } 2 'source_private_shape'
        }
        Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '지식/공지/원본/개인정보_시험'))) $false '거부된 원본 등록으로 폴더를 만들지 않음'
        $origin = $fixture.text.Replace('강사 안내', '강사 안내 help@example.com')
        New-FixtureFile $fixture.origin $origin
        $fixture.data.source_sha256 = Get-NoticeTextHash $origin
        New-FixtureJson $fixture.path $fixture.data
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId } 1) 'source_private_shape'
    }
    C8_C9 = {
        $settings.rooms += @(
            @{ name = '○○ 사람 겹침 시험방'; members = 5; notice = $true; notice_name = '행정 담당' }
            @{ name = '○○ 종류 겹침 시험방'; members = 5; notice = $true; notice_name = '뜻 모를 곳' }
        )
        try {
            New-FixtureJson '기관설정/카톡/방목록.json' $settings
            $fixture.data.messages += (New-FixtureMessage 8 '뜻 모를 곳' 7 7)
            New-FixtureJson $fixture.path $fixture.data
            $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
            $draft = Get-FixtureDraft '1,3,8'
            foreach ($number in 3,8) {
                Assert-NoticeFinding $draft 'target_kind_conflict' $number
                $null = Invoke-NoticeTest @{ Action = 'make-list'; Dir = $draft.dir; Items = "$number" } 2 'item_not_sendable'
            }
            $null = Invoke-NoticeTest @{ Action = 'mark-sent'; Dir = $draft.dir; Items = '1' }
            $again = Get-FixtureDraft '1,2'
            $arg = @{ Action = 'make-list'; Dir = $again.dir; Items = '1' }
            $null = Invoke-NoticeTest $arg 2 'manual_resend_required'
            $arg.Resend = '1'
            $null = Invoke-NoticeTest $arg
            $arg.Remove('Resend')
            Update-FixtureDraft $again '내용이 다른 공지'
            $null = Invoke-NoticeTest $arg
        } finally { $settings.rooms = @($settings.rooms[0..2]) }
    }
    C17 = {
        $fixture.data.messages[0].when = 'D-2147483648'
        New-FixtureJson $fixture.path $fixture.data
        $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
        $null = Invoke-NoticeTest @{ Action = 'draft'; Bundle = $bundleId; Session = $sessionId; Only = '1' } 2 'bundle_invalid'
        Assert-NoticeEqual ([IO.Directory]::Exists((Join-Path $root '결과'))) $false '초안과 부모 폴더 모두 생기지 않음'
        $draft = Get-FixtureDraft '2'
        $path = Join-Path $root $draft.report_path
        [IO.File]::Delete($path)
        $null = [IO.Directory]::CreateDirectory($path)
        $checkPath = Join-Path $root $draft.check_path
        $previousCheckHash = Get-NoticeHash ([IO.File]::ReadAllBytes($checkPath))
        $null = Invoke-NoticeTest @{ Action = 'make-list'; Dir = $draft.dir; Items = '2' } 2 'path_invalid'
        Assert-NoticeEqual (Get-NoticeHash ([IO.File]::ReadAllBytes($checkPath))) $previousCheckHash '두 번째 출력 경로가 막히면 원래 점검 파일 유지'
        Assert-NoticeEqual @(Get-ChildItem -LiteralPath (Join-Path $root $draft.dir) -File).Count 3 '거부된 목록과 임시 파일을 남기지 않음'
    }
    C18_C21 = {
        $jsonPath = Join-Path $root '지식/받은자료/유니코드.json'
        $valid = '{"emoji":"\uD83D\uDE00","literal":"\\uD800","replacement":"\uFFFD"}'
        New-FixtureFile '지식/받은자료/유니코드.json' $valid
        $parsed = Read-NoticeJson $jsonPath
        Assert-NoticeEqual $parsed.emoji '😀' '짝 맞는 서로게이트'
        Assert-NoticeEqual $parsed.literal '\uD800' '글로 적은 이스케이프'
        Assert-NoticeEqual $parsed.replacement ([string][char]0xFFFD) '실제 대체 문자는 유효한 유니코드'
        foreach ($invalid in @('{"bad":"\uD800"}','{"bad":"\uDC00"}','{"bad":"\uD800\uD800"}','{"\uD800":"bad"}')) {
            New-FixtureFile '지식/받은자료/유니코드.json' $invalid
            $rejected = $false
            try { $null = Read-NoticeJson $jsonPath } catch { $rejected = $true }
            Assert-NoticeEqual $rejected $true '짝 없는 유니코드 거부'
        }
        [IO.File]::WriteAllBytes($jsonPath, [byte[]]@(123,34,192,175,34,58,48,125))
        $rejected = $false
        try { $null = Read-NoticeJson $jsonPath } catch { $rejected = $true }
        Assert-NoticeEqual $rejected $true '잘못 인코딩된 바이트 거부'
        $fixture.data.blanks += @(@{ name = 'PLACE'; type = 'text' }, @{ name = 'place'; type = 'text' })
        $fixture.data.source_values['PLACE'] = '시험용 값'
        New-FixtureJson $fixture.path $fixture.data
        Assert-NoticeFinding (Invoke-NoticeTest @{ Action = 'verify'; Bundle = $bundleId } 1) 'bundle_invalid'
    }
    C22_D1 = {
        $draft = Get-FixtureDraft '1,2'
        foreach ($grapheme in @('👨‍👩‍👧','🇰🇷','👍🏽',"q$([char]0x0301)")) {
            $edge = ('가' * 39) + $grapheme
            Update-FixtureDraft $draft ($edge + '끝')
            Assert-NoticeEqual (Get-FixtureCheck $draft 0).items[0].first_line ($edge + '…') '문자소를 나누지 않고 40자 요약'
        }
        $clipboardFixture = @{ value = '' }
        function Set-Clipboard {
            param([string]$Value)
            $clipboardFixture.value = $Value
        }
        try {
            $exact = "`n  복사 😀  `r`n`n`t$([char]0x1100)$([char]0x1161) `n"
            $expected = $exact -replace '\r\n?|\n', "`r`n"
            Update-FixtureDraft $draft $exact
            $arg = @{ Action = 'copy'; Dir = $draft.dir; Items = '1' }
            $reply = Invoke-NoticeTest $arg
            Assert-NoticeEqual $reply.result 'copied' '복사 결과'
            Assert-NoticeEqual $reply.chars $expected.Length '복사한 글자 수'
            Assert-NoticeEqual (Get-NoticeTextHash $clipboardFixture.value) (Get-NoticeTextHash $expected) '공백, 이모지, 분해 한글과 CRLF 보존'
            Update-FixtureDraft $draft '[직접 입력: 이름]'
            Assert-NoticeEqual (Invoke-NoticeTest $arg 1).result 'blocked' '막음이 있는 글 복사 금지'
            Assert-NoticeEqual (Get-NoticeTextHash $clipboardFixture.value) (Get-NoticeTextHash $expected) '막힌 글은 클립보드를 바꾸지 않음'
            $arg.Items = '1,2'
            Assert-NoticeEqual (Invoke-NoticeTest $arg 2 'copy_one_item').result 'rejected' '여러 번호 복사 거부'
        } finally { Remove-Item Function:\Set-Clipboard }
    }
}

$passed = 0
try {
    foreach ($key in $tests.Keys) {
        $script:testName = $key
        $root = Join-Path $outer "합성_$key"
        $null = [IO.Directory]::CreateDirectory($root)
        if ($key -cnotin @('N1','N2','N15','N20','N34','N35','N36')) {
            $fixture = New-FixtureBundle
            $null = Invoke-NoticeTest @{ Action = 'build'; Bundle = $bundleId }
            Set-FixtureSession
            Set-FixtureSession -Id $previousId -Location '본관' -Date $previousDate
        }
        New-FixtureFile '기관설정/연쇄순서.md' $chainText
        New-FixtureJson '기관설정/카톡/방목록.json' $settings
        & $tests[$key]
        $passed++
        Write-Output "$key 통과"
    }
    Write-Output "공지 합성 시험 $passed/$($tests.Count) 통과"
} finally {
    if ([IO.Directory]::Exists($outer)) { [IO.Directory]::Delete($outer, $true) }
}
