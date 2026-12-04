$ErrorActionPreference = 'Stop'
$scripts = Join-Path (Split-Path -Parent $PSScriptRoot) 'scripts'
. (Join-Path $scripts 'common.ps1')
. (Join-Path $scripts 'notice-common.ps1')
. (Join-Path $scripts 'notice-journal.ps1')
. (Join-Path $PSScriptRoot 'support/notice-clock.ps1')

$script:checks = 0
$script:group = ''
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-notice-test-' + [Guid]::NewGuid().ToString('N'))
$null = [IO.Directory]::CreateDirectory($root)

function Assert-Notice {
    param($Actual, $Expected, [string]$Label)
    if ($Actual -cne $Expected) { throw "$script:group ${Label}: 기대 [$Expected], 실제 [$Actual]" }
    $script:checks++
}

function Write-TestJson {
    param([string]$Path, $Value)
    Write-KakaoAtomic $Path (ConvertTo-Json -InputObject $Value -Depth 16)
}

function New-TestCase {
    param([int]$Count = 3)
    $work = Join-Path $root ([Guid]::NewGuid().ToString('N'))
    $null = [IO.Directory]::CreateDirectory($work)
    $paths = Get-KakaoPaths $work
    $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $paths.Settings))
    $local = Join-Path $work '내설정/카톡/내보낸대화'
    $null = [IO.Directory]::CreateDirectory($local)
    $rooms = @(for ($n = 1; $n -le $Count; $n++) {
        [ordered]@{
            name = "○○센터 합성 방 $n"; members = 24; adapter = 'fake'; notice = $true
            notice_name = "시험 대상 $n"; input_file = "내설정/카톡/내보낸대화/$n.json"
        }
    })
    $case = [pscustomobject]@{
        Work = $work; Paths = $paths; Rooms = $rooms
        Settings = [ordered]@{ notice_send_enabled = $true; notice_hours = '00:00-23:59'; rooms = $rooms }
    }
    Write-TestJson $paths.Settings $case.Settings
    Write-KakaoAtomic (Join-Path $work '기관설정/연쇄순서.md') '합성 알릴 곳 설정'
    Write-KakaoAtomic (Join-Path $work '기관설정/개인정보_규칙.md') '합성 일정 공지 허용'
    for ($n = 1; $n -le $Count; $n++) { Set-TestScreen $case $n }
    return $case
}

function Set-TestScreen {
    param($Case, [int]$Room, [hashtable]$Overrides = @{})
    $config = $Case.Rooms[$Room - 1]
    $screen = @{ observed = @(@{ room = $config.name; members = $config.members }); messages = @() }
    foreach ($key in $Overrides.Keys) { $screen[$key] = $Overrides[$key] }
    Write-TestJson (Join-Path $Case.Work $config.input_file) $screen
}

function New-TestList {
    param($Case, [int[]]$Rooms = @(1), [string]$Text = "○○센터 합성 안내 😀`n`n`t줄 앞 공백 ❤️ 👨‍👩‍👧 🇰🇷")
    $id = [Guid]::NewGuid().ToString('N')
    $stamp = [DateTimeOffset]::Now.ToString('yyyyMMdd-HHmmss') + '_' + $id.Substring(0, 8)
    $dir = "결과/공지/변동/$stamp"
    $folder = Join-Path $Case.Work $dir
    $null = [IO.Directory]::CreateDirectory($folder)
    $now = [DateTimeOffset]::Now.AddSeconds(-1)
    $order = 0
    $items = @(foreach ($n in $Rooms) {
        $order++
        $room = $Case.Rooms[$n - 1]
        $draft = ('{0:00}_시험.txt' -f $order)
        $draftFile = Join-Path $folder $draft
        # 해시와 정규화된 본문을 별도로 검증한다. BOM, CRLF, 앞 빈 줄, 끝 공백을 섞는다.
        $fileText = ([string][char]0xFEFF) + "`r`n `t`r`n" + $Text.Replace("`n", "`r`n") + "`t `r`n"
        Write-KakaoAtomic $draftFile $fileText
        [ordered]@{
            order = $order; no = $order; target = $room.notice_name; room = $room.name
            file = $draft; file_sha256 = Get-KakaoFileHash $draftFile; text = $Text; manual_matches = @()
            text_sha256 = Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes($Text)); resend = $false
            display = @{ first_line = ($Text -split "`n")[0]; chars = $Text.Length; kept = @(); alerts = @() }
        }
    })
    $manifest = Join-Path $folder '초안묶음.json'
    Write-TestJson $manifest @{ id = $stamp; items = $items }
    $chain = '기관설정/연쇄순서.md'
    $data = [ordered]@{
        format = 'staff-notice-list/7'; review_key = Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes($id)); list_id = $id; work_dir = $Case.Work; dir = $dir; drafts_id = $stamp
        draft_manifest_sha256 = Get-KakaoFileHash $manifest
        created_at = $now.ToString('o'); expires_at = $now.AddMinutes(30).ToString('o')
        basis_files = @(@{ path = $chain; sha256 = Get-KakaoFileHash (Join-Path $Case.Work $chain) }); previous_selections = @(); items = $items
    }
    $relative = "$dir/보내기목록_$id.json"
    $path = Join-Path $Case.Work $relative
    $latestDir = Join-Path $Case.Work '.상태/notice/latest'
    $null = [IO.Directory]::CreateDirectory($latestDir)
    $list = [pscustomobject]@{
        Data = $data; Path = $path; Relative = $relative; Folder = $folder
        Latest = Join-Path $latestDir "$($data.review_key).json"
    }
    Publish-TestList $list
    return $list
}

function Publish-TestList {
    param($List)
    Write-TestJson $List.Path $List.Data
    Write-TestJson $List.Latest @{ dir = $List.Data.dir; list_id = $List.Data.list_id; list_sha256 = Get-KakaoFileHash $List.Path }
}

# 시험 설정의 공지 시간은 '00:00-23:59' 입니다(제품 규칙상 끝 시각은 23:59 까지만 적을 수 있고, 시작보다 늦어야 함).
# 실제 시각을 쓰면 23시 59분대에 outside_hours 가 되므로, 시험은 발송 시간 검사가 쓰는 시각을 환경 변수로 고정합니다.
# 제품은 방 목록에 실제 발신 어댑터가 없을 때만 이 값을 공지 시간 검사에만 씁니다(common.ps1 Get-KakaoNoticeTestClock).
$clockName = 'STAFF_KIT_TEST_NOTICE_CLOCK'
$savedClock = [Environment]::GetEnvironmentVariable($clockName)
function Set-NoticeClock([string]$Value) { [Environment]::SetEnvironmentVariable($clockName, $Value) }

function Invoke-TestNotice {
    param($Case, $List, [string]$Mode = 'Check', [string]$Reason = '', [string]$Result = 'ready',
        [int]$Code = 0, [string]$Hash, [string]$Relative, [string]$CheckId, [string]$PrivacyHash)
    if (-not $Hash) { $Hash = Get-KakaoFileHash $List.Path }
    if (-not $Relative) { $Relative = $List.Relative }
    if ($Mode -ceq 'Send' -and -not $PSBoundParameters.ContainsKey('CheckId') -and $Result -cne 'rejected') {
        $CheckId = (Invoke-TestNotice $Case $List).check_id
    }
    if ($Mode -ceq 'Check' -and -not $PSBoundParameters.ContainsKey('PrivacyHash')) {
        $PrivacyHash = Get-KakaoNoticePrivacyHash $Case.Paths
    }
    $json = @(& (Join-Path $scripts 'notice-send.ps1') -WorkDir $Case.Work -ListPath $Relative -ListSha256 $Hash -Mode $Mode -CheckId $CheckId -PrivacySha256 $PrivacyHash)
    $exitCode = $LASTEXITCODE
    Assert-Notice $json.Count 1 '표준 출력 JSON 하나'
    $out = ConvertFrom-KakaoJson $json[0]
    Assert-Notice $out.result $Result "결과 ($Reason)"
    Assert-Notice $exitCode $Code '종료 코드'
    if ($Reason) { Assert-Notice $out.reason $Reason '목록 전체 이유' }
    return $out
}

function Invoke-TestMembers {
    param($Case, [int]$Members, [string]$Reason = '', [int]$Code = 0, [string]$Action = 'Confirm')
    $json = @(& (Join-Path $scripts 'room-members.ps1') -WorkDir $Case.Work -Room $Case.Rooms[0].name -Action $Action -Members $Members)
    $exitCode = $LASTEXITCODE
    Assert-Notice $json.Count 1 '인원 확인 JSON 하나'
    $out = ConvertFrom-KakaoJson $json[0]
    Assert-Notice $exitCode $Code '인원 확인 종료 코드'
    Assert-Notice ([string]$out.reason) $Reason '인원 확인 이유'
    return $out
}

function Get-TestHistory {
    param($Case)
    Read-KakaoJsonLines (Join-Path $Case.Paths.State 'sent.jsonl')
}

function New-TestRecord {
    param($Case, [int]$Room, [string]$Text = '합성 기록 문구', [string]$Kind = 'notice',
        [DateTimeOffset]$Time = [DateTimeOffset]::Now)
    $id = [Guid]::NewGuid().ToString('N')
    return [ordered]@{
        time = $Time.ToString('o'); kind = $Kind; list_id = $id; item = 1; room = $Case.Rooms[$Room - 1].name
        adapter = 'fake'; members = $Case.Rooms[$Room - 1].members; reservation_id = $id; result = 'reserved'
        message_hash = Get-KakaoHash $Case.Rooms[$Room - 1].name '' '' $Text $id
        text = $Text; text_sha256 = Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes($Text))
    }
}

try {
    # 예전에 실패하던 23시 59분 직전 시각으로 고정합니다(공지 시간 00:00-23:59 안).
    Set-NoticeClock '23:58:55'
    $script:group = 'K1/K2'
    $case = New-TestCase
    $list = New-TestList $case @(1, 2, 3)
    $check = Invoke-TestNotice $case $list
    Assert-Notice (($check.items.status) -join ',') 'ready,ready,ready' '세 방 준비'
    $secondCheck = Invoke-TestNotice $case $list
    Assert-Notice @(Get-TestHistory $case).Count 0 '반복 점검 뒤 발신 행 없음'
    $null = Invoke-TestNotice $case $list -Mode Send -Result rejected -Reason check_superseded -Code 2 -CheckId $check.check_id
    Assert-Notice @(Get-TestHistory $case).Count 0 '옛 점검으로 발신 예약 없음'
    $sent = Invoke-TestNotice $case $list -Mode Send -Result all_sent -CheckId $secondCheck.check_id
    Assert-Notice (($sent.items.status) -join ',') 'simulated,simulated,simulated' '세 방 모의 발신'
    $rows = @(Get-TestHistory $case)
    Assert-Notice $rows.Count 6 '세 예약과 세 결과'
    Assert-Notice @($rows | Where-Object kind -CEQ 'notice').Count 6 '공지 발신으로 기록'
    $record = Read-KakaoJson $sent.result_file
    Assert-Notice $record.format 'staff-notice-result/1' '보낸 결과 형식'
    Assert-Notice (($record.items.status) -join ',') 'simulated,simulated,simulated' '보낸 결과 상태'
    $logs = @(Read-KakaoJsonLines (Join-Path $case.Paths.State 'notice-send-log.jsonl'))
    Assert-Notice (($logs.phase) -join ',') 'start,end,start,end,start,end' '점검과 발신 로그'
    $withBody = @($logs | Where-Object {
        $null -ne $_.PSObject.Properties['text'] -or @($_.items | Where-Object { $null -ne $_.PSObject.Properties['text'] }).Count -gt 0
    })
    Assert-Notice $withBody.Count 0 '로그에 본문 필드 없음'
    $null = Invoke-TestNotice $case $list -Mode Send -Result rejected -Reason check_missing -Code 2 -CheckId $secondCheck.check_id
    $null = Invoke-TestNotice $case $list -Result rejected -Reason list_already_used -Code 2
    Assert-Notice @(Get-TestHistory $case).Count 6 '같은 목록 재시도 뒤 기록 불변'

    $script:group = 'K3'
    $case = New-TestCase 9
    $list = New-TestList $case
    $null = Invoke-TestNotice $case $list -Result rejected -Reason list_hash_mismatch -Code 2 -Hash ('a' * 64)
    foreach ($badPath in @('결과/목록.json', "결과/공지/../$([IO.Path]::GetFileName($list.Path))")) {
        $null = Invoke-TestNotice $case $list -Result rejected -Reason list_path_invalid -Code 2 -Relative $badPath
    }
    # Windows에서도 디렉터리 연결을 만들 수 있으면 실제 경로 검사를 실행한다.
    $linkTarget = Join-Path $case.Work '결과/공지/연결'
    if ($env:OS -ceq 'Windows_NT') {
        $null = New-Item -Path $linkTarget -ItemType Junction -Target $list.Folder
    } else {
        $null = New-Item -Path $linkTarget -ItemType SymbolicLink -Target $list.Folder
    }
    $null = Invoke-TestNotice $case $list -Result rejected -Reason list_path_invalid -Code 2 -Relative "결과/공지/연결/$([IO.Path]::GetFileName($list.Path))"
    foreach ($variant in @('expired', 'future', 'duration', 'root', 'file', 'text', 'hash', 'order', 'missing', 'basis_absent', 'basis_invalid', 'basis_duplicate', 'selection_absent')) {
        $list = New-TestList $case
        $now = [DateTimeOffset]::Now
        $reason = 'list_format_invalid'
        switch ($variant) {
            'expired' {
                $list.Data.created_at = $now.AddMinutes(-31).ToString('o')
                $list.Data.expires_at = $now.AddMinutes(-1).ToString('o')
                $reason = 'list_expired'
            }
            'future' {
                $list.Data.created_at = $now.AddMinutes(1).ToString('o')
                $list.Data.expires_at = $now.AddMinutes(30).ToString('o')
                $reason = 'list_not_yet_valid'
            }
            'duration' { $list.Data.expires_at = $now.AddMinutes(31).ToString('o') }
            'root' { $list.Data.work_dir = $root; $reason = 'list_work_dir_mismatch' }
            'file' { Write-KakaoAtomic (Join-Path $list.Folder $list.Data.items[0].file) '바뀐 글'; $reason = 'draft_changed' }
            'text' { $list.Data.items[0].text = '파일과 다른 글' }
            'hash' { $list.Data.items[0].text_sha256 = 'a' * 64 }
            'order' { $list.Data.items[0].order = 2 }
            'missing' { [IO.File]::Delete((Join-Path $list.Folder $list.Data.items[0].file)); $reason = 'draft_changed' }
            'basis_absent' { $list.Data.Remove('basis_files') }
            'selection_absent' { $list.Data.Remove('previous_selections') }
            'basis_invalid' { $list.Data.basis_files = @(@{ path = '지식/공지/회차/../시험.json'; sha256 = 'a' * 64 }) }
            'basis_duplicate' {
                $list.Data.basis_files = @(@{ path = '지식/공지/회차/시험.json'; sha256 = 'a' * 64 }, @{ path = '지식/공지/회차/시험.json'; sha256 = 'b' * 64 })
            }
        }
        Publish-TestList $list
        $null = Invoke-TestNotice $case $list -Result rejected -Reason $reason -Code 2
    }
    foreach ($missingProof in @('review_key', 'draft_manifest_sha256', 'manual_matches', 'chain', 'latest')) {
        $list = New-TestList $case
        switch ($missingProof) {
            'manual_matches' { $list.Data.items[0].Remove($missingProof) }
            'chain' { $list.Data.basis_files = @() }
            'latest' { }
            default { $list.Data.Remove($missingProof) }
        }
        Publish-TestList $list
        $reason = 'list_review_required'
        if ($missingProof -ceq 'latest') { [IO.File]::Delete($list.Latest); $reason = 'list_superseded' }
        $null = Invoke-TestNotice $case $list -Result rejected -Reason $reason -Code 2
    }
    $null = Invoke-TestNotice $case (New-TestList $case @(1, 1)) -Result rejected -Reason list_duplicate_room -Code 2
    $null = Invoke-TestNotice $case (New-TestList $case (1..9)) -Result rejected -Reason list_too_many_rooms -Code 2
    $case.Settings.notice_max_rooms = 2
    Write-TestJson $case.Paths.Settings $case.Settings
    $null = Invoke-TestNotice $case (New-TestList $case @(1, 2, 3)) -Result rejected -Reason list_too_many_rooms -Code 2

    $script:group = 'K4'
    $case = New-TestCase
    $list = New-TestList $case @(1, 2, 3)
    $case.Settings.notice_send_enabled = $false
    Write-TestJson $case.Paths.Settings $case.Settings
    $null = Invoke-TestNotice $case $list -Result not_ready -Reason org_notice_off -Code 1
    $case.Settings.notice_send_enabled = $true
    $case.Settings.notice_hours = '00:00-00:01'
    Write-TestJson $case.Paths.Settings $case.Settings
    $null = Invoke-TestNotice $case $list -Result not_ready -Reason outside_hours -Code 1
    $case.Settings.notice_hours = '00:00-23:59'
    $case.Rooms[0].notice = $false
    $case.Rooms[1].adapter = 'export-file'
    $case.Settings.rooms = @($case.Rooms[0], $case.Rooms[1])
    Write-TestJson $case.Paths.Settings $case.Settings
    $check = Invoke-TestNotice $case $list -Result not_ready -Code 1
    Assert-Notice (($check.items.reason) -join ',') 'room_notice_off,adapter_cannot_send,room_unregistered' '방별 스위치, 어댑터, 등록'

    $script:group = 'K5/K6'
    $case = New-TestCase
    $list = New-TestList $case @(1, 2, 3)
    $check = Invoke-TestNotice $case $list
    $changed = @{ room = $case.Rooms[1].name; members = 25 }
    Set-TestScreen $case 2 @{ observed = @($changed) }
    $failed = Invoke-TestNotice $case $list -Mode Send -Result rejected -Reason check_mismatch -Code 2 -CheckId $check.check_id
    Assert-Notice $failed.items[1].reason 'members_changed' '인원 불일치'
    Assert-Notice $failed.items[1].members_seen 25 '화면 인원'
    Assert-Notice @(Get-TestHistory $case).Count 0 '어느 방도 발신 예약 없음'
    $null = Invoke-TestNotice $case $list -Result not_ready -Code 1
    Set-TestScreen $case 2
    $null = Invoke-TestNotice $case $list -Mode Send -Result rejected -Reason check_superseded -Code 2 -CheckId $check.check_id
    Assert-Notice @(Get-TestHistory $case).Count 0 '준비 실패 뒤 옛 점검으로 발신 예약 없음'
    foreach ($scenario in @(
        @{ Fields = @{ input_empty = $false }; Reason = 'input_not_empty' },
        @{ Fields = @{ own_texts = @($list.Data.items[0].text) }; Reason = 'same_text_visible' },
        @{ Fields = @{ observed = @() }; Reason = 'room_window_missing' },
        @{ Fields = @{ observed = @($changed, $changed) }; Reason = 'room_window_duplicate' }
    )) {
        Set-TestScreen $case 1 $scenario.Fields
        $check = Invoke-TestNotice $case (New-TestList $case) -Result not_ready -Code 1
        Assert-Notice $check.items[0].reason $scenario.Reason '열린 방 점검'
    }
    $case = New-TestCase
    $list = New-TestList $case
    Set-TestScreen $case 1 @{ observed = @(@{ room = $case.Rooms[0].name; members = 25 }) }
    $show = Invoke-TestMembers $case 0 -Action Show
    Assert-Notice $show.members_expected 24 '기본 등록 인원'
    Assert-Notice $show.members_seen 25 '조회한 화면 인원'
    Assert-Notice ([IO.File]::Exists($case.Paths.Members)) $false '조회는 인원 파일을 만들지 않음'
    $null = Invoke-TestMembers $case 26 -Reason members_not_matching_screen -Code 1
    $confirmed = Invoke-TestMembers $case 25
    Assert-Notice $confirmed.members_expected 25 '이 PC에서 확인한 인원'
    $null = Invoke-TestNotice $case $list
    $case.Rooms[0].members = 26
    Write-TestJson $case.Paths.Settings $case.Settings
    $show = Invoke-TestMembers $case 0 -Action Show
    Assert-Notice $show.confirmation_reason 'registered_members_changed' '기관 인원 변경 시 기존 확인 무시'
    Assert-Notice $show.members_expected 26 '기관이 새로 등록한 인원'
    Set-TestScreen $case 1 @{ observed = @(@{ room = $case.Rooms[0].name; members = 50 }) }
    $null = Invoke-TestMembers $case 50 -Reason members_change_too_large -Code 1
    Set-TestScreen $case 1
    Write-KakaoAtomic $case.Paths.Members '손상된 합성 값'
    $show = Invoke-TestMembers $case 0 -Action Show
    Assert-Notice $show.confirmation_reason 'confirmation_invalid' '손상된 확인 무시'
    $null = Invoke-TestMembers $case 26
    Assert-Notice @(Get-ChildItem -LiteralPath (Split-Path -Parent $case.Paths.Members) -Filter '인원확인.json.손상-*').Count 1 '확인 성공 때 손상 파일 격리'
    $case.Rooms[0].notice = $false
    Write-TestJson $case.Paths.Settings $case.Settings
    $null = Invoke-TestMembers $case 26 -Reason room_not_noticeable -Code 1

    $script:group = 'K7'
    $case = New-TestCase
    $list = New-TestList $case
    Initialize-KakaoSendHistory $case.Paths
    Add-KakaoSendRecord $case.Paths (New-TestRecord $case 1 $list.Data.items[0].text)
    $check = Invoke-TestNotice $case $list -Result not_ready -Code 1
    Assert-Notice $check.items[0].reason 'duplicate_text' '같은 글 발신 기록'
    $list = New-TestList $case
    $list.Data.items[0].resend = $true
    Publish-TestList $list
    $null = Invoke-TestNotice $case $list -Mode Send -Result all_sent
    $list = New-TestList $case
    $list.Data.items[0].resend = $true
    Publish-TestList $list
    $check = Invoke-TestNotice $case $list -Result not_ready -Code 1
    Assert-Notice $check.items[0].reason 'same_text_visible' '재발신이어도 화면에 같은 글이 있으면 정지'

    $script:group = 'K4b 시험 시각'
    # 계산만: 하루 상한 시험의 자정 기다림
    Assert-Notice (Wait-NoticeDate 30 ([DateTime]'2026-01-01 23:59:29') -Measure) 0 '자정 31초 전은 기다리지 않음'
    Assert-Notice (Wait-NoticeDate 30 ([DateTime]'2026-01-01 23:59:30') -Measure) 31000 '자정 30초 전은 자정 1초 뒤까지'
    Assert-Notice (Wait-NoticeDate 30 ([DateTime]'2026-01-02 00:00:00') -Measure) 0 '자정은 기다리지 않음'
    # 계산만: 합성 UIA 시험은 창이 닫히는 23:59보다 1분 앞부터 피합니다.
    Assert-Notice (Wait-NoticeDate 120 ([DateTime]'2026-01-01 23:57:59.999') -Measure) 0 'UIA 대기 범위 바로 앞'
    Assert-Notice (Wait-NoticeDate 120 ([DateTime]'2026-01-01 23:58:00') -Measure) 121000 'UIA 대기 범위 시작'
    Assert-Notice (Wait-NoticeDate 120 ([DateTime]'2026-01-01 23:58:30') -Measure) 91000 '23:58:30은 자정 뒤까지 대기'
    Assert-Notice (Wait-NoticeDate 120 ([DateTime]'2026-01-01 23:59:02') -Measure) 59000 '23:59:02는 자정 뒤까지 대기'
    Assert-Notice (Wait-NoticeDate 120 ([DateTime]'2026-01-01 23:59:30') -Measure) 31000 '23:59:30은 자정 뒤까지 대기'
    Assert-Notice (Wait-NoticeDate 120 ([DateTime]'2026-01-02 00:00:10') -Measure) 0 '00:00:10에는 바로 실행'
    # 실제 시각이 들 수 없는 1분 창(지금 시와 3시간 떨어진 시)을 고릅니다. 고정 시각이 그 창 안이면 실제 시각과 관계없이 준비됨.
    $farHour = ([DateTime]::Now.Hour + 3) % 24
    $farWindow = '{0:00}:00-{0:00}:01' -f $farHour
    $case = New-TestCase
    $case.Settings.notice_hours = $farWindow
    Write-TestJson $case.Paths.Settings $case.Settings
    $list = New-TestList $case
    Set-NoticeClock ('{0:00}:00:30' -f $farHour)
    $null = Invoke-TestNotice $case $list
    # 반대 시험: 고정 시각이 창 끝(끝 시각 포함)이나 창 앞이면 막힘
    foreach ($outsideClock in @(('{0:00}:01:00' -f $farHour), ('{0:00}:59:59' -f (($farHour + 23) % 24)), ('{0:00}:01:30' -f $farHour))) {
        Set-NoticeClock $outsideClock
        $null = Invoke-TestNotice $case $list -Result not_ready -Reason outside_hours -Code 1
    }
    # 반대 시험: 시각 값이 HH:mm:ss 꼴이 아니면 무시하고 실제 시각(창 밖)을 씀
    foreach ($badClock in @(('{0:00}:00' -f $farHour), ('{0:00}:00:30 ' -f $farHour), '24:00:30', ('{0:00}:00:30.5' -f $farHour))) {
        Set-NoticeClock $badClock
        $null = Invoke-TestNotice $case $list -Result not_ready -Reason outside_hours -Code 1
    }
    # 반대 시험: 방 목록에 실제 발신 어댑터(uia) 방이 하나라도 있으면 시험 시각을 쓰지 않음(목록에 없는 방이어도)
    Set-NoticeClock ('{0:00}:00:30' -f $farHour)
    $realRoom = [ordered]@{ name = '○○센터 합성 실제 방'; members = 24; adapter = 'uia'; notice = $false; intake = $false }
    $case.Settings.rooms = @($case.Rooms) + @($realRoom)
    Write-TestJson $case.Paths.Settings $case.Settings
    $null = Invoke-TestNotice $case $list -Result not_ready -Reason outside_hours -Code 1
    Assert-Notice (Read-KakaoNoticeSettings (Read-KakaoSettings $case.Paths)).TestClock $null '실제 발신 어댑터가 있으면 시험 시각 없음'
    $case.Settings.rooms = @($case.Rooms)
    Write-TestJson $case.Paths.Settings $case.Settings
    $policy = Read-KakaoNoticeSettings (Read-KakaoSettings $case.Paths)
    Assert-Notice ([string]$policy.TestClock) ('{0:00}:00:30' -f $farHour) '모의 방만이면 시험 시각 있음'
    # 버튼 직전 재검사(모의가 아닌 어댑터)는 시험 시각이 있어도 실제 시각만 봄
    Assert-Notice (Get-KakaoNoticeGlobalBlock $policy ([DateTimeOffset]::Now) $true) 'outside_hours' '실제 어댑터 버튼 직전은 실제 시각'
    Assert-Notice (Get-KakaoNoticeGlobalBlock $policy ([DateTimeOffset]::Now)) $null '모의 경로는 시험 시각'
    $permit = [pscustomobject]@{ adapter = 'uia' }
    Assert-Notice (Get-KakaoNoticeGlobalBlock $policy ([DateTimeOffset]::Now) (-not [string]::Equals([string]$permit.adapter, 'fake', [StringComparison]::Ordinal))) 'outside_hours' '버튼 직전 판정식(uia)'
    # 환경 변수가 없으면 실제 시각(창 밖)
    Set-NoticeClock $null
    Assert-Notice (Read-KakaoNoticeSettings (Read-KakaoSettings $case.Paths)).TestClock $null '환경 변수가 없으면 시험 시각 없음'
    $null = Invoke-TestNotice $case $list -Result not_ready -Reason outside_hours -Code 1
    Set-NoticeClock '23:58:55'

    $script:group = 'K8'
    # K8 은 「오늘」 발신 기록으로 하루 상한을 봅니다. 기록을 만든 뒤 자정을 넘지 않게 미리 기다립니다.
    Wait-NoticeDate 30
    $case = New-TestCase 5
    Initialize-KakaoSendHistory $case.Paths
    for ($n = 0; $n -lt 4; $n++) { Add-KakaoSendRecord $case.Paths (New-TestRecord $case 1) }
    $check = Invoke-TestNotice $case (New-TestList $case) -Result not_ready -Code 1
    Assert-Notice $check.items[0].reason 'daily_limit_room' '한 방 하루 4건 상한'
    for ($room = 2; $room -le 5; $room++) {
        $count = 4
        if ($room -eq 5) { $count = 3 }
        for ($n = 0; $n -lt $count; $n++) { Add-KakaoSendRecord $case.Paths (New-TestRecord $case $room) }
    }
    $case.Rooms[0].notice_daily_limit = 5
    Write-TestJson $case.Paths.Settings $case.Settings
    $check = Invoke-TestNotice $case (New-TestList $case @(5, 1)) -Result not_ready -Code 1
    Assert-Notice $check.items[0].status 'ready' '오늘 19건이면 1번은 가능'
    Assert-Notice $check.items[1].reason 'daily_limit_total' '목록에서 앞 방 발신을 포함하면 상한'
    $null = Invoke-TestNotice $case (New-TestList $case @(5)) -Mode Send -Result all_sent
    $check = Invoke-TestNotice $case (New-TestList $case) -Result not_ready -Code 1
    Assert-Notice $check.items[0].reason 'daily_limit_total' 'PC 하루 20건 상한'
    $case = New-TestCase
    Initialize-KakaoSendHistory $case.Paths
    for ($n = 0; $n -lt 4; $n++) {
        Add-KakaoSendRecord $case.Paths (New-TestRecord $case 1 -Time ([DateTimeOffset]::Now.AddDays(-1)))
    }
    $null = Invoke-TestNotice $case (New-TestList $case)

    $script:group = 'K9/K10'
    foreach ($failure in @(
        @{ Fields = @{ precheck_fail_after = 2 }; Status = 'not_sent'; Reason = 'room_window_missing'; Rows = 2 },
        @{ Fields = @{ unknown_send_result = $true }; Status = 'send_unconfirmed'; Reason = 'send_unconfirmed'; Rows = 4 }
    )) {
        $case = New-TestCase
        $list = New-TestList $case @(1, 2, 3)
        Set-TestScreen $case 2 $failure.Fields
        $sent = Invoke-TestNotice $case $list -Mode Send -Result stopped -Code 1
        Assert-Notice (($sent.items.status) -join ',') "simulated,$($failure.Status),not_attempted" '둘째 방 실패 뒤 셋째 방 미시도'
        Assert-Notice $sent.items[1].reason $failure.Reason '둘째 방 실패 이유'
        Assert-Notice $sent.items[2].reason 'stopped_before' '셋째 방 종료 이유'
        Assert-Notice @(Get-TestHistory $case).Count $failure.Rows '예약과 발신 결과 행 수'
        Assert-Notice ((Read-KakaoJson $sent.result_file).items[2].time) $null '미시도 항목 시각 없음'
        $null = Invoke-TestNotice $case $list -Result rejected -Reason list_already_used -Code 2
    }

    $script:group = 'K9 설정과 초안이 바뀐 경우'
    $case = New-TestCase
    $list = New-TestList $case @(1, 2)
    $secondDraft = Join-Path $list.Folder $list.Data.items[1].file
    function Start-Sleep {
        param([int]$Seconds)
        Write-KakaoAtomic "$secondDraft.seconds" ([string]$Seconds)
        Write-KakaoAtomic $secondDraft '둘째 방 초안 변경'
    }
    try { $sent = Invoke-TestNotice $case $list -Mode Send -Result stopped -Code 1 }
    finally { Remove-Item Function:Start-Sleep }
    Assert-Notice ([int][IO.File]::ReadAllText("$secondDraft.seconds")) 3 '발신 사이 3초 대기'
    Assert-Notice $sent.items[0].status 'simulated' '첫 방은 발신됨'
    Assert-Notice $sent.items[1].reason 'configuration_changed' '둘째 방 초안이 바뀌면 발신 중단'
    Assert-Notice @(Get-TestHistory $case).Count 2 '바뀐 초안에는 발신 예약 없음'

    $script:group = 'K11/K12'
    $case = New-TestCase
    $list = New-TestList $case
    $null = Invoke-TestNotice $case $list
    $historyFile = Join-Path $case.Paths.State 'sent.jsonl'
    $marker = Join-Path $case.Paths.State 'send-initialized.json'
    Assert-Notice ([IO.File]::Exists($historyFile)) $true '공지만으로 새 발신 기록부 초기화'
    $ledger = Read-KakaoJson $marker
    $ledger.clock_blocked = $true
    Write-TestJson $marker $ledger
    $null = Invoke-TestNotice $case $list -Result rejected -Reason clock_changed -Code 2
    Write-KakaoAtomic $historyFile '손상'
    $null = Invoke-TestNotice $case $list -Result rejected -Reason send_history_invalid -Code 2
    foreach ($trace in @('notice-send-log.jsonl', 'members-confirm.jsonl', '보낸결과')) {
        $case = New-TestCase
        $list = New-TestList $case
        $null = Invoke-TestNotice $case $list -Mode Send -Result all_sent
        $saved = "보낸결과_$($list.Data.list_id).json"
        $logs = @('notice-send-log.jsonl', 'members-confirm.jsonl')
        if ($trace -ceq 'members-confirm.jsonl') { Write-KakaoAtomic (Join-Path $case.Paths.State $trace) '{}' }
        foreach ($name in $logs) {
            if ($trace -cne $name) { [IO.File]::Delete((Join-Path $case.Paths.State $name)) }
        }
        if ($trace -cne '보낸결과') { [IO.File]::Delete((Join-Path $list.Folder $saved)) }
        [IO.File]::Delete((Join-Path $case.Paths.State 'sent.jsonl'))
        [IO.File]::Delete((Join-Path $case.Paths.State 'send-initialized.json'))
        $null = Invoke-TestNotice $case (New-TestList $case) -Result rejected -Reason send_history_invalid -Code 2
    }
    $case = New-TestCase
    $list = New-TestList $case
    $lock = Enter-KakaoLock $case.Paths
    try { $null = Invoke-TestNotice $case $list -Result rejected -Reason lock_busy -Code 2 }
    finally { $lock.Dispose() }

    $script:group = 'K13'
    $case = New-TestCase
    $fake = Join-Path $scripts 'adapters/fake/send.ps1'
    $inputPath = Join-Path $case.Work $case.Rooms[0].input_file
    $argsForSend = @{ WorkDir = $case.Work; Room = $case.Rooms[0].name; ExpectMembers = 24; InputPath = $inputPath }
    $receipt = ConvertFrom-KakaoJson (& $fake @argsForSend -Text '일회용 허가가 없는 글')
    Assert-Notice $receipt.evidence 'send_reservation_rejected' '어댑터 직접 발신 차단'
    Initialize-KakaoSendHistory $case.Paths
    $permitDir = Join-Path $case.Paths.State 'send-reservations'
    $null = [IO.Directory]::CreateDirectory($permitDir)
    $gateLock = Enter-KakaoLock $case.Paths
    try {
        foreach ($scenario in @(
            @{ Name = 'valid'; Kind = 'notice'; Text = '정상 공지'; Expected = 'fake_simulated_receipt' },
            @{ Name = 'expired'; Kind = 'notice'; Text = '만료 공지'; Expected = 'send_reservation_rejected' },
            @{ Name = 'batch'; Kind = 'notice'; Text = '공지'; Expected = 'send_reservation_rejected' },
            @{ Name = 'notice_prefix'; Kind = 'notice'; Text = '[AI가 답변드립니다] 첫 줄'; Expected = 'text_rule_rejected' },
            @{ Name = 'auto_prefix'; Kind = 'auto_reply'; Text = '고정 표시를 뺀 문구'; Expected = 'text_rule_rejected' },
            @{ Name = 'dead_process'; Kind = 'notice'; Text = '끝난 합성 관문의 글'; Expected = 'send_reservation_rejected' },
            @{ Name = 'changed_text'; Kind = 'notice'; Text = '기록과 다른 글'; Expected = 'send_reservation_rejected' },
            @{ Name = 'changed_kind'; Kind = 'auto_reply'; Text = '공지처럼 보이는 문구'; Expected = 'send_reservation_rejected' },
            @{ Name = 'changed_kind'; Kind = 'notice'; Text = "[AI가 답변드립니다]`n답장"; Expected = 'send_reservation_rejected' }
        )) {
            $record = New-TestRecord $case 1 $scenario.Text $scenario.Kind
            if ($scenario.Name -ceq 'changed_text') { $record.text = '기록에 있는 글' }
            if ($scenario.Name -ceq 'valid') {
                $proofList = New-TestList $case -Text $scenario.Text
                $record.list_id = $proofList.Data.list_id
            }
            $batchId = [Guid]::NewGuid().ToString('N')
            $day = [DateTime]::Now.ToString('yyyy-MM-dd')
            $record.batch_id = $batchId
            $record.reply_text = $scenario.Text
            $now = [DateTimeOffset]::Now
            Write-TestJson (Join-Path $case.Paths.State 'current-intake.json') @{
                batch_id = $batchId; day = $day; created_at = $now.ToString('o'); new_hashes = @($record.message_hash)
            }
            $record.gate_pid = $PID
            $record.gate_started_at = Get-KakaoProcessStart $PID
            if ($scenario.Name -ceq 'dead_process') { $record.gate_pid = [int]::MaxValue }
            Add-KakaoSendRecord $case.Paths $record
            $issuer = $now
            if ($scenario.Name -ceq 'expired') { $issuer = $now.AddMinutes(-3) }
            $permit = [ordered]@{
                gate_pid = $record.gate_pid; gate_started_at = $record.gate_started_at
                kind = $scenario.Kind; id = $record.reservation_id; room = $record.room; work_dir = $case.Work
                adapter = 'fake'; members = 24; list_id = $record.list_id; item = $record.item
                batch_id = $batchId; day = $day; message_hash = $record.message_hash
                text_sha256 = Get-KakaoHash $record.room '' '' $scenario.Text 'send-reservation'
                created_at = $issuer.ToString('o'); expires_at = $issuer.AddMinutes(2).ToString('o')
            }
            if ($scenario.Name -ceq 'valid') {
                $permit.snapshot = @{
                    list_format = $proofList.Data.format; dir = $proofList.Data.dir
                    review_key = $proofList.Data.review_key; list_id = $proofList.Data.list_id
                    list_sha256 = Get-KakaoFileHash $proofList.Path; basis_files = $proofList.Data.basis_files
                    previous_selections = $proofList.Data.previous_selections
                    files = @(
                        @{ path = $proofList.Relative; sha256 = Get-KakaoFileHash $proofList.Path }
                        @{ path = "$($proofList.Data.dir)/초안묶음.json"; sha256 = $proofList.Data.draft_manifest_sha256 }
                        @{ path = "$($proofList.Data.dir)/$($proofList.Data.items[0].file)"; sha256 = $proofList.Data.items[0].file_sha256 }
                    )
                }
                $permit.review_item = $proofList.Data.items[0]
                $permit.config_sha256 = Get-KakaoNoticeConfigHash $case.Paths
                $permit.privacy_sha256 = Get-KakaoNoticePrivacyHash $case.Paths
            }
            if ($scenario.Name -ceq 'changed_kind') {
                if ($scenario.Kind -ceq 'notice') { $permit.kind = 'auto_reply' }
                else { $permit.kind = 'notice' }
            }
            Write-TestJson (Join-Path $permitDir ($record.reservation_id + '.json')) $permit
            $batch = ''
            if ($permit.kind -ceq 'auto_reply' -or $scenario.Name -ceq 'batch') { $batch = $batchId }
            $receipt = ConvertFrom-KakaoJson (& $fake @argsForSend -ReservationId $record.reservation_id -BatchId $batch -Text $scenario.Text)
            Assert-Notice $receipt.evidence $scenario.Expected $scenario.Name
            if ($scenario.Name -ceq 'valid') {
                $receipt = ConvertFrom-KakaoJson (& $fake @argsForSend -ReservationId $record.reservation_id -Text $scenario.Text)
                Assert-Notice $receipt.evidence 'send_reservation_rejected' '같은 허가 재사용 차단'
            }
            if ($scenario.Expected -ceq 'send_reservation_rejected') {
                Assert-Notice ([IO.File]::Exists((Join-Path $permitDir ($record.reservation_id + '.used.json')))) $false '불일치 허가 소모 안 함'
            }
        }
    } finally { $gateLock.Dispose() }
    $stillRunning = [pscustomobject]@{
        gate_pid = $PID; gate_started_at = Get-KakaoProcessStart $PID; work_dir = $case.Work
        expires_at = [DateTimeOffset]::UtcNow.AddMinutes(2).ToString('o')
    }
    Assert-Notice (Test-KakaoPermitActive $stillRunning) $false '콘솔이 살아 있어도 관문 잠금이 풀리면 거부'

    $script:group = 'K14/K6'
    $case = New-TestCase
    $list = New-TestList $case
    Initialize-KakaoSendHistory $case.Paths
    $legacy = New-TestRecord $case 1 $list.Data.items[0].text 'auto_reply'
    $legacy.Remove('kind')
    Add-KakaoSendRecord $case.Paths $legacy
    Assert-Notice (Read-KakaoSendLedger $case.Paths).reason 'ok' '종류 없는 옛 발신 행 읽기'
    $null = Invoke-TestNotice $case $list
    # 실제 자동 답장 관문을 통과할 합성 질문과 공지 근거를 마련한다.
    $case.Settings.auto_reply_enabled = $true
    $case.Rooms[0].auto_reply = $true
    $case.Rooms[0].hourly_limit = 2
    Write-TestJson $case.Paths.Settings $case.Settings
    Write-TestJson $case.Paths.Local @{ test_mode = $false }
    $now = [DateTimeOffset]::Now
    $fence = [string][char]96 * 3
    $meta = @{ id = 'notice'; approved = $true; valid_from = $now.AddHours(-2).ToString('o'); valid_until = $now.AddHours(3).ToString('o') }
    $null = [IO.Directory]::CreateDirectory((Join-Path $case.Work '지식'))
    Write-KakaoAtomic (Join-Path $case.Work '지식/공지.md') "$($fence)kakao-notice-json`n$(ConvertTo-Json -InputObject $meta -Compress)`n$fence`n`n장소: ○○센터 본관`n"
    $rule = @{
        id = 'place'; approved = $true; type = 'place'; room = $case.Rooms[0].name; questions = @('장소가 어디인가요?')
        answer = @{ value = '○○센터 본관' }; notice_file = '지식/공지.md'; notice_id = 'notice'; notice_line_number = 5
        notice_line = '장소: ○○센터 본관'; reply_template = '{공지원문}'
        valid_from = $now.AddHours(-1).ToString('o'); valid_until = $now.AddHours(2).ToString('o')
    }
    Write-KakaoAtomic $case.Paths.Rules "$($fence)kakao-auto-reply-json`n$(ConvertTo-Json -InputObject @{ rules = @($rule) } -Depth 10)`n$fence`n"
    $question = @{ room = $case.Rooms[0].name; sender = '홍길동'; time = $now.ToString('o'); text = '장소가 어디인가요?'; raw_id = 'question'; message_type = 'user' }
    $seen = @{ room = $case.Rooms[0].name; members = 25 }
    Set-TestScreen $case 1 @{ observed = @($seen); messages = @($question) }
    $null = Invoke-TestMembers $case 25
    $batch = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work -Since $now.AddMinutes(-1).ToString('o'))
    $noticeRecord = New-TestRecord $case 1
    $noticeRecord.message_hash = $batch.new_hashes[0]
    Add-KakaoSendRecord $case.Paths $noticeRecord
    $replyArgs = @{
        WorkDir = $case.Work; Day = $batch.day; BatchId = $batch.batch_id
        MessageHash = $batch.new_hashes[0]; RuleId = 'place'
    }
    $reply = ConvertFrom-KakaoJson (& (Join-Path $scripts 'send-guarded.ps1') @replyArgs)
    Assert-Notice $reply.result 'room_mismatch' '공지용 인원 확인을 자동 답장에 쓰지 않음'
    Set-TestScreen $case 1 @{ messages = @($question) }
    $reply = ConvertFrom-KakaoJson (& (Join-Path $scripts 'send-guarded.ps1') @replyArgs)
    Assert-Notice $reply.result 'simulated' '공지 예약이 자동 답장 상한과 중복을 차단하지 않음'

    $script:group = 'K15'
    $case = New-TestCase
    $case.Settings.notice_max_chars = 2000
    Write-TestJson $case.Paths.Settings $case.Settings
    $emoji = "😀 ❤️ 👨‍👩‍👧 🇰🇷`n`n  두 칸 들여쓰기`t둘째 칸"
    $text = $emoji + "`n" + ('가' * (1999 - $emoji.Length))
    $list = New-TestList $case @(1) $text
    Assert-Notice $text.Length 2000 'UTF-16 단위 글자 수'
    $null = Invoke-TestNotice $case $list -Mode Send -Result all_sent
    $sent = Read-KakaoJson (Join-Path $case.Work $case.Rooms[0].input_file)
    Assert-Notice $sent.own_texts[0] $text '모의 발신에서 줄바꿈, 이모지, 들여쓰기 보존'
    foreach ($value in @(([string][char]1), ([string][char]0x202E), ([string][char]0x2066), ([string][char]0x200B),
        ([string][char]0xFEFF), ([string][char]0xE000), ('가' * 2001))) {
        $null = Invoke-TestNotice $case (New-TestList $case @(1) "앞${value}뒤") -Result rejected -Reason text_invalid -Code 2
    }
    Assert-Notice (Test-KakaoNoticeText ([string][char]0xD800)) $false '짝 없는 서로게이트 차단'
    Assert-Notice (Test-KakaoNoticeText ([char]::ConvertFromUtf32(0xF0000))) $false '보조 평면 사용자 정의 영역 차단'
    Assert-Notice (Test-KakaoNoticeText ([char]::ConvertFromUtf32(0xE0067))) $true '이모지 태그 허용'
    Assert-Notice (Test-KakaoNoticeText ([char]::ConvertFromUtf32(0x1FAFF))) $true '미할당 문자 허용'
    $case.Settings.notice_max_chars = 100
    Write-TestJson $case.Paths.Settings $case.Settings
    $check = Invoke-TestNotice $case (New-TestList $case @(1) ('가' * 101)) -Result not_ready -Code 1
    Assert-Notice $check.items[0].reason 'text_too_long' '기관 상한 적용'

    $script:group = 'K16/K17'
    foreach ($variant in @('duplicate', 'missing', 'low', 'type', 'hours', 'intake')) {
        $case = New-TestCase
        switch ($variant) {
            'duplicate' { $case.Rooms[1].notice_name = $case.Rooms[0].notice_name }
            'missing' { $case.Rooms[0].Remove('notice_name') }
            'low' { $case.Settings.notice_max_chars = 99 }
            'type' { $case.Settings.notice_max_chars = '1500' }
            'hours' { $case.Settings.notice_hours = '22:00-06:00' }
            'intake' { $case.Rooms[0].intake = 'false' }
        }
        Write-TestJson $case.Paths.Settings $case.Settings
        $rejected = $false
        try { $null = Read-KakaoSettings $case.Paths } catch { $rejected = $true }
        Assert-Notice $rejected $true "설정 검증 $variant"
    }
    $case = New-TestCase 1
    $old = @{ rooms = @(@{ name = '○○센터 기존 방'; members = 3 }) }
    Write-TestJson $case.Paths.Settings $old
    $oldSettings = Read-KakaoSettings $case.Paths
    Assert-Notice (Get-KakaoFlag $oldSettings.rooms[0] 'intake' $true) $true '옛 방 목록 기본값'
    Assert-Notice (Read-KakaoNoticeSettings $oldSettings).Enabled $false '옛 방 목록은 공지 꺼짐'
    $case.Rooms[0].intake = $false
    $case.Rooms[0].adapter = 'uia'
    Write-TestJson $case.Paths.Settings $case.Settings
    $batch = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work)
    Assert-Notice @($batch.rooms).Count 0 '공지 전용 방을 정리하지 않음'
    Assert-Notice $batch.new_count 0 '공지 전용 방의 글이나 답장 후보 없음'
    Assert-Notice ($batch.notice -like '등록된 방 없음*') $true '수집 대상이 없다는 안내'
    & (Join-Path $scripts 'collector-run.ps1') -WorkDir $case.Work
    Assert-Notice ([IO.File]::Exists((Join-Path $case.Paths.State 'uia-inbox.json'))) $false '공지 전용 방 수집기 미접근'

    $script:group = 'UIA 읽기 전용 점검'
    $uiaScripts = Join-Path $root 'uia-scripts'
    $uia = Join-Path $uiaScripts 'adapters/uia'
    [void][IO.Directory]::CreateDirectory((Split-Path $uia))
    Copy-Item -LiteralPath (Join-Path $scripts 'common.ps1') -Destination $uiaScripts
    Copy-Item -LiteralPath (Join-Path $scripts 'adapters/uia') -Destination $uia -Recurse
    $bomUtf8 = New-Object Text.UTF8Encoding($true)
    [IO.File]::WriteAllText((Join-Path $uia 'window.ps1'), @'
if (-not ('Windows.Automation.ControlType' -as [type])) {
    Add-Type 'namespace Windows.Automation { public static class ControlType { public static int Edit = 1; public static int Button = 2; } public static class InvokePattern { public static int Pattern = 3; } }'
}
function Get-KakaoUiaRoom {
    param([string]$Room)
    $edit = [pscustomobject]@{ Current = [pscustomobject]@{ ControlType = [Windows.Automation.ControlType]::Edit } }
    $button = [pscustomobject]@{ Current = [pscustomobject]@{
        ControlType = [Windows.Automation.ControlType]::Button; Name = '전송'; IsEnabled = $global:NoticeTestSendButton -cne 'disabled'
    } }
    $button | Add-Member ScriptMethod GetCurrentPattern {
        param($Pattern)
        if ($global:NoticeTestSendButton -ceq 'unsupported') { throw '합성 버튼은 전송할 수 없습니다.' }
        $invoke = [pscustomobject]@{}
        $invoke | Add-Member ScriptMethod Invoke { throw '점검에서 전송했습니다.' }
        return $invoke
    }
    $elements = @($edit)
    if ($global:NoticeTestSendButton -cne 'missing') { $elements += $button }
    if ($global:NoticeTestSendButton -ceq 'duplicate') { $elements += $button }
    [pscustomobject]@{ room = $Room; members = 24; elements = $elements }
}
function Get-KakaoUiaValuePattern {
    param($Element)
    $value = [pscustomobject]@{ Current = [pscustomobject]@{ IsReadOnly = $false; Value = '쓰던 글' } }
    $value | Add-Member ScriptMethod SetValue { throw '입력칸을 수정했습니다.' }
    return $value
}
function Get-KakaoUiaRows {
    param($Target)
    [pscustomobject]@{ message_type = 'self'; text = "합성 공지 😀`r`n둘째 줄" }
    [pscustomobject]@{ message_type = 'user'; text = '다른 사람이 쓴 글' }
}
'@, $bomUtf8)
    $global:NoticeTestSendButton = 'ready'
    $precheck = Join-Path $uia 'precheck.ps1'
    $view = ConvertFrom-KakaoJson (& $precheck -Room '○○센터 합성 방' -ExpectMembers 24 -Text "합성 공지 😀`n둘째 줄")
    Assert-Notice $view.success $true '화면 읽기 전용 점검 성공'
    Assert-Notice $view.input_empty $false '쓰던 글을 읽기만 함'
    Assert-Notice $view.send_ready $true '전송 버튼 상태만 확인'
    Assert-Notice $view.same_text_visible $true '줄바꿈을 맞춘 내 글 확인'
    foreach ($variant in @('missing', 'duplicate', 'disabled', 'unsupported')) {
        $global:NoticeTestSendButton = $variant
        $view = ConvertFrom-KakaoJson (& $precheck -Room '○○센터 합성 방' -ExpectMembers 24 -Text '합성 글')
        $exists = $variant -cin @('disabled', 'unsupported')
        Assert-Notice $view.send_ready $exists "유일한 버튼 존재 $variant"
        if ($exists) { Assert-Notice $view.send_enabled ($variant -cne 'disabled') "버튼 활성 기록 $variant" }
    }
    $global:NoticeTestSendButton = 'ready'
    $view = ConvertFrom-KakaoJson (& $precheck -Room '○○센터 합성 방' -ExpectMembers 24 -Text '다른 사람이 쓴 글')
    Assert-Notice $view.same_text_visible $false '다른 사람의 글은 중복에서 제외'
    Remove-Variable NoticeTestSendButton -Scope Global

    $script:group = 'UIA 실제 관문과 합성 화면'
    $clone = Join-Path $root 'send-scripts'
    Copy-Item -LiteralPath $scripts -Destination $clone -Recurse
    $compose = Join-Path $clone 'adapters/uia/compose.ps1'
    [IO.File]::AppendAllText($compose, @'

function Start-Sleep { param($Milliseconds, $Seconds) }
$originalFileHash = ${function:Get-KakaoFileHash}
function Get-KakaoFileHash {
    param([string]$Path)
    $state = $global:NoticeComposeState
    if ($state.pattern_calls -eq 1 -and $Path -ceq $state.draft) { $state.checked_final_file = $true }
    & $originalFileHash $Path
}
function Get-KakaoUiaRoom {
    param($Room)
    $state = $global:NoticeComposeState
    $handle = 1
    $members = 24
    if ($state.invoke_calls -gt 0 -and $state.variant -ceq 'wrong_window') { $handle = 2 }
    if ($state.set_calls -eq 1 -and $state.variant -ceq 'members_during_input') { $members++ }
    if ($state.checked_final_file -and $state.variant -ceq 'members_during_final_policy') { $members++ }
    if ($state.checked_final_file -and $state.variant -ceq 'window_during_final_policy') { $handle = 2 }
    [pscustomobject]@{ room = $Room; members = $members; handle = $handle }
}
function Get-KakaoUiaRows {
    param($Target)
    $state = $global:NoticeComposeState
    if ($state.set_calls -eq 1 -and $state.mutations.ContainsKey($state.variant)) {
        & $state.mutations[$state.variant] $state
    }
    if ($state.variant -cin @('existing_prefix','prefix','prefix_lost_anchor','prefix_unrelated','prefix_twice','prefix_short','prefix_mismatch','prefix_no_marker','prefix_nonempty','wrong_window','prefix_other')) {
        if ($state.invoke_calls -eq 0 -or $state.variant -cne 'prefix_lost_anchor') {
            [pscustomobject]@{ message_type = 'self'; text = '예전 글'; raw_id = ('a' * 64); full_view = $false }
        }
        if ($state.invoke_calls -gt 0 -or $state.variant -ceq 'existing_prefix') {
            $text = $state.text.Substring(0, 503)
            if ($state.variant -ceq 'prefix_short') { $text = $state.text.Substring(0, 399) }
            if ($state.variant -ceq 'prefix_mismatch') { $text = $text.Substring(0, 502) + '!' }
            $type = if ($state.variant -ceq 'prefix_other') { 'user' } else { 'self' }
            $row = [pscustomobject]@{
                message_type = $type; text = $text.Replace("`n", "`r`n"); raw_id = ('b' * 64)
                full_view = $state.variant -cne 'prefix_no_marker'
            }
            $row
            if ($state.variant -ceq 'prefix_twice') { $row }
            if ($state.variant -ceq 'prefix_unrelated') {
                [pscustomobject]@{ message_type = 'self'; text = '또 다른 글'; raw_id = ('c' * 64); full_view = $false }
            }
        }
    }
}
function Get-KakaoUiaInput {
    param($Target)
    $state = $global:NoticeComposeState
    if ($state.variant -ceq 'staff_edit' -and $state.set_calls -eq 1) {
        $state.edit.Current.Value = '직원이 새로 쓰는 글'
    }
    $state.edit
}
function Get-KakaoUiaSendButton {
    param($Target)
    $state = $global:NoticeComposeState
    [pscustomobject]@{ Current = [pscustomobject]@{
        IsEnabled = $state.edit.Current.Value -cne '' -and $state.variant -cne 'disabled'
    } }
}
function Get-KakaoUiaSendPattern {
    param($Button)
    if (-not $Button.Current.IsEnabled) { throw '비활성 버튼에 접근했습니다.' }
    $global:NoticeComposeState.pattern_calls++
    $invoke = [pscustomobject]@{}
    $invoke | Add-Member ScriptMethod Invoke {
        $global:NoticeComposeState.invoke_calls++
        if ($global:NoticeComposeState.variant -ceq 'invoke_exception') { throw '누른 뒤에 결과를 확인할 수 없습니다.' }
        if ($global:NoticeComposeState.variant -cne 'prefix_nonempty') { $global:NoticeComposeState.edit.Current.Value = '' }
    }
    $invoke
}
'@, $bomUtf8)
    $preinvokeCases = @{
        basis_during_input = 'draft_basis_changed'; manifest_during_input = 'configuration_changed'
        list_during_input = 'configuration_changed'; draft_during_input = 'configuration_changed'
        switch_during_input = 'org_notice_off'; room_off_during_input = 'room_notice_off'
        privacy_during_input = 'privacy_changed'; privacy_missing_during_input = 'privacy_unavailable'
        latest_during_input = 'list_superseded'; manual_during_input = 'manual_resend_required'
        members_during_input = 'members_changed'; members_during_final_policy = 'members_changed'
        window_during_final_policy = 'send_preinvoke_failed'
    }
    $mutations = @{
        basis_during_input = { param($State) [IO.File]::AppendAllText($State.basis, '바뀜') }
        manifest_during_input = { param($State) [IO.File]::AppendAllText($State.manifest, ' ') }
        list_during_input = { param($State) [IO.File]::AppendAllText($State.list, ' ') }
        draft_during_input = { param($State) [IO.File]::AppendAllText($State.draft, '바뀜') }
        switch_during_input = { param($State) $State.settings.notice_send_enabled = $false; Write-TestJson $State.settingsPath $State.settings }
        room_off_during_input = { param($State) $State.settings.rooms[0].notice = $false; Write-TestJson $State.settingsPath $State.settings }
        privacy_during_input = { param($State) Write-KakaoAtomic $State.privacy '합성 발송 금지' }
        privacy_missing_during_input = { param($State) [IO.File]::Delete($State.privacy) }
        latest_during_input = { param($State) [IO.File]::Delete($State.latest) }
        manual_during_input = { param($State) Write-TestJson $State.manualPath $State.manual }
    }
    foreach ($variant in @('disabled', 'changed', 'staff_edit', 'invoke_exception',
        'existing_prefix','prefix','prefix_lost_anchor','prefix_unrelated','prefix_twice','prefix_short','prefix_mismatch','prefix_no_marker','prefix_nonempty','wrong_window','prefix_other') + @($preinvokeCases.Keys)) {
        # UIA는 실제 시각을 씁니다. 느린 Windows에서도 한 사례의 준비부터 버튼 직전 검사까지 1분 여유를 둡니다.
        Wait-NoticeDate 120
        $case = New-TestCase 1
        $case.Rooms[0].adapter = 'uia'
        $case.Rooms[0].Remove('input_file')
        Write-TestJson $case.Paths.Settings $case.Settings
        $text = "[시험] 합성 공지`n" + ("줄 앞 공백  😀`n" * 125) + '끝'
        $list = New-TestList $case -Text $text
        $basisPath = '지식/공지/회차/합성.json'
        $basisFile = Join-Path $case.Work $basisPath
        $null = [IO.Directory]::CreateDirectory((Split-Path $basisFile))
        Write-TestJson $basisFile @{ sample = '기준' }
        $list.Data.basis_files += @(@{ path = $basisPath; sha256 = Get-KakaoFileHash $basisFile })
        Publish-TestList $list
        $edit = [pscustomobject]@{ Current = [pscustomobject]@{ Value = '' } }
        $edit | Add-Member ScriptMethod SetValue {
            param($Value)
            $state = $global:NoticeComposeState
            $state.set_calls++
            if ($Value -cne '' -and $state.variant -ceq 'changed') { $Value = '화면에서 바뀐 글' }
            $this.Current.Value = $Value
        }
        $global:NoticeComposeState = @{
            variant = $variant; edit = $edit; set_calls = 0; invoke_calls = 0; text = $text; mutations = $mutations
            pattern_calls = 0; checked_final_file = $false
            basis = $basisFile; manifest = Join-Path $list.Folder '초안묶음.json'; list = $list.Path
            draft = Join-Path $list.Folder $list.Data.items[0].file; latest = $list.Latest
            settings = $case.Settings; settingsPath = $case.Paths.Settings
            privacy = Join-Path $case.Work '기관설정/개인정보_규칙.md'
            manualPath = Join-Path $list.Folder '직접보냄.json'
            manual = @{ format = 'staff-notice-manual/1'; items = @(@{
                no = 1; target = $list.Data.items[0].target; room = $list.Data.items[0].room
                sha256 = $list.Data.items[0].text_sha256; marked_at = [DateTimeOffset]::Now.ToString('o')
            }) }
        }
        try {
            $splat = @{ WorkDir = $case.Work; ListPath = $list.Relative; ListSha256 = Get-KakaoFileHash $list.Path }
            $gate = Join-Path $clone 'notice-send.ps1'
            $check = ConvertFrom-KakaoJson (& $gate @splat -Mode Check -PrivacySha256 (Get-KakaoNoticePrivacyHash $case.Paths))
            if ($variant -ceq 'existing_prefix') {
                Assert-Notice $check.result 'not_ready' '보이는 접힌 글은 점검 단계에서 막음'
                Assert-Notice $check.items[0].reason 'same_text_visible' '접힌 글의 중복'
                Assert-Notice $global:NoticeComposeState.invoke_calls 0 '중복은 발신 없음'
                continue
            }
            Assert-Notice $check.result 'ready' "$variant 빈 입력칸 점검"
            Assert-Notice $check.items[0].adapter 'uia' "$variant 화면 어댑터 표기"
            Assert-Notice $check.items[0].room_evidence 'uia_exact_title_and_members' "$variant 창 제목과 인원 출처"
            Assert-Notice $global:NoticeComposeState.set_calls 0 "$variant 점검은 읽기 전용"
            $sent = ConvertFrom-KakaoJson (& $gate @splat -Mode Send -CheckId $check.check_id)
            $exitCode = $LASTEXITCODE
            if ($variant -ceq 'prefix') {
                Assert-Notice $exitCode 0 '긴 글 확인 성공'
                Assert-Notice $sent.result 'all_sent' '긴 글 완료'
                Assert-Notice $sent.items[0].status 'sent' '접힌 글 성공'
                Assert-Notice $sent.items[0].confirm 'prefix' '앞부분 확인 표식'
                Assert-Notice $sent.items[0].observed_chars 503 '보인 글자 수'
                $stored = Read-KakaoJson $sent.result_file
                Assert-Notice $stored.items[0].confirm 'prefix' '보낸 결과에 표식'
                Assert-Notice $stored.items[0].observed_chars 503 '보낸 결과에 글자 수'
                $ledger = @(Get-TestHistory $case)[-1]
                Assert-Notice $ledger.confirm 'prefix' '기록부에 표식'
                Assert-Notice $ledger.observed_chars 503 '기록부에 글자 수'
                Assert-Notice $global:NoticeComposeState.invoke_calls 1 '한 번만 보냄'
                continue
            }
            Assert-Notice $exitCode 1 "$variant 발신 중단 종료 코드"
            Assert-Notice $sent.result 'stopped' "$variant 목록 중단"
            $final = @(Get-TestHistory $case)[-1]
            if ($variant -ceq 'invoke_exception') {
                Assert-Notice $global:NoticeComposeState.invoke_calls 1 '누른 뒤 다시 누르지 않음'
                Assert-Notice $sent.items[0].status 'send_unconfirmed' '누른 뒤 결과는 불확실'
                Assert-Notice $edit.Current.Value $list.Data.items[0].text '미확인 발신 뒤 입력을 지우지 않음'
            } elseif ($variant.StartsWith('prefix_', [StringComparison]::Ordinal) -or $variant -ceq 'wrong_window') {
                Assert-Notice $global:NoticeComposeState.invoke_calls 1 '불확실한 결과에 재발신 없음'
                Assert-Notice $sent.items[0].status 'send_unconfirmed' "$variant 확인 불가"
            } else {
                $expectedReason = 'input_value_mismatch'
                if ($preinvokeCases.ContainsKey($variant)) { $expectedReason = $preinvokeCases[$variant] }
                if ($variant -ceq 'disabled') { $expectedReason = 'send_button_disabled' }
                Assert-Notice $sent.items[0].status 'not_sent' "$variant 보내지 않음"
                Assert-Notice $sent.items[0].reason $expectedReason "$variant 정확한 중단 이유"
                Assert-Notice $global:NoticeComposeState.invoke_calls 0 "$variant 전송 버튼을 누르지 않음"
                if ($variant -ceq 'staff_edit') {
                    Assert-Notice $edit.Current.Value '직원이 새로 쓰는 글' '바뀐 입력칸을 보존'
                    Assert-Notice $global:NoticeComposeState.set_calls 1 '직원 글을 지우지 않음'
                } elseif ($variant -cin @('members_during_input','members_during_final_policy','window_during_final_policy')) {
                    Assert-Notice $edit.Current.Value $text '인원이 달라진 창의 입력은 보존'
                    Assert-Notice $global:NoticeComposeState.set_calls 1 '창이나 인원이 바뀐 뒤 입력을 고치지 않음'
                    if ($variant.EndsWith('final_policy', [StringComparison]::Ordinal)) {
                        Assert-Notice $global:NoticeComposeState.checked_final_file $true '최종 파일 검사 도중에 바뀐 합성 화면'
                        Assert-Notice $global:NoticeComposeState.pattern_calls 1 '새 창 확인이 실패해 패턴을 다시 얻지 않음'
                        if ($variant -ceq 'members_during_final_policy') {
                            Assert-Notice $sent.items[0].members_seen 25 '바뀐 인원을 결과에 표시'
                        }
                    }
                } else {
                    Assert-Notice $edit.Current.Value '' "$variant 우리가 넣은 입력을 지움"
                    Assert-Notice $global:NoticeComposeState.set_calls 2 "$variant 쓰기와 지우기 각 한 번"
                }
            }
            Assert-Notice $final.result $sent.items[0].status "$variant 기록부와 결과 일치"
            Assert-Notice (Read-KakaoSendLedger $case.Paths).reason 'ok' "$variant 기록부 유효"
            $notice = Join-Path (Split-Path (Split-Path (Split-Path $PSScriptRoot))) 'modules/notice/skills/staff-notice-send/notice.ps1'
            $noticeHistory = ConvertFrom-KakaoJson (& $notice -WorkDir $case.Work -Action history)
            Assert-Notice $noticeHistory.rows[0].status $final.result "$variant 공지 이력과 기록부 일치"
        } finally { Remove-Variable NoticeComposeState -Scope Global }
    }

    $script:group = 'C3 방 사이 기준 변경'
    $case = New-TestCase 2
    $list = New-TestList $case @(1, 2)
    $basisPath = '지식/공지/회차/합성.json'
    $basisFile = Join-Path $case.Work $basisPath
    $null = [IO.Directory]::CreateDirectory((Split-Path $basisFile))
    Write-TestJson $basisFile @{ value = '기준' }
    $list.Data.basis_files += @(@{ path = $basisPath; sha256 = Get-KakaoFileHash $basisFile })
    Publish-TestList $list
    $clone = Join-Path $root 'basis-change-scripts'
    Copy-Item -LiteralPath $scripts -Destination $clone -Recurse
    $fakeSend = Join-Path $clone 'adapters/fake/send.ps1'
    # 첫 모의 발신은 그대로 하고, 두 번째 방 직전에 기준이 달라지게 한다.
    [IO.File]::AppendAllText($fakeSend, @'

[IO.File]::AppendAllText((Join-Path $WorkDir '지식/공지/회차/합성.json'), '바뀜')
'@, $bomUtf8)
    $gate = Join-Path $clone 'notice-send.ps1'
    $splat = @{ WorkDir = $case.Work; ListPath = $list.Relative; ListSha256 = Get-KakaoFileHash $list.Path }
    $check = ConvertFrom-KakaoJson (& $gate @splat -Mode Check -PrivacySha256 (Get-KakaoNoticePrivacyHash $case.Paths))
    Assert-Notice $check.result 'ready' '두 방 승인'
    $sent = ConvertFrom-KakaoJson (& $gate @splat -Mode Send -CheckId $check.check_id)
    Assert-Notice $sent.result 'stopped' '기준 변경으로 멈춤'
    Assert-Notice ($sent.items.status -join ',') 'simulated,not_sent' '첫 방만 모의 발신'
    Assert-Notice $sent.items[1].reason 'draft_basis_changed' '두 번째 방 기준 변경'
    Assert-Notice @(Get-TestHistory $case).Count 2 '두 번째 발신 예약도 없음'

    $script:group = 'C1/C2 일회용 공지 점검'
    $case = New-TestCase
    $list = New-TestList $case
    $null = Invoke-TestNotice $case $list -Mode Send -Result rejected -Reason check_missing -Code 2
    Write-TestJson $case.Paths.Local @{ test_mode = $true }
    $check = Invoke-TestNotice $case $list
    $receiptPath = Get-KakaoNoticeCheckPath $case.Paths $check.check_id
    $receipt = Read-KakaoJson $receiptPath
    Assert-Notice ($check.check_id -cmatch '\A[a-f0-9]{32}\z') $true '점검 번호 형식'
    Assert-Notice $check.items[0].text $list.Data.items[0].text '확인받을 글 전체'
    Assert-Notice $check.items[0].text_chars $list.Data.items[0].text.Length '글자 수'
    Assert-Notice $check.items[0].members_used 24 '확인받을 인원'
    Assert-Notice $receipt.items[0].text_sha256 $list.Data.items[0].text_sha256 '받은 글의 해시'
    Assert-Notice ((ConvertTo-KakaoTime $receipt.expires_at) - (ConvertTo-KakaoTime $receipt.created_at)).TotalMinutes 10 '영수증 유효 시간'
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId ('f' * 32) -Result rejected -Reason check_missing -Code 2
    $null = Invoke-TestNotice $case (New-TestList $case) -Mode Send -CheckId $check.check_id -Result rejected -Reason check_mismatch -Code 2

    $originalDraft = Join-Path $list.Folder $list.Data.items[0].file
    $bytes = [IO.File]::ReadAllBytes($originalDraft)
    Write-KakaoAtomic $originalDraft '점검 뒤 고친 글'
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason check_mismatch -Code 2
    [IO.File]::WriteAllBytes($originalDraft, $bytes)
    $settingsBytes = [IO.File]::ReadAllBytes($case.Paths.Settings)
    $case.Rooms[0].members = 25
    Write-TestJson $case.Paths.Settings $case.Settings
    Set-TestScreen $case 1
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason check_mismatch -Code 2
    [IO.File]::WriteAllBytes($case.Paths.Settings, $settingsBytes)
    $case.Rooms[0].members = 24
    Set-TestScreen $case 1
    $members = Invoke-TestMembers $case 24
    Assert-Notice $members.confirmation.evidence 'fake_simulated_confirmation' '모의 확인 기록 종류'
    Assert-Notice (Read-KakaoJsonLines (Join-Path $case.Paths.State 'members-confirm.jsonl')).adapter 'fake' '모의 확인 기록 출처'
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason check_mismatch -Code 2
    [IO.File]::Delete($case.Paths.Members)
    Write-TestJson $case.Paths.Local @{ test_mode = $false }
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason check_mismatch -Code 2
    Assert-Notice @(Get-TestHistory $case).Count 0 '점검 불일치 상태에서 예약 없음'
    Write-TestJson $case.Paths.Local @{ test_mode = $true }
    $stalePermitDir = Join-Path $case.Paths.State 'send-reservations'
    $null = [IO.Directory]::CreateDirectory($stalePermitDir)
    $stalePermit = Join-Path $stalePermitDir (('e' * 32) + '.json')
    Write-KakaoAtomic $stalePermit '{}'
    $sent = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result all_sent
    Assert-Notice $sent.items[0].status 'simulated' 'C15 PC 자동 답장 시험 모드와 공지 별도'
    Assert-Notice ([IO.File]::Exists($receiptPath)) $false '승인 소모 시 영수증 제거'
    Assert-Notice ([IO.File]::Exists($stalePermit)) $false 'C7 관문 시작 시 남은 허가 정리'
    Assert-Notice @(Get-ChildItem -LiteralPath $stalePermitDir -Filter '*.used.json').Count 1 '사용한 허가 기록 보존'
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason check_missing -Code 2

    $case = New-TestCase 2
    $list = New-TestList $case @(1, 2)
    $check = Invoke-TestNotice $case $list
    function Start-Sleep {
        param([int]$Seconds)
        Set-TestScreen $case 2 @{ observed = @(@{ room = $case.Rooms[1].name; members = 25 }) }
    }
    try { $sent = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result stopped -Code 1 }
    finally { Remove-Item Function:Start-Sleep }
    Assert-Notice $sent.items[0].status 'simulated' '먼저 확인을 통과한 방'
    Assert-Notice $sent.items[1].reason 'members_changed' '보내던 중 승인받은 인원 변경 차단'
    Assert-Notice @(Get-TestHistory $case).Count 2 '인원이 바뀐 방의 예약 없음'

    $script:group = 'C11 전송 버튼'
    $case = New-TestCase
    Set-TestScreen $case 1 @{ send_ready = $false }
    $check = Invoke-TestNotice $case (New-TestList $case) -Result not_ready -Code 1
    Assert-Notice $check.items[0].reason 'send_button_not_ready' '보낼 수 없는 버튼이면 점검 실패'
    Assert-Notice $check.check_id $null '미준비 방에 점검 영수증 없음'

    $script:group = 'C12 시간대 변경과 시계 복구'
    $case = New-TestCase
    $list = New-TestList $case
    $check = Invoke-TestNotice $case $list
    $marker = Join-Path $case.Paths.State 'send-initialized.json'
    $state = Read-KakaoJson $marker
    $state.clock.time_zone = '합성 이전 시간대'
    Write-TestJson $marker $state
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason clock_changed -Code 2
    $futureList = New-TestList $case
    $futureAt = [DateTimeOffset]::UtcNow.AddSeconds(1)
    $futureList.Data.created_at = $futureAt.ToString('o')
    $futureList.Data.expires_at = $futureAt.AddMinutes(30).ToString('o')
    Publish-TestList $futureList
    $null = & (Join-Path $scripts 'resume-auto-reply.ps1') -WorkDir $case.Work -ClockConfirmed -HistoryReviewed -ReviewNote '합성 시각과 기록 확인'
    $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason check_mismatch -Code 2
    $null = Invoke-TestNotice $case $list -Result rejected -Reason list_expired -Code 2
    Start-Sleep -Seconds 1
    $null = Invoke-TestNotice $case $futureList -Result rejected -Reason list_expired -Code 2
    $newList = New-TestList $case
    $newList.Data.created_at = [DateTimeOffset]::UtcNow.ToString('o')
    Publish-TestList $newList
    $null = Invoke-TestNotice $case $newList

    $script:group = 'C13 영수증과 로그 무결성'
    foreach ($variant in @('receipt_missing', 'receipt_changed', 'log_missing', 'log_changed', 'count_changed', 'expired')) {
        $case = New-TestCase
        $list = New-TestList $case
        $check = Invoke-TestNotice $case $list
        $receiptPath = Get-KakaoNoticeCheckPath $case.Paths $check.check_id
        $journal = Read-KakaoNoticeJournal $case.Paths
        $reason = 'send_history_invalid'
        switch ($variant) {
            'receipt_missing' { [IO.File]::Delete($receiptPath); $reason = 'check_missing' }
            'receipt_changed' { [IO.File]::AppendAllText($receiptPath, ' '); $reason = 'check_mismatch' }
            'log_missing' { [IO.File]::Delete($journal.File) }
            'log_changed' { [IO.File]::AppendAllText($journal.File, ' ') }
            'count_changed' {
                $journal.State.notice_log.count++
                Write-TestJson $journal.Marker $journal.State
            }
            'expired' {
                $receipt = Read-KakaoJson $receiptPath
                $receipt.check_id = [Guid]::NewGuid().ToString('N')
                $past = [DateTimeOffset]::UtcNow.AddMinutes(-11)
                $receipt.created_at = $past.ToString('o')
                $receipt.expires_at = $past.AddMinutes(10).ToString('o')
                $check.check_id = $receipt.check_id
                $receiptPath = Get-KakaoNoticeCheckPath $case.Paths $check.check_id
                Write-TestJson $receiptPath $receipt
                $event = $journal.Rows[-1]
                $event.check_id = $receipt.check_id
                $event.check_sha256 = Get-KakaoFileHash $receiptPath
                Add-KakaoNoticeJournal $case.Paths $event
                $reason = 'check_expired'
            }
        }
        $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason $reason -Code 2
        Assert-Notice @(Get-TestHistory $case).Count 0 "$variant 뒤 발신 예약 없음"
    }

    $script:group = 'C13 로그 쓰기 중단 복구'
    foreach ($applied in @($false, $true)) {
        $case = New-TestCase
        $list = New-TestList $case
        $check = Invoke-TestNotice $case $list
        $journal = Read-KakaoNoticeJournal $case.Paths
        $start = $journal.Rows[-1]
        $start.mode = 'Send'
        $start.phase = 'start'
        $text = $journal.Text + (ConvertTo-Json -InputObject $start -Depth 10 -Compress) + "`n"
        $pending = @{ count = $journal.Rows.Count + 1; sha256 = Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes($text)) }
        $journal.State | Add-Member -NotePropertyName notice_log_pending -NotePropertyValue $pending
        Write-TestJson $journal.Marker $journal.State
        if ($applied) {
            Write-KakaoAtomic $journal.File $text
            $null = Invoke-TestNotice $case $list -Result rejected -Reason list_already_used -Code 2
            $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result rejected -Reason check_missing -Code 2
            Assert-Notice ([IO.File]::Exists((Get-KakaoNoticeCheckPath $case.Paths $check.check_id))) $false '중단 뒤 남은 소모 영수증 정리'
            Assert-Notice @(Get-TestHistory $case).Count 0 '발신 로그만 남은 목록은 재발신하지 않음'
        } else {
            $null = Invoke-TestNotice $case $list -Mode Send -CheckId $check.check_id -Result all_sent
        }
        Assert-Notice ($null -eq (Get-KakaoField (Read-KakaoJson $journal.Marker) 'notice_log_pending')) $true '대조가 끝난 쓰기 기록 정리'
    }

    $script:group = 'C14 인원 확인 출처'
    $case = New-TestCase
    $null = Invoke-TestMembers $case 24
    $case.Rooms[0].adapter = 'uia'
    Write-TestJson $case.Paths.Settings $case.Settings
    # 실제 화면 접근 없이 확인 출처 차단을 판정한다.
    $confirmation = (Get-KakaoNoticeMembersFile $case.Paths).Rooms[0]
    Assert-Notice $confirmation.adapter 'fake' '시험 기록은 UIA 인원으로 사용할 수 없음'
    $case.Rooms[0].adapter = 'fake'
    Write-TestJson $case.Paths.Settings $case.Settings
    Write-TestJson $case.Paths.Members @{ format = 'staff-kakao-members/1'; rooms = @(@{
        room = $case.Rooms[0].name; members = 25; registered = 24
        confirmed_at = [DateTimeOffset]::UtcNow.ToString('o'); evidence = 'uia_exact_title_and_members'
    }) }
    $show = Invoke-TestMembers $case 0 -Action Show
    Assert-Notice $show.confirmation_used $false '실제와 모의를 구분 못 하는 옛 기록은 승인에 쓰지 않음'
    Assert-Notice $show.confirmation_reason 'confirmation_source_changed' '출처가 확인되지 않는 이유 표시'

    $script:group = 'C16 연결 태그'
    foreach ($tag in @(2415919130, 2415923226, 2415980570, 2147483681)) {
        Assert-Notice (Test-KakaoCloudReparseTag $tag) $true '같은 경로를 사용하는 클라우드 자리표시자 허용'
    }
    foreach ($tag in @(2684354563, 2684354572, 2147483660, 0)) {
        Assert-Notice (Test-KakaoCloudReparseTag $tag) $false '정션, 심볼릭 링크, 미확인 태그 거부'
    }

    $script:group = 'C19 등록 해제 방 대기 자료'
    $case = New-TestCase
    $case.Rooms[1].intake = $false
    $case.Settings.rooms = @($case.Rooms[0], $case.Rooms[1])
    Write-TestJson $case.Paths.Settings $case.Settings
    Initialize-KakaoSendHistory $case.Paths
    $pending = @(foreach ($room in $case.Rooms) {
        $row = [pscustomobject]@{ room = $room.name; adapter = 'fake'; sender = '홍길동'
            time = [DateTimeOffset]::UtcNow.ToString('o'); text = '중단 뒤 남은 합성 자료'; raw_id = 'pending'; message_type = 'user'
        }
        ConvertTo-KakaoMessage $row $room.name 'fake'
    })
    Write-TestJson (Join-Path $case.Paths.State 'pending-intake.json') @{
        day = [DateTime]::Now.ToString('yyyy-MM-dd'); messages = $pending; room_starts = @()
    }
    $batch = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work)
    Assert-Notice $batch.recovered_count 1 '등록되고 수집이 켜진 방만 복구'
    Assert-Notice $batch.new_hashes[0] $pending[0].message_hash '제외한 방은 답장 후보에 없음'
    Assert-Notice @(Read-KakaoJsonLines $batch.messages_path).Count 1 '제외한 방은 새 결과 파일에 없음'

    $script:group = 'K18'
    $case = New-TestCase
    $list = New-TestList $case
    $runner = Join-Path $root 'run-check.ps1'
    $ps1 = New-Object System.Text.UTF8Encoding($true)
    [IO.File]::WriteAllText($runner, @'
param($ScriptPath, $Work, $List, $Sha, $Privacy)
& $ScriptPath -WorkDir $Work -ListPath $List -ListSha256 $Sha -Mode Check -PrivacySha256 $Privacy
exit $LASTEXITCODE
'@, $ps1)
    $process = New-Object Diagnostics.Process
    try {
        $process.StartInfo.FileName = (Get-Process -Id $PID).Path
        $process.StartInfo.Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" "{1}" "{2}" "{3}" "{4}" "{5}"' -f
            $runner, (Join-Path $scripts 'notice-send.ps1'), $case.Work, $list.Relative, (Get-KakaoFileHash $list.Path), (Get-KakaoNoticePrivacyHash $case.Paths)
        $process.StartInfo.UseShellExecute = $false
        $process.StartInfo.RedirectStandardOutput = $true
        $null = $process.Start()
        $stream = New-Object IO.MemoryStream
        try {
            $process.StandardOutput.BaseStream.CopyTo($stream)
            $json = $script:KakaoUtf8.GetString($stream.ToArray())
        } finally { $stream.Dispose() }
        $process.WaitForExit()
        Assert-Notice $process.ExitCode 0 '별도 프로세스 점검 종료 코드'
        $check = ConvertFrom-KakaoJson $json
        Assert-Notice $check.items[0].display.first_line $list.Data.items[0].display.first_line '표준 출력 바이트를 UTF-8로 읽어 한글과 이모지 확인'
    } finally { $process.Dispose() }
    Write-Output "통과. K1~K18과 결함 재발 방지 합성 시험 $script:checks 개 확인."
} finally {
    Set-NoticeClock $savedClock
    Remove-Item -LiteralPath $root -Recurse -Force
}
