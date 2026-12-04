$ErrorActionPreference = 'Stop'
$modules = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$draftScript = Join-Path $modules 'notice/skills/staff-notice-send/notice.ps1'
$sendScript = Join-Path $modules 'kakao-intake/scripts/notice-send.ps1'
if (-not [IO.File]::Exists($sendScript)) {
    throw '공지 연결 시험 대기 — 카카오톡 발신 관문이 아직 없습니다.'
}
. (Join-Path $modules 'kakao-intake/tests/support/notice-clock.ps1')
$utf8 = [Text.UTF8Encoding]::new($false)
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-notice-flow-' + [Guid]::NewGuid().ToString('N'))
$checks = 0

function Assert-Flow {
    param($Actual, $Expected, [string]$Label)
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대 [$Expected], 실제 [$Actual]" }
    $script:checks++
}

# 시험 설정의 공지 시간은 '00:00-23:59' 입니다(제품 규칙상 끝 시각은 23:59 까지만 적을 수 있고, 시작보다 늦어야 함).
# 실제 시각을 쓰면 23시 59분대에 outside_hours 가 되므로, 시험은 발송 시간 검사가 쓰는 시각을 환경 변수로 고정합니다.
# 제품은 이 값을 방 목록에 실제 발신 어댑터가 없을 때만(이 시험은 모두 모의 fake 방) 공지 시간 검사에만 씁니다
# (kakao-intake common.ps1 Get-KakaoNoticeTestClock). 만료·기록 시각은 실제 시각 그대로입니다.
$clockName = 'STAFF_KIT_TEST_NOTICE_CLOCK'
$savedClock = [Environment]::GetEnvironmentVariable($clockName)
function Set-NoticeClock([string]$Value) { [Environment]::SetEnvironmentVariable($clockName, $Value) }

function Invoke-Flow {
    param([string]$Script, [hashtable]$Parameters, [int]$ExpectedCode = 0)
    $json = @(& $Script -WorkDir $root @Parameters)
    $exitCode = $LASTEXITCODE
    Assert-Flow $json.Count 1 '명령 출력 JSON 1개'
    $body = ConvertFrom-Json -InputObject $json[0]
    Assert-Flow $exitCode $ExpectedCode "종료 코드 ($($body.error) $($body.result) $($body.reason) $($body.items.reason) $($body.message))"
    return $body
}

function Invoke-IsolatedFlow {
    param([string]$Script, [hashtable]$Parameters, [int]$ExpectedCode)
    $job = Start-Job -ScriptBlock {
        param($Path, $WorkDir, $Arguments)
        $json = @(& $Path -WorkDir $WorkDir @Arguments)
        @{ json = $json; code = $LASTEXITCODE }
    } -ArgumentList $Script, $root, $Parameters
    try { $execution = Receive-Job -Job $job -Wait -ErrorAction Stop }
    finally { Remove-Job -Job $job }
    Assert-Flow $execution.json.Count 1 '별도 프로세스의 JSON 한 개'
    Assert-Flow $execution.code $ExpectedCode '별도 프로세스 종료 코드'
    ConvertFrom-Json -InputObject $execution.json[0]
}

function Write-FlowFile {
    param([string]$Relative, [string]$Text)
    $path = Join-Path $root $Relative
    $null = [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path, $Text, $utf8)
}

function Write-FlowJson {
    param([string]$Relative, $Data)
    Write-FlowFile $Relative (ConvertTo-Json -InputObject $Data -Depth 16)
}

function Get-FlowHash {
    param([string]$Relative)
    (Get-FileHash -LiteralPath (Join-Path $root $Relative)).Hash.ToLowerInvariant()
}

function New-FlowRevisionInput {
    param($Data)
    $path = '결과/공지/수정_' + [guid]::NewGuid().ToString('N') + '.json'
    Write-FlowJson $path $Data
    return $path
}

function Get-FlowCommand {
    param($Review, [string]$Mode, [string]$CheckId)
    $command = @{ ListPath = $Review.list_path; ListSha256 = $Review.list_sha256; Mode = $Mode; CheckId = $CheckId }
    if ($Mode -ceq 'Check') { $command.PrivacySha256 = $script:privacyHash }
    return $command
}

function Assert-FlowNoSend {
    param([string]$Label)
    $file = Join-Path $root '.상태/kakao-intake/sent.jsonl'
    Assert-Flow ([IO.File]::Exists($file) -and [IO.File]::ReadAllText($file).Trim().Length -gt 0) $false $Label
}

try {
    # 예전에 실패하던 23시 59분 직전 시각으로 고정합니다(공지 시간 00:00-23:59 안).
    Set-NoticeClock '23:58:55'
    $text = "○○캠프 알림 😀`n`n`t 반갑습니다 ❤️ 👨‍👩‍👧 🇰🇷"
    Write-FlowFile '지식/받은자료/공지.txt' ("`r`n" + $text.Replace("`n", "`r`n") + "  `r`n")
    $source = Invoke-Flow $draftScript @{ Action = 'save-source'; From = '지식/받은자료/공지.txt'; Bundle = '연결_시험' }
    $stamp = [datetimeoffset]::Now.ToString('o')
    Write-FlowJson '지식/공지/템플릿/연결_시험/묶음.json' @{
        format = 'staff-notice-bundle/1'; id = '연결_시험'; name = '○○ 합성 공지'; work = '○○캠프'
        source = $source.path.Substring('지식/공지/'.Length); source_sha256 = $source.sha256
        source_values = @{}; blanks = @(); created = $stamp
        messages = @(
            @{ no = 4; title = '합성 여러 줄'; target = '조장방'; lines = @(1,$source.lines); fills = @() }
            @{ no = 2; title = '합성 한 줄'; target = '강사방'; lines = @(2,2); fills = @() }
            @{ no = 5; title = '전달용'; target = '행사 담당'; lines = @(2,2); fills = @() }
        )
    }
    $null = Invoke-Flow $draftScript @{ Action = 'build'; Bundle = '연결_시험' }
    $null = Invoke-Flow $draftScript @{ Action = 'new-session'; Session = '연결_회차'; Work = '○○캠프' }

    $rooms = @(foreach ($index in 1..2) {
        $target = @('조장방','강사방')[$index - 1]
        $room = "○○센터 연결 시험방 $index"
        $fixture = "내설정/카톡/내보낸대화/$index.json"
        Write-FlowJson $fixture @{ observed = @(@{ room = $room; members = 5 }); messages = @() }
        @{
            name = $room; members = 5; notice = $true; notice_name = $target
            adapter = 'fake'; input_file = $fixture; intake = $false
        }
    })
    $roomSettingsPath = '기관설정/카톡/방목록.json'
    $settings = @{ rooms = $rooms; notice_send_enabled = $true; notice_hours = '00:00-23:59' }
    Write-FlowJson $roomSettingsPath $settings
    $privacyPath = '기관설정/개인정보_규칙.md'
    Write-FlowFile $privacyPath '합성 일정 공지 허용'
    $script:privacyHash = (Get-FileHash -LiteralPath (Join-Path $root $privacyPath)).Hash.ToLowerInvariant()
    $chainPath = '내설정/연쇄순서.md'
    $chain = @'
## 업무: ○○캠프

### 알릴 곳

| 알릴 곳 | 종류 |
|---|---|
| 조장방 | 방 |
| 강사방 | 방 |
| 행사 담당 | 사람 |
'@
    Write-FlowFile $chainPath $chain

    $draft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '연결_회차' }
    $checked = Invoke-Flow $draftScript @{ Action = 'check'; Dir = $draft.dir }
    Assert-Flow ($checked.items.no -join ',') '2,4,5' '초안 번호'
    Assert-Flow $checked.items[1].first_line '○○캠프 알림 😀' '이모지 첫 줄'
    Assert-Flow $checked.items[1].chars $text.Length '이모지 포함 글자 수'

    $inputs = @{ Action = 'review-list'; Dir = $draft.dir }
    $settings.notice_send_enabled = $false
    Write-FlowJson $roomSettingsPath $settings
    $off = Invoke-Flow $draftScript $inputs 1
    Assert-Flow $off.list_error 'item_not_sendable' '기관 스위치가 꺼지면 목록 없음'
    Assert-Flow ([string]$off.list_path) '' '스위치가 꺼져 발신 목록 없음'
    Assert-Flow $off.items[1].text $text '막혀도 전체 초안 표시'
    $settings.notice_send_enabled = $true
    $settings.rooms = @($rooms[0])
    Write-FlowJson $roomSettingsPath $settings
    $unregistered = Invoke-Flow $draftScript $inputs 1
    Assert-Flow $unregistered.list_error 'item_not_sendable' '미등록 방이 있으면 나머지도 자동 승인 대상으로 넘기지 않음'
    Assert-Flow $unregistered.items[0].target_status 'room_unregistered' '미등록 방 상태'
    $settings.rooms = $rooms
    Write-FlowJson $roomSettingsPath $settings
    $person = Invoke-Flow $draftScript ($inputs + @{ Items = '5' }) 1
    Assert-Flow $person.list_error 'item_not_sendable' '개인 전달 초안을 직접 골라도 발신 목록 없음'
    $null = Invoke-Flow $draftScript @{ Action = 'new-session'; Session = '직접전달_회차'; Work = '○○캠프' }
    $personDraft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '직접전달_회차'; Only = '5' }
    $personOnly = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $personDraft.dir } 1
    Assert-Flow $personOnly.list_error 'review_no_rooms' '사람 대상만 있으면 자동 발신 목록 없음'
    Assert-Flow ([string]$personOnly.list_path) '' '사람만 있는 목록의 경로 없음'

    $originalText = $text
    $draftPath = "$($draft.dir)/$($checked.items[1].file)"
    # 실제 바이트 보존과 목록이 보여 주는 정규화된 글을 함께 확인한다.
    Write-FlowFile $draftPath (([string][char]0xFEFF) + "`r`n `t`r`n" + $originalText.Replace("`n", "`r`n") + "`t `r`n")
    $initialManifest = "$($draft.dir)/초안묶음.json"
    $initialManifestHash = Get-FlowHash $initialManifest
    $initialTextPath = $draftPath
    $initialTextHash = Get-FlowHash $initialTextPath
    $previous = $null
    $lastReady = $null
    $turn = 0
    foreach ($body in @($originalText, "$originalText`n주차는 별관 앞입니다.", $originalText)) {
        $turn++
        if ($previous) {
            $prior = $draft
            $priorFile = $draftPath
            $priorHash = Get-FlowHash $priorFile
            $priorOther = "$($prior.dir)/$($prior.items[0].file)"
            $priorManifest = "$($prior.dir)/초안묶음.json"
            $priorManifestHash = Get-FlowHash $priorManifest
            $priorCheckHash = Get-FlowHash $prior.check_path
            $priorReportHash = Get-FlowHash $prior.report_path
            $edits = New-FlowRevisionInput @{ texts = @{ '4' = $body } }
            if ($turn -eq 2) {
                $cancel = Invoke-Flow $sendScript (Get-FlowCommand $previous Cancel $lastReady.check_id)
                Assert-Flow $cancel.result 'cancelled' '수정 전에 이전 목록 폐기'
                Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $previous Check) 2).reason 'list_cancelled' '폐기한 목록은 다시 점검할 수 없음'
            }
            $draft = Invoke-Flow $draftScript @{ Action = 'revise'; Dir = $prior.dir; Edits = $edits }
            $inputs.Dir = $draft.dir
            $draftPath = "$($draft.dir)/$($draft.items[1].file)"
            Assert-Flow ($draft.dir -cne $prior.dir) $true '같은 업무의 새 후보 폴더'
            Assert-Flow (Get-FlowHash $priorManifest) $priorManifestHash '이전 초안 묶음 지문 그대로'
            Assert-Flow (Get-FlowHash $priorFile) $priorHash '이전 본문 바이트 그대로'
            Assert-Flow ((Get-FlowHash $draftPath) -cne $priorHash) $true '수정 후 본문의 다른 지문'
            Assert-Flow (Get-FlowHash "$($draft.dir)/$($draft.items[0].file)") (Get-FlowHash $priorOther) '수정하지 않은 글은 바이트 그대로 복사'
            $noReview = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $prior.dir } 1
            Assert-Flow $noReview.list_error 'draft_superseded' '이전 후보에서 새 승인 목록을 만들 수 없음'
            Assert-Flow ([string]$noReview.list_path) '' '이전 후보에 새 목록 파일 없음'
            Assert-Flow (Get-FlowHash $prior.check_path) $priorCheckHash '이전 점검 결과 보존'
            Assert-Flow (Get-FlowHash $prior.report_path) $priorReportHash '이전 점검표 보존'
            Assert-Flow (Invoke-Flow $draftScript @{ Action = 'revise'; Dir = $prior.dir; Edits = $edits } 2).error 'draft_superseded' '연속 수정은 최신 버전을 기준으로만 가능'
            $invalidReason = if ($turn -eq 2) { 'list_cancelled' } else { 'list_superseded' }
            Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $previous Send $lastReady.check_id) 2).reason $invalidReason '새 검토를 만들기 전부터 이전 승인으로 발신 불가'
            Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $previous Check) 2).reason $invalidReason '새 검토를 만들기 전부터 이전 목록 점검 불가'
            Assert-FlowNoSend '새 후보 공개는 발신을 예약하지 않음'
        }
        $list = Invoke-Flow $draftScript $inputs
        Assert-Flow ($list.items.no -join ',') '2,4,5' '모든 초안을 같은 검토에 반환'
        Assert-Flow (($list.items | Where-Object selected).no -join ',') '2,4' '등록 단체방만 기본 범위'
        Assert-Flow $list.items[2].target_type 'person' '직접 전달 표시'
        Assert-Flow $list.items[2].selected $false '직접 전달 제외'
        Assert-Flow $list.items[1].text $body '수정 사항을 포함한 전체 글'
        $send = Get-FlowCommand $list Check
        $ready = Invoke-Flow $sendScript $send
        Assert-Flow $ready.result 'ready' '보내기 전 점검'
        Assert-Flow ($ready.items.no -join ',') '2,4' '점검도 같은 단체방 목록'
        Assert-Flow $ready.items[1].room $rooms[0].name '정확한 방 이름'
        Assert-Flow $ready.items[1].members_seen 5 '화면의 합성 인원'
        Assert-Flow $ready.items[1].members_used 5 '확인할 인원'
        Assert-Flow $ready.items[1].adapter 'fake' '모의 방 표기'
        Assert-Flow $ready.items[1].room_evidence 'fake_room_check' '모의 인원 확인 출처'
        Assert-Flow $ready.items[1].text $body '직원이 확인할 여러 줄 본문 전체'
        Assert-Flow $ready.items[1].text_chars $body.Length '확인할 글자 수'
        Assert-Flow $ready.items[1].display.first_line $list.items[1].first_line '요약 첫 줄'
        Assert-Flow ($ready.check_id -cmatch '^[a-f0-9]{32}\z') $true '확인 영수증 번호'
        Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send) 2).reason 'check_missing' '확인 없이 보내기 거부'
        if ($previous) {
            Assert-Flow ($list.list_id -cne $previous.list_id) $true '수정 뒤 새 목록'
            Assert-Flow ($ready.check_id -cne $lastReady.check_id) $true '수정 뒤 새 영수증'
            Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $previous Send $lastReady.check_id) 2).reason $invalidReason '이전 승인으로 발신 불가'
            $crossReason = if ($turn -eq 2) { 'list_cancelled' } else { 'check_mismatch' }
            Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send $lastReady.check_id) 2).reason $crossReason '다른 목록에 옛 영수증 사용 거부'
        } else {
            $first = $list
            $firstReady = $ready
        }
        $previous = $list
        $lastReady = $ready
        Assert-FlowNoSend "검토 및 수정 $turn 회차에 발신 예약 없음"
    }
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $first Send $firstReady.check_id) 2).reason 'list_cancelled' '문구를 원래대로 되돌려도 첫 점검 재사용 불가'

    Assert-Flow (Get-FlowHash $initialManifest) $initialManifestHash '연속 수정 뒤 첫 초안 묶음 보존'
    Assert-Flow (Get-FlowHash $initialTextPath) $initialTextHash '연속 수정 뒤 첫 본문 바이트 보존'

    # 취소 후 같은 글을 보내려면 검토를 처음부터 시작한다.
    $wrongCancel = Get-FlowCommand $list Cancel $ready.check_id
    $wrongCancel.ListSha256 = $first.list_sha256
    Assert-Flow (Invoke-Flow $sendScript $wrongCancel 2).reason 'check_mismatch' '다른 목록의 해시로 폐기 거부'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Cancel $ready.check_id)).result 'cancelled' '직원 취소'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Cancel $ready.check_id) 2).reason 'list_cancelled' '취소 기록 보존'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send $ready.check_id) 2).reason 'list_cancelled' '취소 후 발신 불가'
    Assert-FlowNoSend '취소 후 발신 예약 없음'

    $contentArgs = @{ Action = 'review-content'; Dir = $draft.dir; PrivacySha256 = $script:privacyHash }
    $confirmArgs = @{ Action = 'confirm'; Dir = $draft.dir; PrivacySha256 = $script:privacyHash; ReviewSha256 = ('0' * 64) }
    $content = Invoke-Flow $draftScript $contentArgs
    Assert-Flow (Invoke-Flow $draftScript $confirmArgs 2).error 'content_review_changed' '다른 내용 검토 지문 거부'
    $confirmArgs.ReviewSha256 = $content.review_sha256
    $replaced = Invoke-Flow $draftScript $inputs
    Assert-Flow (Invoke-Flow $draftScript $confirmArgs 2).error 'content_review_changed' '다른 목록이 생기면 내용 승인 다시 확인'
    $listCheck = Invoke-Flow $sendScript (Get-FlowCommand $replaced Check)

    $content = Invoke-Flow $draftScript $contentArgs
    $confirmArgs.ReviewSha256 = $content.review_sha256
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $replaced Send $listCheck.check_id) 2).reason 'list_superseded' '새 내용 검토는 앞 발송 승인 폐기'
    foreach ($path in @($draftPath, $source.path, $roomSettingsPath, $privacyPath)) {
        $content = Invoke-Flow $draftScript $contentArgs
        $confirmArgs.ReviewSha256 = $content.review_sha256
        $fullPath = Join-Path $root $path
        $backup = [IO.File]::ReadAllBytes($fullPath)
        try {
            [IO.File]::AppendAllText($fullPath, "`n", $utf8)
            $reason = if ($path -ceq $privacyPath) { 'privacy_changed' } else { 'content_review_changed' }
            Assert-Flow (Invoke-Flow $draftScript $confirmArgs 2).error $reason "검토 뒤 $path 변경 차단"
        } finally { [IO.File]::WriteAllBytes($fullPath, $backup) }
        Assert-Flow (Invoke-Flow $draftScript $confirmArgs 2).error 'content_review_changed' '기준을 돌려도 실패한 내용 승인 재사용 불가'
    }

    $content = Invoke-IsolatedFlow $draftScript $contentArgs 0
    $confirmArgs.ReviewSha256 = $content.review_sha256
    $confirmed = Invoke-IsolatedFlow $draftScript $confirmArgs 0
    Assert-Flow $confirmed.result 'content_confirmed' '별도 PowerShell에서 발송 전 내용 확정'
    Assert-FlowNoSend '내용 확정까지 발신 예약 없음'
    $confirmedHash = Get-FlowHash $confirmed.confirmed_path
    $readyArgs = $inputs + @{ PrivacySha256 = $script:privacyHash; ContentSha256 = $confirmed.content_sha256 }
    $readyManifest = Join-Path $root "$($draft.dir)/초안묶음.json"
    $backup = [IO.File]::ReadAllBytes($readyManifest)
    try {
        [IO.File]::AppendAllText($readyManifest, "`n", $utf8)
        Assert-Flow (Invoke-Flow $draftScript $readyArgs 2).error 'content_review_changed' '확정 이후 다른 후보 지문은 목록 만들기 전 차단'
    } finally { [IO.File]::WriteAllBytes($readyManifest, $backup) }

    $list = Invoke-Flow $draftScript $readyArgs
    $send = Get-FlowCommand $list Check
    $ready = Invoke-Flow $sendScript $send
    Assert-Flow $ready.result 'ready' '다시 요청받은 새 목록 점검'
    $receiptPath = Join-Path $root ".상태/kakao-intake/notice-checks/$($ready.check_id).json"
    $receipt = Get-Content -LiteralPath $receiptPath -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Flow $receipt.list_id $list.list_id '영수증의 목록 번호'
    Assert-Flow $receipt.list_sha256 $list.list_sha256 '영수증의 목록 해시'
    Assert-Flow (([datetimeoffset]$receipt.expires_at - [datetimeoffset]$receipt.created_at).TotalMinutes) 10 '확인 유효 시간'

    # 목록 이후 기준 파일이 달라지면 Check와 이미 승인된 Send 모두 거부한다.
    $listData = Get-Content -LiteralPath (Join-Path $root $list.list_path) -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Flow $listData.basis_files.Count 9 '회차, 확정값, 묶음, 원본, 템플릿 셋과 연쇄순서 우선순위'
    Assert-Flow ($listData.basis_files | Where-Object path -CEQ $confirmed.confirmed_path).sha256 $confirmedHash '목록은 최신 확정 기준값에 귀속'
    $listPath = Join-Path $root $list.list_path
    $listBytes = [IO.File]::ReadAllBytes($listPath)
    $legacy = Get-Content -LiteralPath $listPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $legacy.basis_files = @($legacy.basis_files | Where-Object path -CNE $confirmed.confirmed_path)
    try {
        Write-FlowJson $list.list_path $legacy
        $legacyCheck = (Get-FlowCommand $list Check)
        $legacyCheck.ListSha256 = Get-FlowHash $list.list_path
        Assert-Flow (Invoke-Flow $sendScript $legacyCheck 2).reason 'draft_basis_changed' '회차 확정 증명이 없는 예전 목록은 확정이 생기면 차단'
    } finally { [IO.File]::WriteAllBytes($listPath, $listBytes) }
    Assert-Flow ($listData.basis_files | Where-Object path -CEQ '기관설정/연쇄순서.md').sha256 'missing' '기관 설정이 뒤늦게 생기는 경우도 감지'
    Write-FlowFile '기관설정/연쇄순서.md' ($chain.Replace('| 조장방 | 방 |', '| 조장방 | 사람 |'))
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send $ready.check_id) 2).reason 'draft_basis_changed' '기관 설정이 생겨 받는 곳 종류가 바뀌면 발신 거부'
    [IO.File]::Delete((Join-Path $root '기관설정/연쇄순서.md'))
    $manifestPath = Join-Path $root "$($draft.dir)/초안묶음.json"
    $manifest = [IO.File]::ReadAllBytes($manifestPath)
    [IO.File]::AppendAllText($manifestPath, "`n", $utf8)
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send $ready.check_id) 2).reason 'check_mismatch' '초안 묶음 변경 시 발신 거부'
    [IO.File]::WriteAllBytes($manifestPath, $manifest)
    foreach ($basis in @($listData.basis_files | Where-Object sha256 -CNE 'missing')) {
        Assert-Flow ((Get-FileHash -LiteralPath (Join-Path $root $basis.path)).Hash.ToLowerInvariant()) $basis.sha256 '파일 바이트 해시'
        $path = Join-Path $root $basis.path
        $original = [IO.File]::ReadAllBytes($path)
        foreach ($variant in @('changed','missing')) {
            $ready = Invoke-Flow $sendScript $send
            try {
                if ($variant -ceq 'changed') { [IO.File]::AppendAllText($path, "`n", $utf8) }
                else { [IO.File]::Delete($path) }
                $approvedSend = $send.Clone()
                $approvedSend.Mode = 'Send'
                $approvedSend.CheckId = $ready.check_id
                $rejected = Invoke-Flow $sendScript $approvedSend 2
                Assert-Flow $rejected.reason 'draft_basis_changed' "기준 $variant 발신 거부"
                $rejected = Invoke-Flow $sendScript $send 2
                Assert-Flow $rejected.result 'rejected' "기준 $variant 점검 거부"
                Assert-Flow $rejected.reason 'draft_basis_changed' "기준 $variant 점검 이유"
                Assert-Flow ([string]$rejected.check_id) '' '새 점검 영수증 없음'
            } finally { [IO.File]::WriteAllBytes($path, $original) }
        }
    }
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send $ready.check_id) 2).reason 'check_superseded' '기준을 되돌려도 실패한 재점검 이전의 영수증은 무효'
    # 발신 기록을 만들고 오늘 이력(Days = 1)으로 조회할 때까지 날짜가 바뀌지 않게 합니다.
    Wait-NoticeDate 60
    $ready = Invoke-Flow $sendScript $send
    $receiptPath = Join-Path $root ".상태/kakao-intake/notice-checks/$($ready.check_id).json"
    $send = Get-FlowCommand $list Send
    Assert-Flow (Invoke-Flow $sendScript $send 2).reason 'check_missing' '확인 없이 보내기 거부'
    $send.CheckId = $ready.check_id
    Assert-FlowNoSend '최종 승인 직전까지 발신 예약 없음'
    $sent = Invoke-Flow $sendScript $send
    Assert-Flow $sent.result 'all_sent' '모의 보내기 완료'
    Assert-Flow ($sent.items.status -join ',') 'simulated,simulated' '두 방 모두 모의 전송'
    $resultFile = $sent.result_file
    if (-not [IO.Path]::IsPathRooted($resultFile)) { $resultFile = Join-Path $root $resultFile }
    Assert-Flow $resultFile (Join-Path $root "$($draft.dir)/보낸결과_$($list.list_id).json") '목록 옆에 결과 저장'
    $saved = Get-Content -LiteralPath $resultFile -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Flow $saved.format 'staff-notice-result/1' '저장한 결과 형식'
    Assert-Flow $saved.list_id $list.list_id '같은 목록 id'
    Assert-Flow ($saved.items.status -join ',') 'simulated,simulated' '저장한 결과 두 건'
    $retry = Invoke-Flow $sendScript $send 2
    Assert-Flow $retry.reason 'check_missing' '확인 영수증을 두 번 쓰지 않음'
    Assert-Flow ([IO.File]::Exists($receiptPath)) $false '쓴 영수증 파일 삭제'
    $again = Invoke-Flow $draftScript $inputs
    $duplicate = Invoke-Flow $sendScript (Get-FlowCommand $again Check) 1
    Assert-Flow ($duplicate.items.reason -join ',') 'duplicate_text,duplicate_text' '새 목록으로도 같은 글 중복 차단'
    Assert-Flow ([string]$duplicate.check_id) '' '중복 목록은 최종 선택 불가'
    $history = Invoke-Flow $draftScript @{ Action = 'history'; Days = 1 }
    Assert-Flow ($history.rows.status -join ',') 'not_sent,not_sent' '발신 기록과 모의 결과 대조'
    [IO.File]::Delete($resultFile)
    $history = Invoke-Flow $draftScript @{ Action = 'history'; Days = 1 }
    Assert-Flow ($history.rows.status -join ',') 'send_unconfirmed,send_unconfirmed' '결과 파일 유실 두 방을 확인 안 됨으로 표시'
    Assert-Flow (Get-FlowHash $confirmed.confirmed_path) $confirmedHash '모의 발신과 결과 미확인도 내용 확정 기록을 변경하지 않음'
    Assert-Flow (($history.rows.no | Sort-Object) -join ',') '2,4' '남은 목록에서 초안 번호 찾기'
    foreach ($version in 1..6) {
        $listData.format = "staff-notice-list/$version"
        Write-FlowJson $list.list_path $listData
        $legacyHistory = Invoke-Flow $draftScript @{ Action = 'history'; Days = 1 }
        Assert-Flow (($legacyHistory.rows.no | Sort-Object) -join ',') '2,4' '옛 목록도 보낸 기록 조회에서 초안 번호를 찾음'
        $legacyList = Get-FlowCommand $list Check
        $legacyList.ListSha256 = Get-FlowHash $list.list_path
        Assert-Flow (Invoke-Flow $sendScript $legacyList 2).reason 'list_review_required' '옛 목록은 새 검토가 필요함'
    }

    # 같은 작업의 새 범위와 재생성한 초안은 대화가 달라도 이전 검토를 대체한다.
    Write-FlowFile $draftPath '합성 새 검토 범위의 안내'
    $previous = Invoke-Flow $draftScript ($inputs + @{ Items = '4' })
    $lastReady = Invoke-Flow $sendScript (Get-FlowCommand $previous Check)
    $lockPath = Join-Path $root '.상태/kakao-intake/lock'
    $lock = [IO.File]::Open($lockPath, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try {
        Assert-Flow (Invoke-IsolatedFlow $draftScript ($inputs + @{ Items = '2' }) 2).error 'notice_busy' '발신 잠금 중 다른 프로세스가 새 목록을 공개하지 못함'
        Assert-Flow (Invoke-IsolatedFlow $draftScript @{ Action = 'mark-sent'; Dir = $draft.dir; Items = '4' } 2).error 'notice_busy' '발신 잠금 중 다른 프로세스가 직접 보냄 기록을 확정하지 못함'
        Assert-Flow (Invoke-IsolatedFlow $draftScript @{ Action = 'new-session'; Session = '잠금_시험'; Work = '○○캠프' } 2).error 'notice_busy' '발신 잠금 중 다른 프로세스가 지난 회차 후보를 추가하지 못함'
        $edits = New-FlowRevisionInput @{ texts = @{ '4' = '잠금 중 수정 시도' } }
        Assert-Flow (Invoke-IsolatedFlow $draftScript @{ Action = 'revise'; Dir = $draft.dir; Edits = $edits } 2).error 'notice_busy' '발신 잠금 중 새 후보 확정 불가'
        Assert-Flow (Invoke-IsolatedFlow $sendScript (Get-FlowCommand $previous Send $lastReady.check_id) 2).reason 'lock_busy' '발신 프로세스의 경합 차단'
    } finally { $lock.Dispose() }
    $narrow = Invoke-IsolatedFlow $draftScript ($inputs + @{ Items = '2' }) 0
    Assert-Flow (Invoke-IsolatedFlow $sendScript (Get-FlowCommand $previous Send $lastReady.check_id) 2).reason 'list_superseded' '새 목록은 방 점검 전부터 이전 영수증을 끊음'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $previous Check) 2).reason 'list_superseded' '이전 목록은 다시 점검해도 살아나지 않음'

    $draftAgain = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '연결_회차'; Only = '4' }
    $newDraftFile = "$($draftAgain.dir)/$($draftAgain.items[0].file)"
    Write-FlowFile $newDraftFile '합성 새 검토 범위의 안내'
    $updated = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $draftAgain.dir }
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $narrow Check) 2).reason 'list_superseded' '같은 회차와 공지 묶음을 다시 만들어도 최신 목록은 하나'
    foreach ($kind in @('원본', '템플릿')) {
        $orgDir = Join-Path $root "기관설정/공지/$kind"
        $null = [IO.Directory]::CreateDirectory($orgDir)
        Copy-Item -LiteralPath (Join-Path $root "지식/공지/$kind/연결_시험") -Destination $orgDir -Recurse
    }
    $orgDraft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '연결_회차'; Only = '4'; Org = $true }
    Write-FlowFile "$($orgDraft.dir)/$($orgDraft.items[0].file)" '합성 새 검토 범위의 안내'
    $orgList = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $orgDraft.dir }
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $updated Check) 2).reason 'list_superseded' '기관과 내 지식의 같은 이름 묶음도 한 발송 작업'
    $previousLocal = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $draftAgain.dir } 1
    Assert-Flow $previousLocal.list_error 'draft_superseded' '기관 묶음으로 새 후보가 생기면 내 지식의 이전 후보도 승인 불가'
    $draftAgain = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '연결_회차'; Only = '4' }
    Write-FlowFile "$($draftAgain.dir)/$($draftAgain.items[0].file)" '합성 새 검토 범위의 안내'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $orgList Check) 2).reason 'list_superseded' '내 지식의 새 후보만으로 기관 묶음의 검토 무효'
    $updated = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $draftAgain.dir }
    $null = Invoke-Flow $draftScript @{ Action = 'new-session'; Session = '다른_회차'; Work = '○○캠프' }
    $otherDraft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '다른_회차'; Only = '4' }
    $null = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $otherDraft.dir }
    $current = Invoke-Flow $sendScript (Get-FlowCommand $updated Check)
    Assert-Flow $current.result 'ready' '다른 회차의 검토는 현재 회차 승인에 영향 없음'

    $checkedPrivacy = Get-FlowCommand $updated Check
    $withoutPrivacy = $checkedPrivacy.Clone()
    $withoutPrivacy.Remove('PrivacySha256')
    Assert-Flow (Invoke-Flow $sendScript $withoutPrivacy 2).reason 'privacy_review_required' '검토 정책의 증명 없이는 점검 불가'
    $current = Invoke-Flow $sendScript $checkedPrivacy
    Write-FlowFile $privacyPath '합성 일정 공지 금지'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $updated Send $current.check_id) 2).reason 'privacy_changed' '직원 승인 전에 읽은 규칙이 바뀌면 발신 거부'
    Assert-Flow (Invoke-Flow $sendScript $checkedPrivacy 2).reason 'privacy_changed' '옛 정책으로 방 재점검 거부'
    [IO.File]::Delete((Join-Path $root $privacyPath))
    Assert-Flow (Invoke-Flow $sendScript $checkedPrivacy 2).reason 'privacy_unavailable' '정책 삭제 시 차단'
    Write-FlowFile $privacyPath ' '
    Assert-Flow (Invoke-Flow $sendScript $checkedPrivacy 2).reason 'privacy_unavailable' '빈 정책 차단'
    Write-FlowFile $privacyPath '합성 일정 공지 허용'
    $current = Invoke-Flow $sendScript $checkedPrivacy

    # 같은 글을 다른 방과 사람에게 직접 보냈으면 등록된 조장방의 검토는 가능하다.
    # 직접 보냄 기록도 아래에서 오늘 이력으로 조회합니다.
    Wait-NoticeDate 60
    $reviewText = '합성 새 검토 범위의 안내'
    foreach ($number in @(2,5)) {
        $otherItem = $checked.items | Where-Object no -EQ $number
        $otherFile = "$($draft.dir)/$($otherItem.file)"
        $otherBytes = [IO.File]::ReadAllBytes((Join-Path $root $otherFile))
        Write-FlowFile $otherFile $reviewText
        $mark = Invoke-Flow $draftScript @{ Action = 'mark-sent'; Dir = $draft.dir; Items = "$number" }
        if ($number -eq 2) { Assert-Flow ($null -ne $mark.marked[0].room) $true '다른 방은 이름을 기록' }
        else { Assert-Flow $mark.marked[0].target_type 'person' '사람에게 전달했다고 기록' }
        [IO.File]::WriteAllBytes((Join-Path $root $otherFile), $otherBytes)
    }
    $draftArgs = @{ Action = 'review-list'; Dir = $draftAgain.dir; Items = '4' }
    $list = Invoke-Flow $draftScript $draftArgs
    $current = Invoke-Flow $sendScript (Get-FlowCommand $list Check)
    Assert-Flow $current.result 'ready' '정확히 식별되는 다른 대상의 같은 글은 여기서 허용'
    $checkedPrivacy = Get-FlowCommand $list Check

    # 이전에 점검한 뒤 방 등록을 빼고 직접 보냄을 기록한다. 방 등록을 돌려도 발신은 막힌다.
    $settingsBackup = [IO.File]::ReadAllBytes((Join-Path $root $roomSettingsPath))
    $settings.rooms = @($rooms[1])
    Write-FlowJson $roomSettingsPath $settings
    $manual = Invoke-Flow $draftScript @{ Action = 'mark-sent'; Dir = $draft.dir; Items = '4' }
    Assert-Flow ($null -eq $manual.marked[0].room) $true '미등록 때 방 이름을 추정하지 않음'
    Assert-Flow $manual.marked[0].target '조장방' '알릴 곳을 원문대로 기록'
    Assert-Flow $manual.marked[0].target_type 'room' '미등록 방을 사람 전달로 처리하지 않음'
    [IO.File]::WriteAllBytes((Join-Path $root $roomSettingsPath), $settingsBackup)
    $noSend = Invoke-Flow $sendScript (Get-FlowCommand $list Send $current.check_id) 1
    Assert-Flow $noSend.result 'not_started' '이미 점검한 목록도 직접 보냈으면 시작하지 않음'
    Assert-Flow $noSend.items[0].reason 'manual_target_unverified' '방 등록 복원 뒤 방 이름을 알 수 없는 기록을 표시'
    Assert-Flow (Invoke-Flow $draftScript $draftArgs 1).list_error 'manual_target_unverified' '새 목록에서도 승인 없는 재발송을 차단'
    Assert-Flow (Invoke-Flow $sendScript $checkedPrivacy 2).reason 'list_already_used' '발신 시도한 목록은 다시 점검해도 되살아나지 않음'

    $manualPath = "$($draft.dir)/직접보냄.json"
    $manualFile = Join-Path $root $manualPath
    $legacyManual = Get-Content -LiteralPath $manualFile -Raw -Encoding UTF8 | ConvertFrom-Json
    $legacyRow = $legacyManual.items | Where-Object no -EQ 4
    $legacyRow.PSObject.Properties.Remove('room')
    $legacyRow.PSObject.Properties.Remove('target_type')
    $legacyRow.target = '예전 알릴 곳'
    Write-FlowJson $manualPath $legacyManual
    Assert-Flow (Invoke-Flow $draftScript $draftArgs 1).list_error 'manual_target_unverified' '이름이 바뀌었는지 알 수 없는 옛 직접 보냄도 차단'
    $legacyHistory = Invoke-Flow $draftScript @{ Action = 'history'; Days = 1 }
    Assert-Flow @($legacyHistory.rows | Where-Object { $_.status -ceq 'manual' -and $_.no -eq 4 }).Count 1 '방 필드 없는 직접 보냄 조회'

    $resendArgs = $draftArgs + @{ Resend = '4' }
    $resend = Invoke-Flow $draftScript $resendArgs
    $resendCheck = Invoke-Flow $sendScript (Get-FlowCommand $resend Check)
    Assert-Flow $resendCheck.result 'ready' '모호한 기록을 건너뛰려면 명시적인 재발송 검토가 필요'
    $manualBackup = [IO.File]::ReadAllBytes($manualFile)
    $legacyRow.target = '변조된 합성 대상'
    Write-FlowJson $manualPath $legacyManual
    $changed = Invoke-Flow $sendScript (Get-FlowCommand $resend Send $resendCheck.check_id) 1
    Assert-Flow $changed.items[0].reason 'manual_record_changed' '승인한 직접 보냄 항목의 값 변경을 차단'
    [IO.File]::WriteAllBytes($manualFile, $manualBackup)
    $resend = Invoke-Flow $draftScript $resendArgs
    $resendCheck = Invoke-Flow $sendScript (Get-FlowCommand $resend Check)
    [IO.File]::Delete($manualFile)
    $missing = Invoke-Flow $sendScript (Get-FlowCommand $resend Send $resendCheck.check_id) 1
    Assert-Flow $missing.items[0].reason 'manual_record_changed' '승인한 직접 보냄 파일의 유실을 차단'
    [IO.File]::WriteAllBytes($manualFile, $manualBackup)
    $resend = Invoke-Flow $draftScript $resendArgs
    $resendCheck = Invoke-Flow $sendScript (Get-FlowCommand $resend Check)
    $null = Invoke-Flow $draftScript @{ Action = 'mark-sent'; Dir = $draftAgain.dir; Items = '4' }
    $noSend = Invoke-Flow $sendScript (Get-FlowCommand $resend Send $resendCheck.check_id) 1
    Assert-Flow $noSend.result 'not_started' '직접 보냄 기록이 새로 생기면 재발송 승인도 멈춤'
    Assert-Flow $noSend.items[0].reason 'manual_resend_required' '새로 기록된 직접 보냄이 정확한 사유'
    $rows = Get-Content -LiteralPath (Join-Path $root '.상태/kakao-intake/sent.jsonl') -Encoding UTF8
    Assert-Flow @($rows).Count 4 '후속 검토와 차단 중 새 발신 예약이나 결과 행 없음'
    Assert-Flow (Get-FlowHash $confirmed.confirmed_path) $confirmedHash '발송 차단, 대체 목록과 직접 보냄 기록에도 확정 내용 유지'
    # 새 목록은 지난 회차 원본과 확정 이력, 아무 회차도 선택하지 않은 상태까지 고정한다.
    $formerDate = [datetime]::Today.AddDays(10).ToString('yyyy-MM-dd')
    $nearerDate = [datetime]::Today.AddDays(15).ToString('yyyy-MM-dd')
    $currentDate = [datetime]::Today.AddDays(20).ToString('yyyy-MM-dd')
    $laterDate = [datetime]::Today.AddDays(25).ToString('yyyy-MM-dd')
    $sourceDate = [datetime]::Today.AddDays(-20).ToString('yyyy-MM-dd')
    Write-FlowFile '지식/받은자료/회차근거.txt' "회차 근거 합성 안내`n$sourceDate`n구관"
    $basisSource = Invoke-Flow $draftScript @{ Action = 'save-source'; From = '지식/받은자료/회차근거.txt'; Bundle = '회차근거' }
    Write-FlowJson '지식/공지/템플릿/회차근거/묶음.json' @{
        format = 'staff-notice-bundle/1'; id = '회차근거'; name = '회차 근거 합성 공지'; work = '○○캠프'
        source = $basisSource.path.Substring('지식/공지/'.Length); source_sha256 = $basisSource.sha256
        source_values = @{ 날짜 = $sourceDate; 장소 = '구관' }; base_date = '날짜'; created = $stamp
        blanks = @(@{ name = '날짜'; type = 'date' }, @{ name = '장소'; type = 'text' })
        messages = @(@{ no = 1; title = '회차 안내'; target = '조장방'; lines = @(1,3); fills = @(
            @{ blank = '날짜'; format = 'yyyy-MM-dd'; original = $sourceDate; occurrence = 'all' }
            @{ blank = '장소'; original = '구관'; occurrence = 'all' }
        ) })
    }
    $null = Invoke-Flow $draftScript @{ Action = 'build'; Bundle = '회차근거' }
    function New-FlowBasisSession {
        param([string]$Id, [string]$Date, [string]$Location)
        $session = Invoke-Flow $draftScript @{ Action = 'new-session'; Session = $Id; Work = '○○캠프'; BaseDate = $Date }
        $data = Get-Content -LiteralPath (Join-Path $root $session.path) -Raw -Encoding UTF8 | ConvertFrom-Json
        $data.values.날짜 = $Date
        $data.values.장소 = $Location
        Write-FlowJson $session.path $data
        return $session.path
    }
    $null = New-FlowBasisSession '근거_현재' $currentDate '중앙관'
    $basisDraft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '회차근거'; Session = '근거_현재' }
    $bodyPath = "$($basisDraft.dir)/$($basisDraft.items[0].file)"
    $bodyText = [IO.File]::ReadAllText((Join-Path $root $bodyPath))
    $revision = New-FlowRevisionInput @{ texts = @{ '1' = ($bodyText.TrimEnd() + "`n새별관 안내 확인") } }
    $basisDraft = Invoke-Flow $draftScript @{ Action = 'revise'; Dir = $basisDraft.dir; Edits = $revision }
    $basisListArgs = @{ Action = 'review-list'; Dir = $basisDraft.dir }
    $basisReviewArgs = @{ Action = 'review-content'; PrivacySha256 = $script:privacyHash }
    $basisConfirmArgs = @{ Action = 'confirm'; PrivacySha256 = $script:privacyHash }
    $basisList = Invoke-Flow $draftScript $basisListArgs
    $listData = Get-Content -LiteralPath (Join-Path $root $basisList.list_path) -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Flow $listData.previous_selections.Count 1 '선택할 과거 회차가 없어도 검색 조건 저장'
    Assert-Flow $listData.previous_selections[0].selected $null '지난 회차 선택 없음'
    $basisReady = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check)
    $formerPath = New-FlowBasisSession '근거_앞' $laterDate '서관'
    $basisReady = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check)
    Assert-Flow $basisReady.result 'ready' '뒤 회차 추가는 지난 회차 선택에 영향 없음'
    $formerDraft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '회차근거'; Session = '근거_앞' }
    $formerRevision = New-FlowRevisionInput @{ values = @{ 날짜 = $formerDate } }
    $formerDraft = Invoke-Flow $draftScript @{ Action = 'revise'; Dir = $formerDraft.dir; Edits = $formerRevision }
    $formerReview = Invoke-Flow $draftScript ($basisReviewArgs + @{ Dir = $formerDraft.dir })
    $formerConfirmed = Invoke-Flow $draftScript ($basisConfirmArgs + @{ Dir = $formerDraft.dir; ReviewSha256 = $formerReview.review_sha256 })
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Send $basisReady.check_id) 2).reason 'draft_basis_changed' '날짜 확정으로 지난 회차가 새로 선택되면 이전 발송 승인 거부'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Check) 2).reason 'draft_basis_changed' '선택 없음이 바뀌면 이전 목록 점검 거부'

    $basisReview = Invoke-Flow $draftScript ($basisReviewArgs + @{ Dir = $basisDraft.dir })
    [IO.File]::AppendAllText((Join-Path $root $formerPath), "`n", $utf8)
    Assert-Flow (Invoke-Flow $draftScript ($basisConfirmArgs + @{ Dir = $basisDraft.dir; ReviewSha256 = $basisReview.review_sha256 }) 2).error 'content_review_changed' '지난 회차 원본 바이트만 바뀌어도 내용 확정 거부'

    $basisList = Invoke-Flow $draftScript $basisListArgs
    $listData = Get-Content -LiteralPath (Join-Path $root $basisList.list_path) -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Flow $listData.previous_selections[0].selected '근거_앞' '실제로 읽은 지난 회차를 목록에 저장'
    Assert-Flow ($listData.basis_files | Where-Object path -CEQ $formerPath).sha256 (Get-FlowHash $formerPath) '지난 회차 원본의 바이트 해시'
    Assert-Flow ($listData.basis_files | Where-Object path -CEQ $formerConfirmed.confirmed_path).sha256 (Get-FlowHash $formerConfirmed.confirmed_path) '지난 회차 확정 이력의 바이트 해시'
    $basisReady = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check)
    $formerFullPath = Join-Path $root $formerPath
    $formerBytes = [IO.File]::ReadAllBytes($formerFullPath)
    try {
        [IO.File]::AppendAllText($formerFullPath, "`n", $utf8)
        Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Send $basisReady.check_id) 2).reason 'draft_basis_changed' '지난 회차 원본만 바뀌어도 발송 승인 거부'
        Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Check) 2).reason 'draft_basis_changed' '지난 회차 원본만 바뀌어도 목록 점검 거부'
    } finally { [IO.File]::WriteAllBytes($formerFullPath, $formerBytes) }
    $basisReady = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check)
    $formerRevision = New-FlowRevisionInput @{ values = @{ 장소 = '새별관' } }
    $formerDraft = Invoke-Flow $draftScript @{ Action = 'revise'; Dir = $formerDraft.dir; Edits = $formerRevision; RefreshBasis = $true }
    $formerReview = Invoke-Flow $draftScript ($basisReviewArgs + @{ Dir = $formerDraft.dir })
    $null = Invoke-Flow $draftScript ($basisConfirmArgs + @{ Dir = $formerDraft.dir; ReviewSha256 = $formerReview.review_sha256 })
    $fresh = Invoke-Flow $draftScript @{ Action = 'check'; Dir = $basisDraft.dir } 1
    Assert-Flow ($fresh.items.findings | Where-Object code -CEQ 'stale_value').text '새별관' '새로 확정한 지난 장소가 현재 초안에 남아 있으면 차단'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Send $basisReady.check_id) 2).reason 'draft_basis_changed' '지난 장소 변경 뒤 승인 영수증 발신 거부'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Check) 2).reason 'draft_basis_changed' '지난 장소 변경 뒤 기존 목록 점검 거부'

    $revision = New-FlowRevisionInput @{ texts = @{ '1' = $bodyText } }
    $basisDraft = Invoke-Flow $draftScript @{ Action = 'revise'; Dir = $basisDraft.dir; Edits = $revision }
    $basisListArgs.Dir = $basisDraft.dir
    $basisList = Invoke-Flow $draftScript $basisListArgs
    $basisReady = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check)
    $null = New-FlowBasisSession '근거_사이' $nearerDate '중간관'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Send $basisReady.check_id) 2).reason 'draft_basis_changed' '더 가까운 과거 회차가 생기면 발신 거부'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Check) 2).reason 'draft_basis_changed' '더 가까운 과거 회차가 생기면 재점검 거부'

    $basisList = Invoke-Flow $draftScript $basisListArgs
    $listData = Get-Content -LiteralPath (Join-Path $root $basisList.list_path) -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Flow $listData.previous_selections[0].selected '근거_사이' '새 목록은 더 가까운 회차 선택'
    Assert-Flow ($listData.basis_files | Where-Object path -CEQ '지식/공지/회차확정/근거_사이.json').sha256 'missing' '선택된 지난 회차의 확정값 부재도 저장'
    $basisReady = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check)
    $nearerDraft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '회차근거'; Session = '근거_사이' }
    $nearerReview = Invoke-Flow $draftScript ($basisReviewArgs + @{ Dir = $nearerDraft.dir })
    $null = Invoke-Flow $draftScript ($basisConfirmArgs + @{ Dir = $nearerDraft.dir; ReviewSha256 = $nearerReview.review_sha256 })
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Send $basisReady.check_id) 2).reason 'draft_basis_changed' '지난 회차 최초 확정이 같은 값이어도 승인 무효'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $basisList Check) 2).reason 'draft_basis_changed' '지난 회차 최초 확정이 같은 값이어도 목록 점검 거부'
    Assert-Flow @(Get-Content -LiteralPath (Join-Path $root '.상태/kakao-intake/sent.jsonl') -Encoding UTF8).Count 4 '지난 회차 검토와 거부 동안 발신 예약과 결과 행 추가 없음'
    $basisList = Invoke-Flow $draftScript $basisListArgs
    # 반대 시험: 공지 시간 창(00:00-23:59) 끝 뒤나 끝 시각으로 고정하면 제품은 여전히 outside_hours 로 막고 예약하지 않습니다.
    foreach ($late in @('23:59:30', '23:59:00')) {
        Set-NoticeClock $late
        $outside = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check) 1
        Assert-Flow $outside.reason 'outside_hours' "공지 시간 끝 뒤 $late 는 막힘"
        Assert-Flow (($outside.items.reason) -join ',') 'outside_hours' "공지 시간 끝 뒤 $late 항목 이유"
    }
    Assert-Flow @(Get-Content -LiteralPath (Join-Path $root '.상태/kakao-intake/sent.jsonl') -Encoding UTF8).Count 4 '공지 시간 밖 점검은 예약 행 없음'
    Set-NoticeClock '23:58:59'
    $basisReady = Invoke-Flow $sendScript (Get-FlowCommand $basisList Check)
    Assert-Flow $basisReady.result 'ready' '새로 검토한 지난 회차 기준으로 모의 점검 정상'
    $basisSent = Invoke-Flow $sendScript (Get-FlowCommand $basisList Send $basisReady.check_id)
    Assert-Flow $basisSent.items[0].status 'simulated' '새 기준의 모의 발송 정상'
    Write-Output "공지 두 모듈 연결 시험 ${checks}개 확인 통과"
} finally {
    Set-NoticeClock $savedClock
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
