$ErrorActionPreference = 'Stop'
$modules = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$draftScript = Join-Path $modules 'notice/skills/staff-notice-send/notice.ps1'
$sendScript = Join-Path $modules 'kakao-intake/scripts/notice-send.ps1'
if (-not [IO.File]::Exists($sendScript)) {
    throw '공지 연결 시험 대기 — 카카오톡 발신 관문이 아직 없습니다.'
}
$utf8 = [Text.UTF8Encoding]::new($false)
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-notice-flow-' + [Guid]::NewGuid().ToString('N'))
$checks = 0

function Assert-Flow {
    param($Actual, $Expected, [string]$Label)
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대 [$Expected], 실제 [$Actual]" }
    $script:checks++
}

function Invoke-Flow {
    param([string]$Script, [hashtable]$Parameters, [int]$ExpectedCode = 0)
    $json = @(& $Script -WorkDir $root @Parameters)
    $exitCode = $LASTEXITCODE
    Assert-Flow $json.Count 1 '명령 출력 JSON 1개'
    $body = ConvertFrom-Json -InputObject $json[0]
    Assert-Flow $exitCode $ExpectedCode "종료 코드 ($($body.error) $($body.result) $($body.reason) $($body.items.reason))"
    return $body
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

function Get-FlowCommand {
    param($Review, [string]$Mode, [string]$CheckId)
    return @{ ListPath = $Review.list_path; ListSha256 = $Review.list_sha256; Mode = $Mode; CheckId = $CheckId }
}

function Assert-FlowNoSend {
    param([string]$Label)
    $file = Join-Path $root '.상태/kakao-intake/sent.jsonl'
    Assert-Flow ([IO.File]::Exists($file) -and [IO.File]::ReadAllText($file).Trim().Length -gt 0) $false $Label
}

try {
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
    $personDraft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '연결_회차'; Only = '5' }
    $personOnly = Invoke-Flow $draftScript @{ Action = 'review-list'; Dir = $personDraft.dir } 1
    Assert-Flow $personOnly.list_error 'review_no_rooms' '사람 대상만 있으면 자동 발신 목록 없음'
    Assert-Flow ([string]$personOnly.list_path) '' '사람만 있는 목록의 경로 없음'

    $originalText = $text
    $draftPath = "$($draft.dir)/$($checked.items[1].file)"
    $previous = $null
    $lastReady = $null
    $turn = 0
    foreach ($body in @($originalText, "$originalText`n주차는 별관 앞입니다.", $originalText)) {
        $turn++
        if ($previous) {
            $cancel = Invoke-Flow $sendScript (Get-FlowCommand $previous Cancel $lastReady.check_id)
            Assert-Flow $cancel.result 'cancelled' '수정 전에 이전 목록 폐기'
            Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $previous Check) 2).reason 'list_cancelled' '폐기한 목록은 다시 점검할 수 없음'
        }
        Write-FlowFile $draftPath (([string][char]0xFEFF) + "`r`n `t`r`n" + $body.Replace("`n", "`r`n") + "`t `r`n")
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
        Assert-Flow $ready.items[1].text $body '직원이 확인할 여러 줄 본문 전체'
        Assert-Flow $ready.items[1].text_chars $body.Length '확인할 글자 수'
        Assert-Flow $ready.items[1].display.first_line $list.items[1].first_line '요약 첫 줄'
        Assert-Flow ($ready.check_id -cmatch '^[a-f0-9]{32}\z') $true '확인 영수증 번호'
        Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send) 2).reason 'check_missing' '확인 없이 보내기 거부'
        if ($previous) {
            Assert-Flow ($list.list_id -cne $previous.list_id) $true '수정 뒤 새 목록'
            Assert-Flow ($ready.check_id -cne $lastReady.check_id) $true '수정 뒤 새 영수증'
            Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $previous Send $lastReady.check_id) 2).reason 'list_cancelled' '이전 승인으로 발신 불가'
            Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send $lastReady.check_id) 2).reason 'list_cancelled' '다른 목록에 옛 영수증 사용 거부'
        } else {
            $first = $list
            $firstReady = $ready
        }
        $previous = $list
        $lastReady = $ready
        Assert-FlowNoSend "검토 및 수정 $turn 회차에 발신 예약 없음"
    }
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $first Send $firstReady.check_id) 2).reason 'list_cancelled' '문구를 원래대로 되돌려도 첫 점검 재사용 불가'

    # 취소 후 같은 글을 보내려면 검토를 처음부터 시작한다.
    $wrongCancel = Get-FlowCommand $list Cancel $ready.check_id
    $wrongCancel.ListSha256 = $first.list_sha256
    Assert-Flow (Invoke-Flow $sendScript $wrongCancel 2).reason 'check_mismatch' '다른 목록의 해시로 폐기 거부'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Cancel $ready.check_id)).result 'cancelled' '직원 취소'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Cancel $ready.check_id) 2).reason 'list_cancelled' '취소 기록 보존'
    Assert-Flow (Invoke-Flow $sendScript (Get-FlowCommand $list Send $ready.check_id) 2).reason 'list_cancelled' '취소 후 발신 불가'
    Assert-FlowNoSend '취소 후 발신 예약 없음'
    $list = Invoke-Flow $draftScript $inputs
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
    Assert-Flow $listData.basis_files.Count 8 '회차, 묶음, 원본, 템플릿 셋과 연쇄순서 우선순위'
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
            try {
                if ($variant -ceq 'changed') { [IO.File]::AppendAllText($path, "`n", $utf8) }
                else { [IO.File]::Delete($path) }
                $rejected = Invoke-Flow $sendScript $send 2
                Assert-Flow $rejected.result 'rejected' "기준 $variant 점검 거부"
                Assert-Flow $rejected.reason 'draft_basis_changed' "기준 $variant 점검 이유"
                Assert-Flow ([string]$rejected.check_id) '' '새 점검 영수증 없음'
                $approvedSend = $send.Clone()
                $approvedSend.Mode = 'Send'
                $approvedSend.CheckId = $ready.check_id
                $rejected = Invoke-Flow $sendScript $approvedSend 2
                Assert-Flow $rejected.reason 'draft_basis_changed' "기준 $variant 발신 거부"
            } finally { [IO.File]::WriteAllBytes($path, $original) }
        }
    }
    $send.Mode = 'Send'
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
    Assert-Flow (($history.rows.no | Sort-Object) -join ',') '2,4' '남은 목록에서 초안 번호 찾기'
    Write-Output "공지 두 모듈 연결 시험 ${checks}개 확인 통과"
} finally {
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
