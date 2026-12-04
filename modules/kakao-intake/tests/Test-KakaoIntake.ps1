[CmdletBinding()]
param()

$scriptRoot = Join-Path (Split-Path $PSScriptRoot) 'scripts'
. (Join-Path $scriptRoot 'common.ps1')
. (Join-Path $scriptRoot 'reply-policy.ps1')
$script:assertions = 0
# PowerShell 5.1이 임시 한글 스크립트를 읽도록 BOM을 넣는다.
$ps1Utf8 = New-Object System.Text.UTF8Encoding($true)

function Assert-Equal {
    param($Actual, $Expected, [string]$Label)
    $script:assertions++
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대값 [$Expected], 결과 [$Actual]" }
}

function Write-FixtureJson {
    param([string]$Path, $Object)
    [IO.File]::WriteAllText($Path, (ConvertTo-Json -InputObject $Object -Depth 12), $script:KakaoUtf8)
}

function Write-PolicyFixture {
    param($Rules)
    $fence = [string][char]96 * 3
    $json = ConvertTo-Json -InputObject @{ rules = @($Rules) } -Depth 10
    [IO.File]::WriteAllText($policyPath, "$($fence)kakao-auto-reply-json`n$json`n$fence`n", $script:KakaoUtf8)
}

function Invoke-Intake {
    ConvertFrom-KakaoJson (& (Join-Path $scriptRoot 'intake.ps1') -WorkDir $root -Since $floor.ToString('o'))
}

function Invoke-Guard {
    param([string]$RawId, [string]$RuleId = 'camp-place', [switch]$TestMode)
    $message = $messages | Where-Object { $_.raw_id -ceq $RawId }
    ConvertFrom-KakaoJson (& (Join-Path $scriptRoot 'send-guarded.ps1') -WorkDir $root -Day $collected.day `
        -MessageHash $message.message_hash -RuleId $RuleId -BatchId $collected.batch_id -TestMode:$TestMode)
}

$root = Join-Path ([IO.Path]::GetTempPath()) ("staff-kakao-$([Guid]::NewGuid().ToString('N'))")
try {
    $org = Join-Path (Join-Path $root '기관설정') '카톡'
    $local = Join-Path (Join-Path $root '내설정') '카톡'
    $inbox = Join-Path $local '내보낸대화'
    $knowledge = Join-Path $root '지식'
    foreach ($dir in @($org, $inbox, $knowledge)) { $null = [IO.Directory]::CreateDirectory($dir) }
    $settingsPath = Join-Path $org '방목록.json'
    $policyPath = Join-Path $org '자동답장_기준.md'
    $localPath = Join-Path $local '실행설정.json'
    $fixturePath = Join-Path $inbox '합성자료.json'
    $exportPath = Join-Path $inbox '예시.txt'
    $state = Join-Path (Join-Path $root '.상태') 'kakao-intake'
    $sentPath = Join-Path $state 'sent.jsonl'
    $logPath = Join-Path $state 'send-log.jsonl'
    $seenPath = Join-Path $state 'seen.json'
    $roomName = '○○센터 캠프 A'
    $exportRoom = '○○센터 파일 시험방'
    $now = [DateTimeOffset]::Now
    $floor = $now.AddDays(-1)
    $time = $now.AddMinutes(-5).ToString('o')
    $place = '장소: ○○센터 본관 2층'
    $supplies = '준비물: 필기구, 개인 물병'
    $startsAt = ConvertTo-KakaoTime $now.AddHours(1).ToString('yyyy-MM-ddTHH:mm:00zzz')
    $start = Get-KakaoAnswerLine 'time' ([pscustomobject]@{ starts_at = $startsAt.ToString('o') }) $now
    $noticePath = Join-Path $knowledge '공지.md'
    $noticeMeta = [ordered]@{ id = 'camp-notice'; approved = $true; valid_from = $now.AddHours(-3).ToString('o'); valid_until = $now.AddHours(4).ToString('o') }
    function Write-NoticeFixture {
        $fence = [string][char]96 * 3
        $metaJson = ConvertTo-Json -InputObject $noticeMeta -Compress
        [IO.File]::WriteAllText($noticePath, "$($fence)kakao-notice-json`n$metaJson`n$fence`n`n$place`n$supplies`n$start`n", $script:KakaoUtf8)
    }
    Write-NoticeFixture

    $fakeRoom = [ordered]@{
        name = $roomName; members = 3; adapter = 'fake'
        input_file = '내설정/카톡/내보낸대화/합성자료.json'
        auto_reply = $true; hourly_limit = 1
    }
    $settings = [ordered]@{
        auto_reply_enabled = $true
        rooms = @(
            $fakeRoom
            @{
                name = $exportRoom; members = 3; adapter = 'export-file'
                input_file = '내설정/카톡/내보낸대화/예시.txt'; auto_reply = $true
            }
            @{ name = '○○센터 자동 읽기 시험방'; members = 2; adapter = 'uia' }
        )
    }
    Write-FixtureJson $settingsPath $settings
    $sources = [ordered]@{
        'place-1' = '장소가 어디인가요?'
        'place-2' = '어디로 가면 되나요?'
        'place-3' = '장소가 어디예요?'
        'supplies' = '준비물이 무엇인가요?'
        'start' = '몇 시에 시작하나요?'
        'money' = '장소가 어디인가요? 참가비는 얼마예요?'
        'private' = '홍길동 참석 여부를 알려 주세요.'
        'change' = '몇 시에 시작하나요? 시간을 바꿔 주세요.'
        'complaint' = "준비물이 무엇인가요?`n안내에 불만이 있어요."
        'unknown' = '주차할 수 있나요?'
    }
    $rows = foreach ($entry in $sources.GetEnumerator()) {
        [ordered]@{ room = $roomName; sender = '홍길동'; time = $time; text = $entry.Value; raw_id = $entry.Key }
    }
    $duplicate = [ordered]@{ room = $roomName; sender = '홍길동'; time = $time; text = $sources['place-1']; raw_id = 'duplicate-raw' }
    $fixture = [ordered]@{
        observed = @(@{ room = $roomName; members = 3 }); messages = @($rows) + @($duplicate) + @($rows[0])
    }
    Write-FixtureJson $fixturePath $fixture

    $rules = @(
        [ordered]@{
            id = 'camp-place'; approved = $true; answer = @{ value = '○○센터 본관 2층' }; notice_id = 'camp-notice'; notice_line_number = 5; room = $roomName; type = 'place'; questions = @($sources['place-1'], $sources['place-2'], $sources['place-3'])
            valid_from = $now.AddHours(-2).ToString('o'); valid_until = $now.AddHours(2).ToString('o')
            notice_file = '지식/공지.md'; notice_line = $place; reply_template = '{공지원문}'
        }
        @{
            id = 'camp-supplies'; approved = $true; answer = @{ items = @('필기구', '개인 물병') }; notice_id = 'camp-notice'; notice_line_number = 6; room = $roomName; type = 'supplies'; questions = @($sources['supplies'])
            valid_from = $now.AddHours(-2).ToString('o'); valid_until = $now.AddHours(2).ToString('o')
            notice_file = '지식/공지.md'; notice_line = $supplies; reply_template = '{공지원문}'
        }
        @{
            id = 'camp-time'; approved = $true; answer = @{ starts_at = $startsAt.ToString('o') }; notice_id = 'camp-notice'; notice_line_number = 7; room = $roomName; type = 'time'; questions = @($sources['start'])
            valid_from = $now.AddHours(-2).ToString('o'); valid_until = $now.AddHours(2).ToString('o')
            notice_file = '지식/공지.md'; notice_line = $start; reply_template = '{공지원문}'
        }
    )
    Write-PolicyFixture $rules

    $exportDate = $now.AddMinutes(-10)
    $dateLine = $exportDate.ToString('yyyy년 M월 d일')
    $clock = $exportDate.ToString('H:mm')
    $exportText = "$exportRoom 님과 카카오톡 대화`r`n저장한 날짜 : 예시`r`n`r`n--------------- $dateLine ---------------`r`n[홍길동] [$clock] 안내를`r`n확인했습니다.`r`n[홍길동] [$clock] 같은 글`r`n[홍길동] [$clock] 같은 글`r`n홍길동님이 들어왔습니다.`r`n홍길동님이 나갔습니다.`r`n"
    [IO.File]::WriteAllText($exportPath, $exportText, [Text.Encoding]::Unicode)

    $collected = Invoke-Intake
    Assert-Equal $collected.rooms[0].status 'ok' '가짜 읽기'
    Assert-Equal $collected.rooms[1].status 'ok' 'UTF-16 내보내기'
    Assert-Equal $collected.rooms[2].status 'read_error' '합성 시험에는 열린 카카오톡 방이 없음'
    Assert-Equal $collected.new_count ($sources.Count + 6) '원본 ID가 같으면 중복 제거하고 별개의 동일 문구 두 건은 보존'
    Assert-Equal $collected.new_hashes.Count $collected.new_count '이번 호출에서 수집한 글의 해시만 전달'
    $messages = @(Read-KakaoJsonLines $collected.messages_path)
    Assert-Equal (($messages | Where-Object { $_.room -ceq $exportRoom -and $_.text -like '안내를*' }).text) "안내를`n확인했습니다." '여러 줄 본문 보존'
    Assert-Equal ((Read-KakaoJson $seenPath).hashes.Count) ($sources.Count + 6) '수집 해시 기록'

    $preview = Invoke-Guard 'place-1'
    Assert-Equal $preview.result 'test_mode' '내 설정이 없을 때 시험 모드'
    Assert-Equal $preview.reply_text "[AI가 답변드립니다]`n$place" '표시와 공지 원문 강제'
    Assert-Equal $preview.evidence.notice_line $place '근거 원문 보존'
    Assert-Equal (@(Read-KakaoJsonLines $sentPath).Count) 0 '시험 모드에서 발신 예약 금지'
    Assert-Equal (Invoke-Guard 'start' -RuleId 'camp-time').reply_text "[AI가 답변드립니다]`n$start" '시작 시간 규칙'
    Assert-Equal (Invoke-Guard 'supplies' -RuleId 'camp-supplies').reply_text "[AI가 답변드립니다]`n$supplies" '준비물 규칙'

    foreach ($kind in @('money', 'private', 'change', 'complaint', 'unknown')) {
        Assert-Equal (Invoke-Guard $kind).result 'human_review' "$kind 자동 답장 금지"
    }
    Assert-Equal (Invoke-Guard 'place-1' -RuleId 'unregistered').result 'no_matching_rule' '등록하지 않은 기준 거부'
    $rules[0].notice_line = '장소: 다른 곳'
    Write-PolicyFixture $rules
    Assert-Equal (Invoke-Guard 'place-1').result 'evidence_invalid' '공지 원문과 다른 답은 거부'
    $rules[0].notice_line = $place
    $otherRule = ConvertFrom-KakaoJson (ConvertTo-Json -InputObject $rules[0] -Depth 10)
    $otherRule.id = 'camp-alternate'
    Write-PolicyFixture ($rules + @($otherRule))
    Assert-Equal (Invoke-Guard 'place-1').result 'no_matching_rule' '겹치는 규칙 거부'
    $safeQuestions = $rules[0].questions
    $rules[0].questions = @($sources['place-1'], $sources['money'])
    Write-PolicyFixture $rules
    Assert-Equal (Invoke-Guard 'money').result 'human_review' '기준에 금지 질문을 넣어도 거부'
    Assert-Equal (Invoke-Guard 'place-1').result 'rules_invalid' '위험한 질문이 섞인 규칙 거부'
    $rules[0].questions = $safeQuestions
    Write-PolicyFixture $rules

    Write-FixtureJson $localPath @{ test_mode = $false }
    Assert-Equal (Invoke-Guard 'place-1' -TestMode).result 'test_mode' '한 번만 시험 모드'
    $settings.auto_reply_enabled = $false
    Write-FixtureJson $settingsPath $settings
    Assert-Equal (Invoke-Guard 'place-1').result 'org_auto_reply_off' '기관 스위치 차단'
    $settings.auto_reply_enabled = $true
    $fakeRoom.auto_reply = $false
    Write-FixtureJson $settingsPath $settings
    Assert-Equal (Invoke-Guard 'place-1').result 'room_auto_reply_off' '개별 방 스위치 차단'
    $fakeRoom.auto_reply = $true
    $settings.reply_prefix = '   '
    Write-FixtureJson $settingsPath $settings
    Assert-Equal (Invoke-Guard 'place-1').result 'prefix_invalid' '빈 표시 차단'
    $settings.reply_prefix = '[○○센터 AI 안내]'
    Write-FixtureJson $settingsPath $settings

    $fixture.observed = @(@{ room = '○○센터 캠프 a'; members = 3 })
    Write-FixtureJson $fixturePath $fixture
    Assert-Equal (Invoke-Guard 'place-1').result 'room_mismatch' '이름이 다른 방 거부'
    $fixture.observed = @(@{ room = "$roomName$([char]0x200b)"; members = 3 })
    Write-FixtureJson $fixturePath $fixture
    Assert-Equal (Invoke-Guard 'place-1').result 'room_mismatch' '보이지 않는 문자가 포함된 다른 방 거부'
    $fixture.observed = @(@{ room = $roomName; members = 4 })
    Write-FixtureJson $fixturePath $fixture
    Assert-Equal (Invoke-Guard 'place-1').result 'room_mismatch' '인원 수가 다른 방 거부'
    $fixture.observed = @(@{ room = $roomName; members = 3 }, @{ room = $roomName; members = 3 })
    Write-FixtureJson $fixturePath $fixture
    Assert-Equal (Invoke-Guard 'place-1').result 'room_mismatch' '같은 이름의 방이 여럿이면 거부'
    Assert-Equal (@(Read-KakaoJsonLines $sentPath).Count) 0 '방과 설정이 다르면 발신 예약 금지'

    $fixture.observed = @(@{ room = $roomName; members = 3 })
    Write-FixtureJson $fixturePath $fixture
    $receipt = Invoke-Guard 'place-1'
    Assert-Equal $receipt.result 'simulated' '검증 뒤 모의 전송'
    Assert-Equal $receipt.reply_text "[AI가 답변드립니다]`n[○○센터 AI 안내]`n$place" '기관 표시 반영'
    Assert-Equal $receipt.adapter_evidence 'fake_simulated_receipt' '모의 전송 영수증'
    Assert-Equal (Invoke-Guard 'place-1').result 'already_attempted' '같은 글에 두 번 답장 금지'
    Assert-Equal (Invoke-Guard 'place-2').result 'hourly_limit' '같은 방 시간당 상한'
    $fakeRoom.hourly_limit = 2
    Write-FixtureJson $settingsPath $settings
    $fixture.unknown_send_result = $true
    Write-FixtureJson $fixturePath $fixture
    Assert-Equal (Invoke-Guard 'place-2').result 'send_unconfirmed' '전송 결과 미확인 기록'
    Assert-Equal (Invoke-Guard 'place-2').result 'already_attempted' '결과 미확인 건 자동 재발신 금지'
    Assert-Equal (Invoke-Guard 'place-3').result 'hourly_limit' '결과 미확인 건도 시간당 상한에 반영'
    Assert-Equal (@(Read-KakaoJsonLines $sentPath).Count) 4 '예약과 최종 상태 기록'
    Assert-Equal (@(Read-KakaoJsonLines $logPath | Where-Object { $_.result -ceq 'simulated' }).Count) 1 '감사 기록에 모의 전송 포함'

    $sameDay = Invoke-Intake
    Assert-Equal $sameDay.new_count 0 '다시 읽을 때 중복 방지'
    Assert-Equal $sameDay.new_hashes.Count 0 '재실행에서 앞선 글을 새 후보로 전달하지 않음'
    Assert-Equal (Invoke-Guard 'start' -RuleId 'camp-time').result 'not_current_batch' '앞 수집 회차의 글 발신 거부'
    Assert-Equal (Invoke-Guard 'start' -RuleId 'camp-time' -TestMode).result 'test_mode' '이전 회차 글도 명시한 시험 문구 확인 가능'

    [IO.File]::WriteAllText($exportPath, $exportText.Replace($exportRoom, '다른 시험방'), $script:KakaoUtf8)
    Assert-Equal (Invoke-Intake).rooms[1].status 'read_error' '다른 방 내보내기 거부'
    [IO.File]::WriteAllText($exportPath, $exportText, [Text.Encoding]::GetEncoding(949))
    Assert-Equal (Invoke-Intake).rooms[1].status 'ok' 'CP949 내보내기'
    Assert-Equal (Invoke-Intake).new_count 0 '인코딩이 달라도 중복 방지'

    $pendingPath = Join-Path $state 'pending-intake.json'
    Write-FixtureJson $pendingPath @{ day = $collected.day; messages = $messages; room_starts = @((Read-KakaoJson $seenPath).room_starts) }
    [IO.File]::Delete($seenPath)
    $replayed = Invoke-Intake
    Assert-Equal $replayed.new_count ($sources.Count + 6) '복구한 미처리 글도 다음 작업으로 전달'
    Assert-Equal $replayed.recovered_count ($sources.Count + 6) '복구 건수 표시'
    Assert-Equal $replayed.new_hashes.Count $replayed.new_count '복구 후보 전부 전달'
    Assert-Equal (@(Read-KakaoJsonLines $replayed.messages_path).Count) ($sources.Count + 6) '중단된 수집 재실행에서 결과 중복 방지'
    Assert-Equal (Read-KakaoJson $seenPath).hashes.Count ($sources.Count + 6) '중단된 수집 상태 복구'
    Assert-Equal ([IO.File]::Exists($pendingPath)) $false '복구 후 대기 기록 정리'

    $collected = $replayed
    $fakeRoom.hourly_limit = 20
    $fixture.unknown_send_result = $false
    Write-FixtureJson $settingsPath $settings
    Write-FixtureJson $fixturePath $fixture
    Assert-Equal (Invoke-Guard 'supplies' -RuleId 'camp-supplies').result 'simulated' '복구한 미처리 글의 후속 모의 발신'

    # 코드 검수 5·6·7: 동일 분의 두 글, 원본 ID, 시스템 안내, TXT의 대상 확인 한계.
    $twins = @($messages | Where-Object { $_.room -ceq $exportRoom -and $_.text -ceq '같은 글' })
    Assert-Equal $twins.Count 2 '같은 사람이 같은 분에 같은 글을 두 번 보낸 경우 보존'
    Assert-Equal ($twins[0].message_hash -cne $twins[1].message_hash) $true '출현 순서를 해시에 반영'
    Assert-Equal $twins[0].occurrence 1 '첫 번째 출현'
    Assert-Equal $twins[1].occurrence 2 '두 번째 출현'
    $systems = @($messages | Where-Object { $_.message_type -ceq 'system' })
    Assert-Equal $systems.Count 2 '입장과 퇴장 안내를 별개 유형으로 저장'
    Assert-Equal $systems[0].time_source 'previous_context' '시스템 안내 시각은 앞 문맥에서 추정한 값으로 표시'
    Assert-Equal ($messages | Where-Object { $_.raw_id -ceq 'place-1' }).message_hash.Length 64 '원본 ID의 반복은 한 글로 보존'
    Assert-Equal (Get-KakaoReply (Get-KakaoPaths $root) $systems[0] 'camp-place' $now).reason 'human_review' '시스템 안내에는 자동 답장 금지'
    Assert-Equal $collected.rooms[1].target_verification 'name_only' 'TXT 방 이름만 확인함을 표시'
    Assert-Equal $collected.rooms[1].members_verified $false 'TXT 인원 수 확인 불가 표시'

    # 코드 검수 2·3: 고정 AI 표시와 승인된 유형별 구조·공지 줄·유효 기간·개인정보 꼴.
    $settings.reply_prefix = '[센터 안내]'
    Write-FixtureJson $settingsPath $settings
    Assert-Equal (Invoke-Guard 'start' -RuleId 'camp-time' -TestMode).reply_text "[AI가 답변드립니다]`n[센터 안내]`n$start" '기관이 일반 문구를 넣어도 AI 표시가 맨 앞'
    $settings.reply_prefix = '[name@example.com]'
    Write-FixtureJson $settingsPath $settings
    Assert-Equal (Invoke-Guard 'start' -RuleId 'camp-time' -TestMode).result 'prefix_invalid' '기관 추가 문구의 개인정보 꼴도 거부'
    $settings.reply_prefix = '[○○센터 AI 안내]'
    Write-FixtureJson $settingsPath $settings
    $rules[0].approved = $false
    Write-PolicyFixture $rules
    Assert-Equal (Invoke-Guard 'place-3' -TestMode).result 'rules_invalid' '미승인 규칙 거부'
    $rules[0].approved = $true
    $rules[0].notice_line_number = 6
    Write-PolicyFixture $rules
    Assert-Equal (Invoke-Guard 'place-3' -TestMode).result 'evidence_invalid' '지정한 줄 번호와 공지 원문 대조'
    $rules[0].notice_line_number = 5
    $rules[0].answer = @{ items = @('필기구') }
    Write-PolicyFixture $rules
    Assert-Equal (Invoke-Guard 'place-3' -TestMode).result 'evidence_invalid' '유형과 다른 답 구조 거부'
    $rules[0].answer = @{ value = '○○센터 본관 2층' }
    $rules[0].valid_until = $now.AddMinutes(-1).ToString('o')
    Write-PolicyFixture $rules
    Assert-Equal (Invoke-Guard 'place-3' -TestMode).result 'no_matching_rule' '끝난 답장 규칙 거부'
    $rules[0].valid_until = $now.AddHours(2).ToString('o')
    Write-PolicyFixture $rules
    $noticeMeta.valid_until = $now.AddMinutes(-1).ToString('o')
    Write-NoticeFixture
    Assert-Equal (Invoke-Guard 'place-3' -TestMode).result 'evidence_invalid' '규칙 기간이 남아도 끝난 원본 공지 거부'
    $noticeMeta.valid_until = $now.AddHours(4).ToString('o')
    $noticeMeta.approved = $false
    Write-NoticeFixture
    Assert-Equal (Invoke-Guard 'place-3' -TestMode).result 'evidence_invalid' '승인하지 않은 원본 공지 거부'
    $noticeMeta.approved = $true
    Write-NoticeFixture
    $safeStart = $start
    $start = Get-KakaoAnswerLine 'time' ([pscustomobject]@{ starts_at = $now.AddMinutes(-1).ToString('o') }) $now.AddHours(-1)
    $rules[2].answer.starts_at = $now.AddMinutes(-1).ToString('yyyy-MM-ddTHH:mm:00zzz')
    $rules[2].notice_line = $start
    Write-NoticeFixture
    Write-PolicyFixture $rules
    Assert-Equal (Invoke-Guard 'start' -RuleId 'camp-time' -TestMode).result 'evidence_invalid' '공지와 규칙의 기간이 남아도 이미 시작한 시간 안내 거부'
    $start = $safeStart
    $rules[2].answer.starts_at = $startsAt.ToString('o')
    $rules[2].notice_line = $start
    $safePlace = $place
    $privateSamples = @(
        ('0' + '10' + '1234' + '5678'),
        ('0' + '10-1234-5678'),
        ('900101' + '-1234567'),
        ('900101' + '1234567'),
        'name@example.com',
        '계좌 123-456-789',
        '이름 홍길동',
        '생년월일 2000년 1월 1일'
    )
    foreach ($privateValue in $privateSamples) {
        $place = "장소: ○○센터 $privateValue"
        $rules[0].notice_line = $place
        $rules[0].answer = @{ value = "○○센터 $privateValue" }
        Write-NoticeFixture
        Write-PolicyFixture $rules
        Assert-Equal (Invoke-Guard 'place-3' -TestMode).result 'evidence_invalid' '개인정보 꼴이 섞인 공지 거부'
    }
    $place = $safePlace
    $rules[0].notice_line = $place
    $rules[0].answer = @{ value = '○○센터 본관 2층' }
    Write-NoticeFixture
    Write-PolicyFixture $rules

    # 코드 검수 1·4: 유실·손상·잘림·표식 손실과 시계 변경을 실제 발신 경로로 재현한다.
    $markerPath = Join-Path $state 'send-initialized.json'
    $currentPath = Join-Path $state 'current-intake.json'
    $savedLedger = [IO.File]::ReadAllText($sentPath, $script:KakaoUtf8)
    $savedMarker = [IO.File]::ReadAllText($markerPath, $script:KakaoUtf8)
    $savedBatch = [IO.File]::ReadAllText($currentPath, $script:KakaoUtf8)
    function Restore-SendFixture {
        [IO.File]::WriteAllText($sentPath, $savedLedger, $script:KakaoUtf8)
        [IO.File]::WriteAllText($markerPath, $savedMarker, $script:KakaoUtf8)
        [IO.File]::WriteAllText($currentPath, $savedBatch, $script:KakaoUtf8)
    }
    [IO.File]::Delete($sentPath)
    Assert-Equal (Invoke-Guard 'place-3').result 'send_history_invalid' '발신 기록 유실 시 차단'
    Restore-SendFixture
    [IO.File]::Delete($markerPath)
    Assert-Equal (Invoke-Guard 'place-3').result 'send_history_invalid' '초기화 표식 유실 시 차단'
    [IO.File]::Delete($sentPath)
    $null = Invoke-Intake
    Assert-Equal ([IO.File]::Exists($sentPath)) $false '기존 사용 흔적이 있으면 기록을 자동 초기화하지 않음'
    Restore-SendFixture
    foreach ($damaged in @('', '{', ($savedLedger -split "`n")[0] + "`n", $savedLedger.Replace('reserved', 'sent'))) {
        [IO.File]::WriteAllText($sentPath, $damaged, $script:KakaoUtf8)
        Assert-Equal (Invoke-Guard 'place-3').result 'send_history_invalid' '발신 기록의 빈 파일·깨진 JSON·부분 삭제·내용 변조 차단'
        Restore-SendFixture
    }
    [IO.File]::WriteAllText($markerPath, '{', $script:KakaoUtf8)
    Assert-Equal (Invoke-Guard 'place-3').result 'send_history_invalid' '초기화 표식 손상 차단'
    Restore-SendFixture
    foreach ($field in @('version', 'id', 'sha256', 'count')) {
        $brokenShape = ConvertFrom-KakaoJson $savedMarker
        $brokenShape.$field = @()
        Write-FixtureJson $markerPath $brokenShape
        Assert-Equal (Invoke-Guard 'place-3').result 'send_history_invalid' '초기화 표식의 빈 배열 필드 거부'
        Restore-SendFixture
    }
    foreach ($field in @('boot', 'ticks', 'frequency', 'utc')) {
        $brokenShape = ConvertFrom-KakaoJson $savedMarker
        $brokenShape.clock.$field = @()
        Write-FixtureJson $markerPath $brokenShape
        Assert-Equal (Invoke-Guard 'place-3').result 'send_history_invalid' '시각 표식의 잘못된 필드 구조 거부'
        Restore-SendFixture
    }
    foreach ($hours in @(-2, 2)) {
        $changedClock = ConvertFrom-KakaoJson $savedMarker
        $changedClock.clock.utc = (ConvertTo-KakaoTime $changedClock.clock.utc).AddHours($hours).ToString('o')
        Write-FixtureJson $markerPath $changedClock
        Assert-Equal (Invoke-Guard 'place-3').result 'clock_changed' '앞뒤 두 시간 시계 변경 차단'
        $latched = Read-KakaoJson $markerPath
        Assert-Equal $latched.clock_blocked $true '시계 변경 차단 상태를 영구 기록'
        $latched.clock = (ConvertFrom-KakaoJson $savedMarker).clock
        Write-FixtureJson $markerPath $latched
        Assert-Equal (Invoke-Guard 'place-3').result 'clock_changed' '시계를 되돌려도 자동 발신을 재개하지 않음'
        Restore-SendFixture
    }
    $rebooted = ConvertFrom-KakaoJson $savedMarker
    $rebooted.clock.boot = 'synthetic-other-boot'
    Write-FixtureJson $markerPath $rebooted
    Assert-Equal (Invoke-Guard 'place-3').result 'simulated' '정상 재부팅 뒤 새 기준으로 모의 발신 재개'
    Assert-Equal (Read-KakaoJson $markerPath).clock.boot (Get-KakaoClock).boot '재부팅 뒤 현재 시작 정보를 보관'
    Restore-SendFixture
    $rebooted.clock.utc = [DateTimeOffset]::UtcNow.AddHours(2).ToString('o')
    Write-FixtureJson $markerPath $rebooted
    Assert-Equal (Invoke-Guard 'place-3').result 'clock_changed' '재부팅해도 과거로 바뀐 시각은 차단'
    Restore-SendFixture
    $rebooted = ConvertFrom-KakaoJson $savedMarker
    $rebooted.clock.boot = 'synthetic-other-boot'
    $rebooted.clock_blocked = $true
    Write-FixtureJson $markerPath $rebooted
    Assert-Equal (Invoke-Guard 'place-3').result 'clock_changed' '재부팅이 기존 시각 차단을 해제하지 않음'
    Restore-SendFixture

    # 절전 시간도 포함하는 Windows 경과 시계와 재부팅 경계를 합성한다.
    $beforeSleep = [pscustomobject]@{ boot = 'same-boot'; utc = $now.ToString('o'); ticks = [long]100000; frequency = 1000; counter = 'windows-uptime-v1' }
    $afterSleep = [pscustomobject]@{ boot = 'same-boot'; utc = $now.AddHours(8).ToString('o'); ticks = [long]28900000; frequency = 1000; counter = 'windows-uptime-v1' }
    Assert-Equal (Test-KakaoClockChange $beforeSleep $afterSleep) $false '8시간 절전 뒤 정상 경과는 차단하지 않음'
    $afterSleep.utc = $now.AddHours(10).ToString('o')
    Assert-Equal (Test-KakaoClockChange $beforeSleep $afterSleep) $true '절전 후에도 실제 두 시간 급변은 차단'
    $afterSleep.utc = $now.AddHours(8).ToString('o')
    $afterSleep.counter = 'stopwatch-v1'
    Assert-Equal (Test-KakaoClockChange $beforeSleep $afterSleep) $false '계측 방식 전환만으로 차단하지 않음'
    if ($env:OS -eq 'Windows_NT') {
        Assert-Equal (Get-KakaoClock).counter 'windows-uptime-v1' 'Windows는 절전 포함 경과 시계 사용'
        Assert-Equal (Get-KakaoClock).frequency 1000 'Windows 경과 시계는 밀리초 단위'
    }

    # 같은 규칙의 표시 이름은 달라도 되고, 실제 오프셋·날짜·전환·델타는 지문을 바꾼다.
    $offset = [TimeSpan]::FromHours(2)
    $startDay = [datetime]'2024-01-01'
    $endDay = [datetime]'2030-12-31'
    $transitionTime = [datetime]::MinValue.AddHours(2)
    $start = [TimeZoneInfo+TransitionTime]::CreateFloatingDateRule($transitionTime, 3, 2, [DayOfWeek]::Sunday)
    $end = [TimeZoneInfo+TransitionTime]::CreateFixedDateRule($transitionTime, 10, 20)
    $rule = [TimeZoneInfo+AdjustmentRule]::CreateAdjustmentRule($startDay, $endDay, [TimeSpan]::FromHours(1), $start, $end)
    $zone = [TimeZoneInfo]::CreateCustomTimeZone('Synthetic Zone', $offset, '시험 표시', '시험 표준', '시험 여름', @($rule))
    $localized = [TimeZoneInfo]::CreateCustomTimeZone('Synthetic Zone', $offset, 'Display', 'Standard', 'Daylight', @($rule))
    Assert-Equal ($zone.ToSerializedString() -ceq $localized.ToSerializedString()) $false '옛 지문은 다른 표시 이름에 영향받음'
    $zoneHash = Get-KakaoZoneRulesHash $zone
    Assert-Equal (Get-KakaoZoneRulesHash $localized) $zoneHash '같은 규칙의 표시 이름 차이 무시'

    $otherStart = [TimeZoneInfo+TransitionTime]::CreateFixedDateRule($transitionTime, 3, 2)
    $binding = [Reflection.BindingFlags]'Static, Public, NonPublic'
    $baseDeltaFactory = [TimeZoneInfo+AdjustmentRule].GetMethod('CreateAdjustmentRule', $binding, $null, [type[]]@(
        [datetime], [datetime], [TimeSpan], [TimeZoneInfo+TransitionTime], [TimeZoneInfo+TransitionTime], [TimeSpan]
    ), $null)
    $baseDeltaRule = $baseDeltaFactory.Invoke($null, [object[]]@($startDay, $endDay, $rule.DaylightDelta, $start, $end, [TimeSpan]::FromMinutes(30)))
    $changedRules = @(
        [TimeZoneInfo+AdjustmentRule]::CreateAdjustmentRule($startDay.AddYears(1), $endDay, $rule.DaylightDelta, $start, $end)
        [TimeZoneInfo+AdjustmentRule]::CreateAdjustmentRule($startDay, $endDay, [TimeSpan]::FromMinutes(30), $start, $end)
        [TimeZoneInfo+AdjustmentRule]::CreateAdjustmentRule($startDay, $endDay, $rule.DaylightDelta, $otherStart, $end)
        $baseDeltaRule
    )
    foreach ($changedRule in $changedRules) {
        $changedZone = [TimeZoneInfo]::CreateCustomTimeZone($zone.Id, $offset, '시험 표시', '시험 표준', '시험 여름', @($changedRule))
        Assert-Equal ((Get-KakaoZoneRulesHash $changedZone) -ceq $zoneHash) $false '조정 기간·전환 방식·두 델타가 각각 지문을 바꿈'
    }
    $changedBase = [TimeZoneInfo]::CreateCustomTimeZone($zone.Id, $offset.Add([TimeSpan]::FromMinutes(30)), '시험 표시', '시험 표준', '시험 여름', @($rule))
    Assert-Equal ((Get-KakaoZoneRulesHash $changedBase) -ceq $zoneHash) $false '기본 오프셋 변화 감지'

    $parentClock = Get-KakaoClock
    $clockJob = Start-Job -ScriptBlock {
        param($Common)
        [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo('fr-FR')
        [Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]::GetCultureInfo('fr-FR')
        . $Common
        Get-KakaoClock
    } -ArgumentList (Join-Path $scriptRoot 'common.ps1')
    try { $childClock = Receive-Job -Job $clockJob -Wait -ErrorAction Stop }
    finally { Remove-Job -Job $clockJob }
    Assert-Equal $childClock.time_zone_rules $parentClock.time_zone_rules '다른 로캘의 별도 프로세스 실제 시간대 지문 일치'
    Assert-Equal (Test-KakaoClockChange $parentClock $childClock) $false '별도 프로세스의 정상 경과는 차단하지 않음'

    $previousClock = $parentClock.PSObject.Copy()
    $previousClock.time_zone_rules = $zoneHash
    $changedClock = $previousClock.PSObject.Copy()
    $changedClock.time_zone_rules = Get-KakaoZoneRulesHash $changedBase
    Assert-Equal (Test-KakaoClockChange $previousClock $changedClock) $true '같은 시간대 ID 안의 규칙만 달라도 차단'
    $changedClock.time_zone_rules = $previousClock.time_zone_rules
    $changedClock.time_zone = 'Synthetic Different Zone'
    Assert-Equal (Test-KakaoClockChange $previousClock $changedClock) $true '시간대 ID가 달라도 차단'

    foreach ($variant in @('matches','different','clock_jump','blocked')) {
        $legacyMarker = ConvertFrom-KakaoJson $savedMarker
        $currentClock = Get-KakaoClock -IncludeLegacyZoneRules
        $currentClock.time_zone_rules = $currentClock.legacy_zone_rules
        $currentClock.PSObject.Properties.Remove('time_zone_rules_version')
        $currentClock.PSObject.Properties.Remove('legacy_zone_rules')
        if ($variant -ceq 'different') { $currentClock.time_zone_rules = 'a' * 64 }
        if ($variant -ceq 'clock_jump') { $currentClock.utc = [DateTimeOffset]::UtcNow.AddHours(-2).ToString('o') }
        $legacyMarker.clock = $currentClock
        $legacyMarker.clock_blocked = $variant -ceq 'blocked'
        Write-FixtureJson $markerPath $legacyMarker
        $history = Read-KakaoSendHistory (Get-KakaoPaths $root)
        if ($variant -ceq 'matches') {
            Assert-Equal $history.reason 'ok' '옛 지문이 맞으면 새 형식으로 이전'
            Assert-Equal $history.state.clock.time_zone_rules_version 'adjustments-v1' '새 지문 버전을 기록'
            Assert-Equal ($null -eq $history.state.clock.PSObject.Properties['legacy_zone_rules']) $true '이전에만 쓰는 옛 지문은 기록하지 않음'
        } else {
            Assert-Equal $history.reason 'clock_changed' "옛 기록 $variant 상태에서 발신 차단"
            Assert-Equal $history.state.clock_blocked $true '기존 또는 새 차단 표식을 보존'
            Assert-Equal ($null -eq $history.state.clock.PSObject.Properties['time_zone_rules_version']) $true '확인 실패 시 옛 증거 보존'
        }
        Assert-Equal (Get-KakaoFileHash $sentPath) $legacyMarker.sha256 '기존 발신 기록 보존'
        Restore-SendFixture
    }

    # 시각 점검 뒤 해제는 이력과 설정을 보존하고 이전 수집 회차만 무효로 한다.
    $resumePath = Join-Path $scriptRoot 'resume-auto-reply.ps1'
    $blocked = ConvertFrom-KakaoJson $savedMarker
    $blocked.clock_blocked = $true
    Write-FixtureJson $markerPath $blocked
    $settingsBeforeResume = [IO.File]::ReadAllText($settingsPath, $script:KakaoUtf8)
    $localBeforeResume = [IO.File]::ReadAllText($localPath, $script:KakaoUtf8)
    $rejected = $false
    try { $null = & $resumePath -WorkDir $root -ReviewNote '확인 전 합성 시험' } catch { $rejected = $true }
    Assert-Equal $rejected $true '두 확인 표시가 없으면 해제 거부'
    Assert-Equal (Read-KakaoJson $markerPath).clock_blocked $true '확인 전에는 차단 유지'
    $resumed = ConvertFrom-KakaoJson (& $resumePath -WorkDir $root -ClockConfirmed -HistoryReviewed -ReviewNote '합성 시각 대조와 기존 발신 내역 확인. 미확인 답장은 재발신하지 않음.')
    Assert-Equal $resumed.result 'clock_recovery_completed' '점검 확인 뒤 시각 차단 해제'
    Assert-Equal (Read-KakaoSendHistory (Get-KakaoPaths $root)).reason 'ok' '해제한 기록은 정상 발신 검사 통과'
    Assert-Equal ([IO.File]::ReadAllText($sentPath, $script:KakaoUtf8)) $savedLedger '차단 해제는 발신 이력을 바꾸지 않음'
    Assert-Equal ([IO.File]::ReadAllText($settingsPath, $script:KakaoUtf8)) $settingsBeforeResume '기관과 방 스위치 보존'
    Assert-Equal ([IO.File]::ReadAllText($localPath, $script:KakaoUtf8)) $localBeforeResume 'PC 시험 모드 보존'
    Assert-Equal (Invoke-Guard 'place-3').result 'not_current_batch' '해제 직후 이전 회차 발신 금지'
    $recoveryLog = @(Read-KakaoJsonLines $resumed.audit_path)
    Assert-Equal $recoveryLog.Count 2 '점검 시작과 완료 기록'
    Assert-Equal $recoveryLog[1].action 'clock_recovery_completed' '점검 완료를 기록'
    Assert-Equal $recoveryLog[1].ledger_sha256 (Get-KakaoFileHash $sentPath) '점검한 이력 해시를 기록'
    Assert-Equal $recoveryLog[1].previous_clock_blocked $true '해제 전 차단 상태를 기록'
    Restore-SendFixture
    Assert-Equal (Invoke-Guard 'place-1').result 'already_attempted' '해제 후에도 이미 시도한 글 재발신 금지'
    Restore-SendFixture
    [IO.File]::WriteAllText($sentPath, '{', $script:KakaoUtf8)
    $rejected = $false
    try { $null = & $resumePath -WorkDir $root -ClockConfirmed -HistoryReviewed -ReviewNote '손상 기록 합성 시험' } catch { $rejected = $true }
    Assert-Equal $rejected $true '손상된 발신 기록은 점검 확인으로도 초기화 불가'
    Assert-Equal ([IO.File]::ReadAllText($sentPath, $script:KakaoUtf8)) '{' '손상 기록을 덮어쓰지 않음'
    Restore-SendFixture
    $futureRows = @(Read-KakaoJsonLines $sentPath)
    $futureRows[0].time = $now.AddHours(2).ToString('o')
    $futureText = ($futureRows | ForEach-Object { ConvertTo-Json -InputObject $_ -Depth 10 -Compress }) -join "`n"
    [IO.File]::WriteAllText($sentPath, $futureText + "`n", $script:KakaoUtf8)
    $futureMarker = ConvertFrom-KakaoJson $savedMarker
    $futureMarker.clock.boot = 'synthetic-other-boot'
    $futureMarker.sha256 = Get-KakaoFileHash $sentPath
    Write-FixtureJson $markerPath $futureMarker
    Assert-Equal (Invoke-Guard 'place-3').result 'clock_changed' '재부팅 뒤에도 미래 발신 이력이 있으면 차단'
    $rejected = $false
    try { $null = & $resumePath -WorkDir $root -ClockConfirmed -HistoryReviewed -ReviewNote '미래 기록 합성 시험' } catch { $rejected = $true }
    Assert-Equal $rejected $true '미래 발신 기록이 남으면 해제 거부'
    Restore-SendFixture

    # 코드 검수 9: 방을 검사하는 동안 설정이나 수집 회차가 바뀌는 조건이다.
    $originalScriptRoot = $scriptRoot
    $runtime = Join-Path $root 'runtime'
    Copy-Item -LiteralPath $scriptRoot -Destination $runtime -Recurse
    $scriptRoot = $runtime
    $inspectPath = Join-Path (Join-Path (Join-Path $runtime 'adapters') 'fake') 'inspect.ps1'
    $originalInspect = [IO.File]::ReadAllText($inspectPath, $script:KakaoUtf8)
    $localMutation = @'
$work = Split-Path (Split-Path (Split-Path (Split-Path $InputPath)))
$target = Join-Path (Join-Path (Join-Path $work '내설정') '카톡') '실행설정.json'
[IO.File]::WriteAllText($target, '{"test_mode":true}', $script:KakaoUtf8)
'@
    [IO.File]::WriteAllText($inspectPath, $originalInspect + "`n" + $localMutation, $ps1Utf8)
    Assert-Equal (Invoke-Guard 'place-3').result 'configuration_changed' '방 확인 중 개인 시험 모드가 켜지면 발신 차단'
    Write-FixtureJson $localPath @{ test_mode = $false }
    $orgMutation = @'
$work = Split-Path (Split-Path (Split-Path (Split-Path $InputPath)))
$target = Join-Path (Join-Path (Join-Path $work '기관설정') '카톡') '방목록.json'
$config = Read-KakaoJson $target
$config.auto_reply_enabled = $false
[IO.File]::WriteAllText($target, (ConvertTo-Json -InputObject $config -Depth 10), $script:KakaoUtf8)
'@
    [IO.File]::WriteAllText($inspectPath, $originalInspect + "`n" + $orgMutation, $ps1Utf8)
    Assert-Equal (Invoke-Guard 'place-3').result 'configuration_changed' '방 확인 중 기관 자동 답장이 꺼지면 발신 차단'
    Write-FixtureJson $settingsPath $settings
    $noticeMutation = @'
$work = Split-Path (Split-Path (Split-Path (Split-Path $InputPath)))
$target = Join-Path (Join-Path $work '지식') '공지.md'
[IO.File]::AppendAllText($target, "`n합성 변경", $script:KakaoUtf8)
'@
    [IO.File]::WriteAllText($inspectPath, $originalInspect + "`n" + $noticeMutation, $ps1Utf8)
    Assert-Equal (Invoke-Guard 'place-3').result 'configuration_changed' '방 확인 중 근거 공지가 바뀌면 발신 차단'
    Write-NoticeFixture
    $sourcePath = Join-Path (Join-Path (Join-Path $root '결과') '카톡') (Join-Path $collected.day '새글.jsonl')
    $savedMessages = [IO.File]::ReadAllText($sourcePath, $script:KakaoUtf8)
    $messageMutation = @'
$work = Split-Path (Split-Path (Split-Path (Split-Path $InputPath)))
$target = Join-Path (Join-Path (Join-Path (Join-Path $work '결과') '카톡') ([DateTimeOffset]::Now.ToString('yyyy-MM-dd'))) '새글.jsonl'
$rows = [IO.File]::ReadAllText($target, $script:KakaoUtf8)
[IO.File]::WriteAllText($target, $rows.Replace('장소가 어디예요?', '장소가 어디예요?!'), $script:KakaoUtf8)
'@
    [IO.File]::WriteAllText($inspectPath, $originalInspect + "`n" + $messageMutation, $ps1Utf8)
    Assert-Equal (Invoke-Guard 'place-3').result 'message_mismatch' '방 확인 중 원글 본문이 바뀌면 발신 차단'
    [IO.File]::WriteAllText($sourcePath, $savedMessages, $script:KakaoUtf8)
    $batchMutation = @'
$work = Split-Path (Split-Path (Split-Path (Split-Path $InputPath)))
$target = Join-Path (Join-Path (Join-Path $work '.상태') 'kakao-intake') 'current-intake.json'
$batch = Read-KakaoJson $target
$batch.batch_id = [Guid]::NewGuid().ToString('N')
[IO.File]::WriteAllText($target, (ConvertTo-Json -InputObject $batch -Depth 10), $script:KakaoUtf8)
'@
    [IO.File]::WriteAllText($inspectPath, $originalInspect + "`n" + $batchMutation, $ps1Utf8)
    Assert-Equal (Invoke-Guard 'place-3').result 'not_current_batch' '방 확인 중 수집 회차가 바뀌면 발신 차단'
    Restore-SendFixture
    [IO.File]::WriteAllText($inspectPath, $originalInspect, $ps1Utf8)
    $msg = $messages | Where-Object { $_.raw_id -ceq 'place-3' }
    $missingBatch = ConvertFrom-KakaoJson (& (Join-Path $scriptRoot 'send-guarded.ps1') -WorkDir $root -Day $collected.day -MessageHash $msg.message_hash -RuleId 'camp-place')
    Assert-Equal $missingBatch.result 'not_current_batch' '수집 회차를 넘기지 않으면 자동 발신 차단'
    $expiredBatch = ConvertFrom-KakaoJson $savedBatch
    $expiredBatch.created_at = $now.AddHours(-1).ToString('o')
    Write-FixtureJson $currentPath $expiredBatch
    Assert-Equal (Invoke-Guard 'place-3').result 'not_current_batch' '오래된 수집 회차로 발신 차단'
    Restore-SendFixture
    $scriptRoot = $originalScriptRoot
    Assert-Equal ([IO.File]::ReadAllText($sentPath, $script:KakaoUtf8)) $savedLedger '최종 재검증에서 막힌 발신은 예약하지 않음'

    # 전날 중단한 수집도 오늘의 결과와 다음 작업에 넘긴다.
    Write-FixtureJson $pendingPath @{ day = $now.AddDays(-1).ToString('yyyy-MM-dd'); messages = @($msg); room_starts = @((Read-KakaoJson $seenPath).room_starts) }
    $collected = Invoke-Intake
    Assert-Equal $collected.day $now.ToString('yyyy-MM-dd') '전날 복구 글을 오늘 회차로 전달'
    Assert-Equal $collected.recovered_count 1 '전날 복구 건수'
    Assert-Equal $collected.new_hashes[0] $msg.message_hash '전날 미처리 글의 후보 식별자'
    Assert-Equal (Invoke-Guard 'place-3').result 'simulated' '날짜가 바뀐 복구 글도 후속 모의 발신'
    Assert-Equal (Invoke-Intake).new_count 0 '복구 완료 뒤 재수집에서 중복 전달 방지'

    # 문서 검수 L5·L9와 설치 규격.
    $moduleRoot = Split-Path $originalScriptRoot
    $module = Read-KakaoJson (Join-Path $moduleRoot 'module.json')
    $localWorkFile = @($module.work_files | Where-Object { $_.to -ceq '내설정/카톡/실행설정.json' })
    Assert-Equal $localWorkFile.Count 1 '개인 실행 설정 설치 경로'
    Assert-Equal $localWorkFile[0].overwrite $false '개인 실행 설정은 처음 없을 때만 설치'
    $skill = [IO.File]::ReadAllText((Join-Path (Join-Path (Join-Path $moduleRoot 'skills') 'staff-kakao-intake') 'SKILL.md'))
    Assert-Equal ($skill -match '(?m)^description:.*카톡 새 글 정리해 줘') $true '직원이 실제로 쓰는 말로 스킬 선택'
    # 문서의 공지와 규칙 예시도 실제 정책 검증기에 통과하는지 확인한다.
    $policyExample = [IO.File]::ReadAllText((Join-Path (Join-Path $moduleRoot 'templates') '자동답장_기준.md'), $script:KakaoUtf8)
    $noticeExample = [regex]::Match($policyExample, '(?ms)^\x60{4}markdown\n(?<source>.*?)^\x60{4}$').Groups['source'].Value
    $receivedDir = Join-Path $knowledge '받은자료'
    $null = [IO.Directory]::CreateDirectory($receivedDir)
    [IO.File]::WriteAllText((Join-Path $receivedDir '봄_캠프_공지.md'), $noticeExample, $script:KakaoUtf8)
    [IO.File]::WriteAllText($policyPath, $policyExample, $script:KakaoUtf8)
    $exampleNow = ConvertTo-KakaoTime '2099-03-15T08:00:00+09:00'
    foreach ($item in @(
        @{ id = 'spring-place'; question = '장소가 어디인가요?' },
        @{ id = 'spring-time'; question = '몇 시에 시작하나요?' },
        @{ id = 'spring-supplies'; question = '준비물이 무엇인가요?' }
    )) {
        $exampleMessage = [pscustomobject]@{ room = '○○센터 봄 캠프 시험방'; message_type = 'user'; text = $item.question; time = $exampleNow.ToString('o') }
        Assert-Equal (Get-KakaoReply (Get-KakaoPaths $root) $exampleMessage $item.id $exampleNow).reason 'eligible' '문서의 유형별 답장 규칙과 공지 예시 일치'
    }
    Write-FixtureJson $settingsPath @{ rooms = @(); auto_reply_enabled = $false }
    Assert-Equal (Invoke-Intake).notice '등록된 방 없음. 관리자에게 정리할 방을 등록해 달라고 알려 주세요.' '등록한 방이 없으면 이유 안내'

    Write-Output "통과: $script:assertions 개 확인. 수집과 답장 기준, 발신 보호, 재부팅·절전과 시각 차단 복구, 설치 규격을 합성 자료로 확인했습니다."

} finally {
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
