[CmdletBinding()]
param()

$source = Join-Path (Split-Path $PSScriptRoot) 'scripts'
. (Join-Path $source 'common.ps1')
. (Join-Path $source 'uia-inbox.ps1')
$checks = 0
function Assert-Safety {
    param($Actual, $Expected, [string]$Label)
    $script:checks++
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대값 [$Expected], 결과 [$Actual]" }
}
$ps1Utf8 = New-Object Text.UTF8Encoding($true)
function Write-SafetyJson {
    param([string]$Path, $Data)
    [IO.File]::WriteAllText($Path, (ConvertTo-Json -InputObject $Data -Depth 12), $script:KakaoUtf8)
}

$root = Join-Path ([IO.Path]::GetTempPath()) ("staff-kakao-safety-$([Guid]::NewGuid().ToString('N'))")
try {
    $null = [IO.Directory]::CreateDirectory($root)
    $scripts = Join-Path $root 'scripts'
    Copy-Item -LiteralPath $source -Destination $scripts -Recurse
    $uia = Join-Path (Join-Path $scripts 'adapters') 'uia'
    $fake = Join-Path (Join-Path $scripts 'adapters') 'fake'
    # 실제 어댑터의 입력과 전송 코드에 모의 화면만 연결한다. 카카오톡과 데스크톱을 열지 않는다.
    $windowStub = @'
if (-not ('Windows.Automation.ControlType' -as [type])) {
    Add-Type 'namespace Windows.Automation { public static class ControlType { public static int Edit = 1; public static int Button = 2; } public static class InvokePattern { public static int Pattern = 3; } }'
}
function Start-Sleep { param($Milliseconds) }
function Get-KakaoUiaRoom {
    param($Room)
    $global:SafetyWindowCalls++
    $edit = [pscustomobject]@{ Current = [pscustomobject]@{ ControlType = [Windows.Automation.ControlType]::Edit } }
    $button = [pscustomobject]@{ Current = [pscustomobject]@{ ControlType = [Windows.Automation.ControlType]::Button; Name = '전송'; IsEnabled = $true } }
    $button | Add-Member ScriptMethod GetCurrentPattern { param($Pattern) return $global:SafetySend }
    if ($global:SafetyMutation -ceq 'type_while_checking_button') {
        $button.Current | Add-Member ScriptProperty Name { $global:SafetyInput.Current.Value = '직원이 새로 쓰는 글'; '전송' } -Force
    }
    [pscustomobject]@{ room = $Room; members = 2; handle = 1; elements = @($edit, $button) }
}
function Get-KakaoUiaValuePattern { param($Element) return $global:SafetyInput }
function Get-KakaoUiaRows {
    param($Target)
    if ($global:SafetyInvokes -gt 0 -and -not $global:SafetyInvokeError) {
        [pscustomobject]@{ message_type = 'self'; text = $global:SafetySentText }
    }
}
'@
    [IO.File]::WriteAllText((Join-Path $uia 'window.ps1'), $windowStub, $ps1Utf8)
    $readStub = @'
param($Room, $ExpectMembers, $Since, $Out)
if ($ExpectMembers -ne 2) { throw '합성 방의 인원이 다릅니다.' }
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'fixture.jsonl') -Destination $Out
'@
    [IO.File]::WriteAllText((Join-Path $uia 'read.ps1'), $readStub, $ps1Utf8)
    $inspectStub = @'
param($Room)
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')
if ($global:SafetyGapDuringInspect) {
    $paths = Get-KakaoPaths $global:SafetyWork
    $file = Join-Path $paths.State 'uia-inbox.json'
    $inbox = Read-KakaoJson $file
    $inbox.rooms[0].gap = $true
    Write-KakaoAtomic $file (ConvertTo-Json -InputObject $inbox -Depth 8 -Compress)
}
[ordered]@{ success = $true; room = $Room; members = 2; evidence = 'synthetic_room' } | ConvertTo-Json -Compress
'@
    [IO.File]::WriteAllText((Join-Path $uia 'inspect.ps1'), $inspectStub, $ps1Utf8)
    # 원본 send.ps1은 그대로 복사해 호출한다. 바깥 시험 장치에서 예약 오염과 재호출만 주입한다.
    foreach ($dir in @($uia, $fake)) {
        Copy-Item -LiteralPath (Join-Path $dir 'send.ps1') -Destination (Join-Path $dir 'send-core.ps1')
        $sendWrapper = @'
param($Room, $Text, $ExpectMembers, $InputPath, $WorkDir, $BatchId, $ReservationId)
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')
$global:SafetyAdapterCalls++
$paths = Get-KakaoPaths $WorkDir
$file = Join-Path (Join-Path $paths.State 'send-reservations') ($ReservationId + '.json')
$global:SafetyPermit = Read-KakaoJson $file
$global:SafetyPermitPath = $file
$argsForCore = @{ Room = $Room; Text = $Text; ExpectMembers = $ExpectMembers; WorkDir = $WorkDir; BatchId = $BatchId; ReservationId = $ReservationId }
if ($InputPath) { $argsForCore.InputPath = $InputPath }
switch ($global:SafetyMutation) {
    'room' { $argsForCore.Room = '다른 합성 방' }
    'members' { $argsForCore.ExpectMembers = 3 }
    'text' { $argsForCore.Text += ' 변조' }
    'batch' { $argsForCore.BatchId = [Guid]::NewGuid().ToString('N') }
    'id' { $argsForCore.ReservationId = [Guid]::NewGuid().ToString('N') }
    'missing' { [IO.File]::Delete($file) }
    'reused_pid' {
        $global:SafetyPermit.gate_started_at = [DateTimeOffset]::UtcNow.ToString('o')
        Write-KakaoAtomic $file (ConvertTo-Json -InputObject $global:SafetyPermit -Depth 8 -Compress)
    }
    'damaged' { Write-KakaoAtomic $file '{' }
    'expired' {
        $global:SafetyPermit.created_at = [DateTimeOffset]::UtcNow.AddMinutes(-3).ToString('o')
        $global:SafetyPermit.expires_at = [DateTimeOffset]::UtcNow.AddMinutes(-1).ToString('o')
        Write-KakaoAtomic $file (ConvertTo-Json -InputObject $global:SafetyPermit -Depth 8 -Compress)
    }
    'long_expiry' {
        $global:SafetyPermit.expires_at = [DateTimeOffset]::UtcNow.AddHours(1).ToString('o')
        Write-KakaoAtomic $file (ConvertTo-Json -InputObject $global:SafetyPermit -Depth 8 -Compress)
    }
    'gap' {
        $inboxFile = Join-Path $paths.State 'uia-inbox.json'
        $inbox = Read-KakaoJson $inboxFile
        $inbox.rooms[0].gap = $true
        Write-KakaoAtomic $inboxFile (ConvertTo-Json -InputObject $inbox -Depth 8 -Compress)
    }
}
$receipt = & (Join-Path $PSScriptRoot 'send-core.ps1') @argsForCore
if ($global:SafetyMutation -ceq 'replay') {
    # 사용 뒤 남은 오래된 사본을 되돌려 놓아도 소모 표식이 재사용을 막는다.
    Copy-Item -LiteralPath ($file.Replace('.json', '.used.json')) -Destination $file
    $global:SafetyReplay = ConvertFrom-KakaoJson (& (Join-Path $PSScriptRoot 'send-core.ps1') @argsForCore)
}
$receipt
'@
        [IO.File]::WriteAllText((Join-Path $dir 'send.ps1'), $sendWrapper, $ps1Utf8)
    }

    function Write-SafetyView {
        param([object[]]$Rows)
        # 발신 관문 시험의 합성 화면에도 이웃 좌표를 준다.
        for ($n = 0; $n -lt $Rows.Count; $n++) {
            $Rows[$n] | Add-Member -NotePropertyName screen_top -NotePropertyValue ($n * 40) -Force
            $Rows[$n] | Add-Member -NotePropertyName screen_height -NotePropertyValue 40 -Force
        }
        [IO.File]::WriteAllLines((Join-Path $uia 'fixture.jsonl'), [string[]]@($Rows | ForEach-Object { ConvertTo-Json -InputObject $_ -Compress }), $script:KakaoUtf8)
    }
    function New-SafetyCase {
        param([string]$Adapter = 'uia')
        $work = Join-Path $root ([Guid]::NewGuid().ToString('N'))
        $org = Join-Path (Join-Path $work '기관설정') '카톡'
        $local = Join-Path (Join-Path $work '내설정') '카톡'
        $knowledge = Join-Path $work '지식'
        $inputDir = Join-Path $local '내보낸대화'
        foreach ($dir in @($org, $inputDir, $knowledge)) { $null = [IO.Directory]::CreateDirectory($dir) }
        $room = '○○센터 발신 보호 시험방'
        $now = [DateTimeOffset]::Now
        Write-SafetyJson (Join-Path $org '방목록.json') @{ auto_reply_enabled = $true; rooms = @(@{
            name = $room; members = 2; adapter = $Adapter; auto_reply = $true; hourly_limit = 20; input_file = '내설정/카톡/내보낸대화/합성자료.json'
        }) }
        Write-SafetyJson (Join-Path $local '실행설정.json') @{ test_mode = $false }
        $fence = [string][char]96 * 3
        $meta = @{ id = 'notice'; approved = $true; valid_from = $now.AddHours(-2).ToString('o'); valid_until = $now.AddHours(3).ToString('o') }
        [IO.File]::WriteAllText((Join-Path $knowledge '공지.md'), "$($fence)kakao-notice-json`n$(ConvertTo-Json -InputObject $meta -Compress)`n$fence`n`n장소: ○○센터 본관`n", $script:KakaoUtf8)
        $rule = @{ id = 'place'; approved = $true; type = 'place'; room = $room; questions = @('장소가 어디인가요?')
            answer = @{ value = '○○센터 본관' }; notice_file = '지식/공지.md'; notice_id = 'notice'; notice_line_number = 5
            notice_line = '장소: ○○센터 본관'; reply_template = '{공지원문}'; valid_from = $now.AddHours(-1).ToString('o'); valid_until = $now.AddHours(2).ToString('o') }
        [IO.File]::WriteAllText((Join-Path $org '자동답장_기준.md'), "$($fence)kakao-auto-reply-json`n$(ConvertTo-Json -InputObject @{ rules = @($rule) } -Depth 10)`n$fence`n", $script:KakaoUtf8)
        $base = [pscustomobject]@{ room = $room; sender = '홍길동'; time = $now.AddMinutes(-5).ToString('o'); text = '현재 화면의 기준 안내'; raw_id = 'base'; message_type = 'user'; time_source = 'observed'; screen_kind = 'message' }
        $question = [pscustomobject]@{ room = $room; sender = '홍길동'; time = $now.AddMinutes(-4).ToString('o'); text = '장소가 어디인가요?'; raw_id = 'question'; message_type = 'user'; time_source = 'observed'; screen_kind = 'message' }
        $inputPath = Join-Path $inputDir '합성자료.json'
        if ($Adapter -ceq 'uia') {
            Write-SafetyView @($base)
            $null = & (Join-Path $scripts 'intake.ps1') -WorkDir $work
            Write-SafetyView @($base, $question)
        } else {
            Write-SafetyJson $inputPath @{ observed = @(@{ room = $room; members = 2 }); messages = @($question) }
        }
        $receipt = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $work)
        Assert-Safety $receipt.new_count 1 '합성 질문 한 건 수집'
        $global:SafetyWork = $work
        $global:SafetyWindowCalls = 0; $global:SafetyInvokes = 0; $global:SafetyAdapterCalls = 0
        $global:SafetyGapDuringInspect = $false; $global:SafetyInvokeError = $false; $global:SafetyMutation = ''
        $global:SafetyInput = [pscustomobject]@{ Current = [pscustomobject]@{ Value = ''; IsReadOnly = $false }; Writes = 0 }
        $global:SafetyInput | Add-Member ScriptMethod SetValue { param($Value) $this.Current.Value = $Value; $this.Writes++ }
        $global:SafetySend = [pscustomobject]@{}
        $global:SafetySend | Add-Member ScriptMethod Invoke {
            $global:SafetyInvokes++
            $global:SafetySentText = $global:SafetyInput.Current.Value
            if ($global:SafetyInvokeError) { throw '합성 전송 오류' }
            $global:SafetyInput.Current.Value = ''
        }
        [pscustomobject]@{ Work = $work; Room = $room; Receipt = $receipt; Base = $base; Question = $question; InputPath = $inputPath; Paths = (Get-KakaoPaths $work) }
    }
    function Invoke-SafetyGuard {
        param($Case)
        ConvertFrom-KakaoJson (& (Join-Path $scripts 'send-guarded.ps1') -WorkDir $Case.Work -Day $Case.Receipt.day -BatchId $Case.Receipt.batch_id -MessageHash $Case.Receipt.new_hashes[0] -RuleId place)
    }

    $case = New-SafetyCase
    $global:SafetyInput.Current.Value = '직원이 쓰던 글'
    foreach ($id in @('uia', 'fake', 'clipboard', 'export-file')) {
        $argsForDirect = @{ Room = $case.Room; Text = "[AI가 답변드립니다]`n임의 답장"; ExpectMembers = 2 }
        if ($id -ceq 'fake') { $argsForDirect.InputPath = $case.InputPath }
        $direct = Join-Path (Join-Path (Join-Path $scripts 'adapters') $id) 'send.ps1'
        if ($id -cin @('uia', 'fake')) { $direct = Join-Path (Split-Path $direct) 'send-core.ps1' }
        $result = ConvertFrom-KakaoJson (& $direct @argsForDirect)
        Assert-Safety $result.evidence 'send_reservation_rejected' "$id 예약 없는 직접 호출 차단"
    }
    Assert-Safety $global:SafetyWindowCalls 0 '예약 없이 화면에 접근하지 않음'
    Assert-Safety $global:SafetyInput.Writes 0 '직원 입력창 쓰기 없음'
    Assert-Safety $global:SafetyInput.Current.Value '직원이 쓰던 글' '직원이 쓰던 입력 보존'

    foreach ($mutation in @('room', 'members', 'text', 'batch', 'id', 'missing', 'damaged', 'expired', 'long_expiry', 'gap', 'reused_pid')) {
        $case = New-SafetyCase
        $global:SafetyMutation = $mutation
        $result = Invoke-SafetyGuard $case
        Assert-Safety $result.result 'send_unconfirmed' "$mutation 예약으로 전송하지 않음"
        Assert-Safety $result.adapter_evidence 'send_reservation_rejected' "$mutation 예약 거부 근거"
        Assert-Safety $global:SafetyWindowCalls 0 "$mutation 예약 거부 시 화면 접근 없음"
        Assert-Safety $global:SafetyInput.Writes 0 "$mutation 예약 거부 시 입력 없음"
        Assert-Safety ([IO.File]::Exists($global:SafetyPermitPath)) $false "$mutation 미사용 예약 회수"
    }
    $case = New-SafetyCase
    $global:SafetyMutation = 'type_while_checking_button'
    Assert-Safety (Invoke-SafetyGuard $case).result 'send_unconfirmed' '버튼 확인 중 직원이 입력하면 전송 중단'
    Assert-Safety $global:SafetyInput.Current.Value '직원이 새로 쓰는 글' 'SetValue 직전 새로 쓴 글 보존'
    Assert-Safety $global:SafetyInput.Writes 0 '직원 글 덮어쓰기 없음'
    Assert-Safety $global:SafetyInvokes 0 '전송 버튼 호출 없음'

    foreach ($id in @('uia', 'fake')) {
        $case = New-SafetyCase $id
        $global:SafetyMutation = 'replay'
        $result = Invoke-SafetyGuard $case
        $expected = 'sent'; if ($id -ceq 'fake') { $expected = 'simulated' }
        Assert-Safety $result.result $expected "$id 관문을 통과한 정상 예약 한 번 실행"
        Assert-Safety $global:SafetyReplay.evidence 'send_reservation_rejected' "$id 소모한 예약 재사용 차단"
        Assert-Safety ([IO.File]::Exists($global:SafetyPermitPath.Replace('.json', '.used.json'))) $true "$id 소모 표식 보존"
        Assert-Safety $global:SafetyInput.Writes ([int]($id -ceq 'uia')) "$id 입력창에 최대 한 번만 씀"
        Assert-Safety (Invoke-SafetyGuard $case).result 'already_attempted' "$id 관문 재호출 중복 차단"
    }
    $case = New-SafetyCase
    $global:SafetyInvokeError = $true
    $global:SafetyMutation = 'replay'
    Assert-Safety (Invoke-SafetyGuard $case).result 'send_unconfirmed' '전송 오류는 미확인'
    Assert-Safety $global:SafetyInvokes 1 '전송 오류 뒤 재전송 없음'
    Assert-Safety $global:SafetyReplay.evidence 'send_reservation_rejected' '전송 실패도 예약 즉시 소모'

    # 실제 수집기에서 gap을 저장한 뒤, 앞선 회차의 후보와 어댑터 호출을 모두 막는다.
    $case = New-SafetyCase
    $receiptPath = Join-Path $case.Paths.State 'current-intake.json'
    $oldBatch = [IO.File]::ReadAllText($receiptPath, $script:KakaoUtf8)
    $afterGap = [pscustomobject]@{ room = $case.Room; sender = '홍길동'; time = [DateTimeOffset]::Now.AddMinutes(-1).ToString('o'); text = '그 사이 장소가 바뀌었습니다.'; raw_id = 'after-gap'; message_type = 'user'; time_source = 'observed'; screen_kind = 'message' }
    $other = ConvertFrom-KakaoJson (ConvertTo-Json -InputObject $case.Question -Compress)
    $other.room = '다른 합성 방'
    $other = ConvertTo-KakaoMessage $other $other.room 'fake'
    Add-KakaoJournal $case.Receipt.messages_path $other
    $mixedBatch = ConvertFrom-KakaoJson $oldBatch
    $mixedBatch.new_hashes = @($mixedBatch.new_hashes) + @($other.message_hash)
    Write-SafetyJson $receiptPath $mixedBatch
    Write-SafetyView @($afterGap)
    & (Join-Path $scripts 'collector-run.ps1') -WorkDir $case.Work
    Assert-Safety (Read-KakaoJson $receiptPath).new_hashes.Count 1 '수집기가 해당 방의 기존 후보만 무효화'
    Assert-Safety (Read-KakaoJson $receiptPath).new_hashes[0] $other.message_hash '다른 방의 기존 후보는 보존'
    Assert-Safety (Invoke-SafetyGuard $case).result 'uia_gap' '수집기 누락 감지 뒤 앞선 회차 발신 차단'
    Assert-Safety $global:SafetyAdapterCalls 0 '누락 감지 뒤 어댑터 호출 없음'
    # 후보 파일만 예전 사본으로 돌아가도 최신 누락 상태를 다시 읽어 거부해야 한다.
    Write-KakaoAtomic $receiptPath $oldBatch
    Assert-Safety (Invoke-SafetyGuard $case).result 'uia_gap' '기존 후보가 남아도 최신 gap 재확인'
    $null = & (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work
    Assert-Safety (Read-KakaoJson (Join-Path $case.Paths.State 'uia-inbox.json')).rooms[0].gap $true '누락 안내 전달 뒤에도 차단 유지'

    $rejected = $false
    try { $null = & (Join-Path $scripts 'resume-uia-gap.ps1') -WorkDir $case.Work -Room $case.Room -ReviewNote '확인 표시 누락 시험' } catch { $rejected = $true }
    Assert-Safety $rejected $true '사람 확인 표시 없이 누락 해제 거부'
    $localPath = Join-Path (Join-Path (Join-Path $case.Work '내설정') '카톡') '실행설정.json'
    $settingsPath = Join-Path (Join-Path (Join-Path $case.Work '기관설정') '카톡') '방목록.json'
    $localBefore = Get-KakaoFileHash $localPath; $settingsBefore = Get-KakaoFileHash $settingsPath
    $ledgerBefore = Get-KakaoFileHash (Join-Path $case.Paths.State 'sent.jsonl')
    $resumed = ConvertFrom-KakaoJson (& (Join-Path $scripts 'resume-uia-gap.ps1') -WorkDir $case.Work -Room $case.Room -GapReviewed -ReviewNote '합성 구간을 사람이 확인한 것으로 시험')
    Assert-Safety $resumed.result 'gap_recovery_completed' '확인과 점검 기록으로 누락 차단 해제'
    $audits = @(Read-KakaoJsonLines (Join-Path $case.Paths.State 'gap-recovery.jsonl'))
    Assert-Safety (($audits | ForEach-Object { $_.action }) -join ',') 'gap_recovery_started,gap_recovery_completed' '누락 해제 전후 점검 기록'
    Assert-Safety (Get-KakaoFileHash $localPath) $localBefore '해제 시 시험 모드 보존'
    Assert-Safety (Get-KakaoFileHash $settingsPath) $settingsBefore '해제 시 기관과 방 승인 보존'
    Assert-Safety (Get-KakaoFileHash (Join-Path $case.Paths.State 'sent.jsonl')) $ledgerBefore '해제 시 기존 발신 이력 보존'
    Assert-Safety (Read-KakaoJson $receiptPath).new_hashes.Count 0 '누락 해제 뒤 기존 후보는 무효 상태'
    Write-KakaoAtomic $receiptPath $oldBatch
    Assert-Safety (Invoke-SafetyGuard $case).result 'uia_message_needs_review' '누락 해제 전 글은 옛 후보 사본으로도 재발신 금지'
    $newQuestion = [pscustomobject]@{ room = $case.Room; sender = '홍길동'; time = [DateTimeOffset]::Now.ToString('o'); text = '장소가 어디인가요?'; raw_id = 'new-question'; message_type = 'user'; time_source = 'observed'; screen_kind = 'message' }
    Write-SafetyView @($afterGap, $newQuestion)
    $case.Receipt = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work)
    Assert-Safety $case.Receipt.new_count 1 '해제 뒤 새 질문만 수집'
    Assert-Safety (Invoke-SafetyGuard $case).result 'sent' '해제 뒤 새 질문은 기존 승인 기준으로 발신'

    $case = New-SafetyCase
    $inboxPath = Join-Path $case.Paths.State 'uia-inbox.json'
    $savedInbox = [IO.File]::ReadAllText($inboxPath, $script:KakaoUtf8)
    [IO.File]::Delete($inboxPath)
    Assert-Safety (Invoke-SafetyGuard $case).result 'uia_state_unverified' '최신 누락 기록이 없으면 발신 거부'
    Write-KakaoAtomic $inboxPath '{'
    Assert-Safety (Invoke-SafetyGuard $case).result 'uia_state_unverified' '최신 누락 기록이 손상되면 발신 거부'
    Write-KakaoAtomic $inboxPath $savedInbox
    $inbox = Read-KakaoJson $inboxPath
    $inbox.rooms[0].gap = $true
    Write-SafetyJson $inboxPath $inbox
    [IO.File]::Delete((Join-Path $uia 'fixture.jsonl'))
    $rejected = $false
    try { $null = & (Join-Path $scripts 'resume-uia-gap.ps1') -WorkDir $case.Work -Room $case.Room -GapReviewed -ReviewNote '화면 읽기 실패 시험' } catch { $rejected = $true }
    Assert-Safety $rejected $true '현재 화면을 못 읽으면 누락 해제 거부'
    Assert-Safety (Read-KakaoJson $inboxPath).rooms[0].gap $true '해제 중 읽기 실패는 기존 차단 보존'
    $failedAudit = @(Read-KakaoJsonLines (Join-Path $case.Paths.State 'gap-recovery.jsonl'))
    Assert-Safety $failedAudit.Count 1 '해제 실패는 완료 기록을 남기지 않음'
    Assert-Safety $failedAudit[0].action 'gap_recovery_started' '해제 시도 사실은 기록'

    # 관문이 대상을 확인하는 도중 누락 상태가 바뀌어도 예약 전에 차단한다.
    $case = New-SafetyCase
    $global:SafetyGapDuringInspect = $true
    Assert-Safety (Invoke-SafetyGuard $case).result 'uia_gap' '방 확인 중 바뀐 최신 gap 차단'
    Assert-Safety $global:SafetyAdapterCalls 0 '최종 gap 검사에서 어댑터 호출 없음'
    Assert-Safety @((Read-KakaoSendHistory $case.Paths).rows).Count 0 '최종 gap 검사에서 예약 생성 없음'

    # R5: 놓침 확인 뒤의 화면이 읽기 불가뿐이어도 기준으로 삼지 않고 안내를 보존한다.
    $case = New-SafetyCase
    $inboxPath = Join-Path $case.Paths.State 'uia-inbox.json'
    $inbox = Read-KakaoJson $inboxPath; $inbox.rooms[0].gap = $true
    Write-SafetyJson $inboxPath $inbox
    $unknown = [pscustomobject]@{ room = $case.Room; sender = '[확인 필요]'; time = [DateTimeOffset]::Now.ToString('o'); text = '읽지 못한 글'; raw_id = 'unreadable-after-resume'; message_type = 'unreadable'; time_source = 'observed'; screen_kind = 'unreadable'; unreadable_reason = 'unknown_empty_body' }
    Write-SafetyView @($unknown)
    $resumed = ConvertFrom-KakaoJson (& (Join-Path $scripts 'resume-uia-gap.ps1') -WorkDir $case.Work -Room $case.Room -GapReviewed -ReviewNote '합성 누락 구간을 확인하고 기준 없는 화면에서 재개')
    $state = (Read-KakaoJson $inboxPath).rooms[0]
    Assert-Safety $state.started $false '재개 뒤 읽은 기준이 없으면 시작하지 않음'
    Assert-Safety $state.anchors.Count 0 '재개 뒤 없는 기준을 만들지 않음'
    Assert-Safety $state.pending.Count 1 '재개 뒤 읽기 불가 안내 보존'
    Assert-Safety $resumed.notice.Contains('아직 기준으로 삼을 글이 화면에 없습니다') $true '재개 결과도 기준 없음 안내'
    Assert-Safety $resumed.notice.Contains('읽지 못한 글 1건') $true '재개 결과에 읽기 불가 안내'
    $intake = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work)
    Assert-Safety $intake.unreadable_count 1 '다음 정리에서 보존한 읽기 불가 한 번 전달'
    Assert-Safety (Read-KakaoJson (Join-Path $case.Paths.State 'current-intake.json')).new_hashes.Count 0 '재개 뒤 기준 없는 읽기의 발신 후보 0'
    $intake = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work)
    Assert-Safety $intake.unreadable_count 0 '재개 뒤 같은 행을 다시 세지 않음'
    Write-SafetyView @($case.Base, $unknown)
    $intake = ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $case.Work)
    Assert-Safety (Read-KakaoJson (Join-Path $case.Paths.State 'current-intake.json')).new_hashes.Count 0 '재개 뒤 처음 정상 글도 기준만'
    Assert-Safety (Read-KakaoJson $inboxPath).rooms[0].started $true '재개 뒤 처음 정상 글에서 시작'
    Assert-Safety $global:SafetyAdapterCalls 0 '재개 시험에서 발신 어댑터 호출 없음'

    "통과: $checks 개 확인. 직접 발신 차단, 일회용 예약, 누락 후보 무효화와 점검 후 재개를 합성 화면으로 확인했습니다."
} finally {
    foreach ($name in @('SafetyWindowCalls','SafetyInvokes','SafetyAdapterCalls','SafetyInput','SafetySend','SafetyMutation','SafetyPermit','SafetyPermitPath','SafetyReplay','SafetyWork','SafetyGapDuringInspect','SafetyInvokeError','SafetySentText')) {
        Remove-Variable -Name $name -Scope Global -ErrorAction SilentlyContinue
    }
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
}
