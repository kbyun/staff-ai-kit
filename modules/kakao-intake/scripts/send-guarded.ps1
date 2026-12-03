[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkDir,
    [Parameter(Mandatory)][ValidatePattern('^[0-9]{4}-[0-9]{2}-[0-9]{2}$')][string]$Day,
    [Parameter(Mandatory)][ValidatePattern('^[0-9a-f]{64}$')][string]$MessageHash,
    [Parameter(Mandatory)][ValidatePattern('^[a-z0-9][a-z0-9-]{0,63}$')][string]$RuleId,
    [ValidatePattern('^[a-f0-9]{32}$')][string]$BatchId,
    [switch]$TestMode
)

. (Join-Path $PSScriptRoot 'common.ps1')
. (Join-Path $PSScriptRoot 'reply-policy.ps1')

function Test-ObservedRoom {
    param($Observed, $Room)
    $name = Get-KakaoField $Observed 'room'
    $members = Get-KakaoField $Observed 'members'
    $proof = Get-KakaoField $Observed 'evidence'
    return ((Get-KakaoFlag $Observed 'success' $false) -and
        $name -is [string] -and [string]::Equals($name, $Room.name, [StringComparison]::Ordinal) -and
        ($members -is [int] -or $members -is [long]) -and $members -eq $Room.members -and
        $proof -is [string] -and $proof -cmatch '^[a-z0-9_]{1,100}$')
}

function Invoke-KakaoGuard {
    param($Paths, $Log)

    $dayDir = Join-Path $Paths.Results $Day
    $source = Join-Path $dayDir '새글.jsonl'
    $matched = @(Read-KakaoJsonLines $source | Where-Object { [string]::Equals($_.message_hash, $MessageHash, [StringComparison]::Ordinal) })
    if ($matched.Count -ne 1) { return 'message_missing' }
    $msg = $matched[0]
    $log.room = $msg.room
    $log.original_summary = "자동 답장 검토 대상 글($($msg.text.Length)자)"
    $canonical = ConvertTo-KakaoMessage $msg $msg.room $msg.adapter
    if (-not [string]::Equals($canonical.message_hash, $MessageHash, [StringComparison]::Ordinal)) { return 'message_mismatch' }

    $initialConfig = Get-KakaoConfigSnapshot $Paths
    $settings = Read-KakaoSettings $Paths
    $selected = @($settings.rooms | Where-Object { [string]::Equals($_.name, $msg.room, [StringComparison]::Ordinal) })
    if ($selected.Count -ne 1) { return 'room_unregistered' }
    $room = $selected[0]
    if (-not (Get-KakaoFlag $room 'intake' $true)) { return 'room_unregistered' }
    $now = [DateTimeOffset]::UtcNow
    $reply = Get-KakaoReply $Paths $msg $RuleId $now
    if ($reply.reason -cne 'eligible') { return $reply.reason }

    $prefix = Get-KakaoField $settings 'reply_prefix' '[AI가 답변드립니다]'
    if ($prefix -isnot [string] -or [string]::IsNullOrWhiteSpace($prefix) -or $prefix -match '[\p{C}]' -or
        -not [string]::Equals($prefix, $prefix.Trim(), [StringComparison]::Ordinal) -or $prefix.Length -gt 80 -or (Test-KakaoPrivateShape $prefix)) { return 'prefix_invalid' }
    $log.original_summary = $msg.text.Trim()
    $fixedPrefix = '[AI가 답변드립니다]'
    $log.reply_text = "$fixedPrefix`n$($reply.text)"
    if (-not [string]::Equals($prefix, $fixedPrefix, [StringComparison]::Ordinal)) { $log.reply_text = "$fixedPrefix`n$prefix`n$($reply.text)" }
    if (-not [string]::Equals($initialConfig, (Get-KakaoConfigSnapshot $Paths), [StringComparison]::Ordinal)) { return 'configuration_changed' }
    $configSnapshot = Get-KakaoConfigSnapshot $Paths $reply.evidence.notice_file
    $noticeFile = Resolve-KakaoFile $Paths.Root $reply.evidence.notice_file @('기관설정', '지식')
    if (-not [string]::Equals($reply.evidence.notice_sha256, (Get-KakaoFileHash $noticeFile), [StringComparison]::Ordinal)) {
        return 'configuration_changed'
    }
    $log.evidence = $reply.evidence
    $log.auto_reply_enabled = Get-KakaoFlag $settings 'auto_reply_enabled' $false
    $log.room_auto_reply = Get-KakaoFlag $room 'auto_reply' $false

    $local = $null
    if ([IO.File]::Exists($Paths.Local)) { $local = Read-KakaoJson $Paths.Local }
    $localTestMode = Get-KakaoFlag $local 'test_mode' $true
    if ($TestMode -or $localTestMode) { return 'test_mode' }
    if (-not $log.auto_reply_enabled) { return 'org_auto_reply_off' }
    if (-not $log.room_auto_reply) { return 'room_auto_reply_off' }

    $id = Get-KakaoAdapterId $room
    if (-not [string]::Equals($msg.adapter, $id, [StringComparison]::Ordinal)) { return 'adapter_changed' }
    $adapter = Get-KakaoAdapter $id
    if (-not $adapter.CanSend -or -not $adapter.Measured) { return 'send_unavailable' }
    if ($id -ceq 'uia') {
        $block = Get-KakaoUiaSendBlock $Paths $room.name $room.members (Get-KakaoField $msg 'collected_at')
        if ($block -cne 'ok') { return $block }
        $collected = ConvertTo-KakaoTime (Get-KakaoField $msg 'collected_at')
        if ($collected -gt $now -or $collected -lt $now.AddMinutes(-30)) { return 'uia_message_needs_review' }
    }

    $limit = Get-KakaoField $room 'hourly_limit' 2
    if (($limit -isnot [int] -and $limit -isnot [long]) -or $limit -lt 1 -or $limit -gt [int]::MaxValue) {
        return 'hourly_limit_invalid'
    }
    if (-not (Test-KakaoCurrentBatch $Paths $BatchId $Day $MessageHash $room.name)) { return 'not_current_batch' }
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { return $history.reason }
    $reservations = @($history.rows | Where-Object { $_.result -ceq 'reserved' -and (Get-KakaoField $_ 'kind' 'auto_reply') -ceq 'auto_reply' })
    if (@($reservations | Where-Object { [string]::Equals($_.message_hash, $MessageHash, [StringComparison]::Ordinal) }).Count -gt 0) {
        return 'already_attempted'
    }
    $cutoff = $now.AddHours(-1)
    $recent = @($reservations | Where-Object {
        [string]::Equals($_.room, $room.name, [StringComparison]::Ordinal) -and
            (ConvertTo-KakaoTime $_.time) -gt $cutoff
    })
    if ($recent.Count -ge $limit) { return 'hourly_limit' }

    $adapterArgs = @{ Room = $room.name }
    $inputFile = Get-KakaoInput $Paths $room $id
    if ($null -ne $inputFile) { $adapterArgs.InputPath = $inputFile }
    try {
        $observed = ConvertFrom-KakaoJson (& (Join-Path $adapter.Dir 'inspect.ps1') @adapterArgs)
        if (-not (Test-ObservedRoom $observed $room)) { return 'room_mismatch' }
        $log.room_evidence = $observed.evidence
    } catch {
        return 'room_unverified'
    }

    # 화면의 방 확인이 끝난 뒤 기관 설정, 개인 시험 모드, 공지, 수집 회차를 다시 확인한다.
    if (-not [string]::Equals($configSnapshot, (Get-KakaoConfigSnapshot $Paths $reply.evidence.notice_file), [StringComparison]::Ordinal)) { return 'configuration_changed' }
    $latestSettings = Read-KakaoSettings $Paths
    $latestRoom = @($latestSettings.rooms | Where-Object { [string]::Equals($_.name, $msg.room, [StringComparison]::Ordinal) })
    $latestLocal = $null
    if ([IO.File]::Exists($Paths.Local)) { $latestLocal = Read-KakaoJson $Paths.Local }
    if ((Get-KakaoFlag $latestLocal 'test_mode' $true) -or -not (Get-KakaoFlag $latestSettings 'auto_reply_enabled' $false) -or
        $latestRoom.Count -ne 1 -or -not (Get-KakaoFlag $latestRoom[0] 'auto_reply' $false)) { return 'configuration_changed' }
    if (-not (Test-KakaoCurrentBatch $Paths $BatchId $Day $MessageHash $room.name)) { return 'not_current_batch' }
    $latestRows = @(Read-KakaoJsonLines $source | Where-Object { [string]::Equals($_.message_hash, $MessageHash, [StringComparison]::Ordinal) })
    if ($latestRows.Count -ne 1) { return 'message_mismatch' }
    $latestMessage = ConvertTo-KakaoMessage $latestRows[0] $msg.room $msg.adapter
    if (-not [string]::Equals($latestMessage.message_hash, $MessageHash, [StringComparison]::Ordinal)) { return 'message_mismatch' }
    $latestReply = Get-KakaoReply $Paths $latestRows[0] $RuleId ([DateTimeOffset]::UtcNow)
    if ($latestReply.reason -cne 'eligible' -or -not [string]::Equals($latestReply.text, $reply.text, [StringComparison]::Ordinal)) { return 'configuration_changed' }
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { return $history.reason }

    if ($id -ceq 'uia') {
        $block = Get-KakaoUiaSendBlock $Paths $room.name $room.members $msg.collected_at
        if ($block -cne 'ok') { return $block }
    }
    $reservationId = [Guid]::NewGuid().ToString('N')
    $gateStarted = Get-KakaoProcessStart $PID
    $attempt = [ordered]@{
        gate_pid = $PID; gate_started_at = $gateStarted
        kind = 'auto_reply'
        time = [DateTimeOffset]::UtcNow.ToString('o', $script:KakaoCulture)
        room = $room.name
        message_hash = $MessageHash
        rule_id = $RuleId
        batch_id = $BatchId
        original_summary = $log.original_summary
        reply_text = $log.reply_text
        adapter = $id
        room_evidence = $observed.evidence
        reservation_id = $reservationId
        members = $room.members
        result = 'reserved'
    }
    Add-KakaoSendRecord $Paths $attempt

    if (-not [string]::Equals($configSnapshot, (Get-KakaoConfigSnapshot $Paths $reply.evidence.notice_file), [StringComparison]::Ordinal)) { return 'configuration_changed' }
    if (-not (Test-KakaoCurrentBatch $Paths $BatchId $Day $MessageHash $room.name)) { return 'not_current_batch' }
    $ready = Read-KakaoSendHistory $Paths
    if ($ready.reason -cne 'ok') { return $ready.reason }
    if ($id -ceq 'uia') {
        $block = Get-KakaoUiaSendBlock $Paths $room.name $room.members $msg.collected_at
        if ($block -cne 'ok') { return $block }
    }
    $issued = [DateTimeOffset]::UtcNow
    $permit = [ordered]@{
        id = $reservationId; kind = 'auto_reply'; work_dir = $Paths.Root; adapter = $id; room = $room.name; members = $room.members
        text_sha256 = Get-KakaoHash $room.name '' '' $log.reply_text 'send-reservation'
        message_hash = $MessageHash; batch_id = $BatchId; day = $Day
        gate_pid = $PID; gate_started_at = $gateStarted
        collected_at = Get-KakaoField $msg 'collected_at'
        created_at = $issued.ToString('o'); expires_at = $issued.AddMinutes(2).ToString('o')
    }
    $permitDir = Join-Path $Paths.State 'send-reservations'
    $null = [IO.Directory]::CreateDirectory($permitDir)
    $permitPath = Join-Path $permitDir ($reservationId + '.json')
    Write-KakaoAtomic $permitPath (ConvertTo-Json -InputObject $permit -Depth 5 -Compress)
    $attempt.result = 'send_unconfirmed'
    try {
        $receipt = ConvertFrom-KakaoJson (& (Join-Path $adapter.Dir 'send.ps1') @adapterArgs -Text $log.reply_text -ExpectMembers $room.members -WorkDir $Paths.Root -BatchId $BatchId -ReservationId $reservationId)
        $proof = Get-KakaoField $receipt 'evidence'
        if ($proof -is [string] -and $proof -cmatch '^[a-z0-9_]{1,100}$') {
            $attempt.adapter_evidence = $proof
            $log.adapter_evidence = $proof
            if (Test-ObservedRoom $receipt $room) {
                $attempt.result = 'sent'
                if ($id -ceq 'fake') { $attempt.result = 'simulated' }
            }
        }
    } catch {
        $attempt.result = 'send_unconfirmed'
    }
    finally {
        # 어댑터 오류 등으로 쓰이지 않은 예약도 이후 직접 호출에 남겨 두지 않는다.
        [IO.File]::Delete($permitPath)
    }
    Add-KakaoSendRecord $Paths $attempt
    return $attempt.result
}

$paths = Get-KakaoPaths $WorkDir
$lock = Enter-KakaoLock $paths
try {
    $log = [ordered]@{
        time = [DateTimeOffset]::UtcNow.ToString('o', $script:KakaoCulture)
        day = $Day
        batch_id = $BatchId
        room = $null
        message_hash = $MessageHash
        rule_id = $RuleId
        original_summary = $null
        reply_text = $null
        evidence = $null
        result = 'guard_error'
    }
    try {
        Clear-KakaoUnusedPermits $paths
        $log.result = Invoke-KakaoGuard $paths $log
    } catch {
        $log.result = 'guard_error'
    }
    Add-KakaoJournal (Join-Path $paths.State 'send-log.jsonl') $log
    ConvertTo-Json -InputObject $log -Depth 8 -Compress
} finally {
    $lock.Dispose()
}
