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
    $matched = @(Read-KakaoJsonLines $source | Where-Object { $_.message_hash -ceq $MessageHash })
    if ($matched.Count -ne 1) { return 'message_missing' }
    $msg = $matched[0]
    $log.room = $msg.room
    $log.original_summary = "자동 답장 검토 대상 글($($msg.text.Length)자)"
    $canonical = ConvertTo-KakaoMessage $msg $msg.room $msg.adapter
    if ($canonical.message_hash -cne $MessageHash) { return 'message_mismatch' }

    $initialConfig = Get-KakaoConfigSnapshot $Paths
    $settings = Read-KakaoSettings $Paths
    $selected = @($settings.rooms | Where-Object { [string]::Equals($_.name, $msg.room, [StringComparison]::Ordinal) })
    if ($selected.Count -ne 1) { return 'room_unregistered' }
    $room = $selected[0]
    $now = [DateTimeOffset]::UtcNow
    $reply = Get-KakaoReply $Paths $msg $RuleId $now
    if ($reply.reason -cne 'eligible') { return $reply.reason }

    $prefix = Get-KakaoField $settings 'reply_prefix' '[AI가 답변드립니다]'
    if ($prefix -isnot [string] -or [string]::IsNullOrWhiteSpace($prefix) -or $prefix -match '[\p{C}]' -or
        $prefix -cne $prefix.Trim() -or $prefix.Length -gt 80 -or (Test-KakaoPrivateShape $prefix)) { return 'prefix_invalid' }
    $log.original_summary = $msg.text.Trim()
    $fixedPrefix = '[AI가 답변드립니다]'
    $log.reply_text = "$fixedPrefix`n$($reply.text)"
    if ($prefix -cne $fixedPrefix) { $log.reply_text = "$fixedPrefix`n$prefix`n$($reply.text)" }
    if ($initialConfig -cne (Get-KakaoConfigSnapshot $Paths)) { return 'configuration_changed' }
    $configSnapshot = Get-KakaoConfigSnapshot $Paths $reply.evidence.notice_file
    if ($reply.evidence.notice_sha256 -cne (Get-KakaoFileHash (Resolve-KakaoFile $Paths.Root $reply.evidence.notice_file @('기관설정', '지식')))) { return 'configuration_changed' }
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
    if ($msg.adapter -cne $id) { return 'adapter_changed' }
    $adapter = Get-KakaoAdapter $id
    if (-not $adapter.CanSend -or $adapter.Status -cne '실측됨') { return 'send_unavailable' }

    $limit = Get-KakaoField $room 'hourly_limit' 2
    if (($limit -isnot [int] -and $limit -isnot [long]) -or $limit -lt 1 -or $limit -gt [int]::MaxValue) {
        return 'hourly_limit_invalid'
    }
    if (-not (Test-KakaoCurrentBatch $Paths $BatchId $Day $MessageHash)) { return 'not_current_batch' }
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { return $history.reason }
    $reservations = @($history.rows | Where-Object { $_.result -ceq 'reserved' })
    if (@($reservations | Where-Object { $_.message_hash -ceq $MessageHash }).Count -gt 0) {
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
    if ($configSnapshot -cne (Get-KakaoConfigSnapshot $Paths $reply.evidence.notice_file)) { return 'configuration_changed' }
    $latestSettings = Read-KakaoSettings $Paths
    $latestRoom = @($latestSettings.rooms | Where-Object { [string]::Equals($_.name, $msg.room, [StringComparison]::Ordinal) })
    $latestLocal = $null
    if ([IO.File]::Exists($Paths.Local)) { $latestLocal = Read-KakaoJson $Paths.Local }
    if ((Get-KakaoFlag $latestLocal 'test_mode' $true) -or -not (Get-KakaoFlag $latestSettings 'auto_reply_enabled' $false) -or
        $latestRoom.Count -ne 1 -or -not (Get-KakaoFlag $latestRoom[0] 'auto_reply' $false)) { return 'configuration_changed' }
    if (-not (Test-KakaoCurrentBatch $Paths $BatchId $Day $MessageHash)) { return 'not_current_batch' }
    $latestRows = @(Read-KakaoJsonLines $source | Where-Object { $_.message_hash -ceq $MessageHash })
    if ($latestRows.Count -ne 1 -or (ConvertTo-KakaoMessage $latestRows[0] $msg.room $msg.adapter).message_hash -cne $MessageHash) { return 'message_mismatch' }
    $latestReply = Get-KakaoReply $Paths $latestRows[0] $RuleId ([DateTimeOffset]::UtcNow)
    if ($latestReply.reason -cne 'eligible' -or $latestReply.text -cne $reply.text) { return 'configuration_changed' }
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { return $history.reason }

    $attempt = [ordered]@{
        time = [DateTimeOffset]::UtcNow.ToString('o', $script:KakaoCulture)
        room = $room.name
        message_hash = $MessageHash
        rule_id = $RuleId
        batch_id = $BatchId
        original_summary = $log.original_summary
        reply_text = $log.reply_text
        adapter = $id
        room_evidence = $observed.evidence
        result = 'reserved'
    }
    Add-KakaoSendRecord $Paths $attempt

    if ($configSnapshot -cne (Get-KakaoConfigSnapshot $Paths $reply.evidence.notice_file)) { return 'configuration_changed' }
    if (-not (Test-KakaoCurrentBatch $Paths $BatchId $Day $MessageHash)) { return 'not_current_batch' }
    $ready = Read-KakaoSendHistory $Paths
    if ($ready.reason -cne 'ok') { return $ready.reason }
    $attempt.result = 'send_unconfirmed'
    try {
        $receipt = ConvertFrom-KakaoJson (& (Join-Path $adapter.Dir 'send.ps1') @adapterArgs -Text $log.reply_text -ExpectMembers $room.members)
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
        $log.result = Invoke-KakaoGuard $paths $log
    } catch {
        $log.result = 'guard_error'
    }
    Add-KakaoJournal (Join-Path $paths.State 'send-log.jsonl') $log
    ConvertTo-Json -InputObject $log -Depth 8 -Compress
} finally {
    $lock.Dispose()
}
