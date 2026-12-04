function Read-KakaoNoticeJournal {
    param($Paths)
    $history = Read-KakaoSendLedger $Paths
    if ($history.reason -cne 'ok') { throw 'send_history_invalid' }
    $marker = Join-Path $Paths.State 'send-initialized.json'
    $file = Join-Path $Paths.State 'notice-send-log.jsonl'
    $state = $history.state
    $sha = 'missing'
    $text = ''
    if ([IO.File]::Exists($file)) {
        $bytes = [IO.File]::ReadAllBytes($file)
        $sha = Get-KakaoBytesSha256 $bytes
        $text = $script:KakaoUtf8.GetString($bytes).TrimStart([char]0xFEFF)
    }
    $rows = @(foreach ($line in ($text -split "`n")) {
        if (-not [string]::IsNullOrWhiteSpace($line)) { ConvertFrom-KakaoJson $line }
    })
    $saved = Get-KakaoField $state 'notice_log'
    $pending = Get-KakaoField $state 'notice_log_pending'
    if ($null -eq $saved) {
        # 이전 버전의 공지 로그를 한 번 인수한다. 이미 시작된 목록은 계속 막는다.
        if ($null -ne $pending) { throw 'send_history_invalid' }
        foreach ($row in $rows) {
            $null = ConvertTo-KakaoTime $row.time
            if ($row.mode -cnotin @('Check', 'Send', 'Cancel') -or $row.phase -cnotin @('start', 'end') -or
                $row.list_id -cnotmatch '\A[a-f0-9]{32}\z' -or $row.list_sha256 -cnotmatch '\A[a-f0-9]{64}\z') {
                throw 'send_history_invalid'
            }
        }
        $state | Add-Member -NotePropertyName notice_log -NotePropertyValue ([ordered]@{ count = $rows.Count; sha256 = $sha })
        Write-KakaoAtomic $marker (ConvertTo-Json -InputObject $state -Depth 10 -Compress)
    } else {
        if (-not (Test-KakaoInteger $saved.count 0) -or
            ($saved.sha256 -cnotmatch '\A[a-f0-9]{64}\z' -and ($saved.sha256 -cne 'missing' -or $saved.count -ne 0))) {
            throw 'send_history_invalid'
        }
        $matchesSaved = $saved.count -eq $rows.Count -and [string]::Equals($saved.sha256, $sha, [StringComparison]::Ordinal)
        if ($null -ne $pending) {
            # 중단 직전의 원본 또는 새 기록과 정확히 맞을 때만 복구한다.
            if (-not (Test-KakaoInteger $pending.count 1) -or $pending.count -ne ($saved.count + 1) -or
                $pending.sha256 -cnotmatch '\A[a-f0-9]{64}\z') { throw 'send_history_invalid' }
            if ($pending.count -eq $rows.Count -and [string]::Equals($pending.sha256, $sha, [StringComparison]::Ordinal)) {
                $state.notice_log = $pending
            } elseif (-not $matchesSaved) { throw 'send_history_invalid' }
            $state.PSObject.Properties.Remove('notice_log_pending')
            Write-KakaoAtomic $marker (ConvertTo-Json -InputObject $state -Depth 10 -Compress)
        } elseif (-not $matchesSaved) { throw 'send_history_invalid' }
    }
    [pscustomobject]@{ File = $file; Marker = $marker; State = $state; Rows = $rows; Text = $text }
}

function Add-KakaoNoticeJournal {
    param($Paths, $Record)
    $log = Read-KakaoNoticeJournal $Paths
    $text = $log.Text
    if ($text.Length -gt 0 -and -not $text.EndsWith("`n", [StringComparison]::Ordinal)) { $text += "`n" }
    $text += (ConvertTo-Json -InputObject $Record -Depth 10 -Compress) + "`n"
    $next = [ordered]@{ count = $log.Rows.Count + 1; sha256 = Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes($text)) }
    $log.State | Add-Member -NotePropertyName notice_log_pending -NotePropertyValue $next
    Write-KakaoAtomic $log.Marker (ConvertTo-Json -InputObject $log.State -Depth 10 -Compress)
    Write-KakaoAtomic $log.File $text
    $log.State.notice_log = $next
    $log.State.PSObject.Properties.Remove('notice_log_pending')
    Write-KakaoAtomic $log.Marker (ConvertTo-Json -InputObject $log.State -Depth 10 -Compress)
}

function Get-KakaoNoticeCheckPath {
    param($Paths, [string]$Id)
    Resolve-KakaoFile $Paths.Root ".상태/kakao-intake/notice-checks/$Id.json" @('.상태') -AllowMissing
}

function Read-KakaoNoticeCheck {
    param($Paths, $Log, [string]$Id)
    if ($Id -cnotmatch '\A[a-f0-9]{32}\z') { throw 'check_missing' }
    $events = @($Log.Rows | Where-Object { [string]::Equals((Get-KakaoField $_ 'check_id'), $Id, [StringComparison]::Ordinal) })
    $issued = @($events | Where-Object { $_.mode -ceq 'Check' -and $_.phase -ceq 'end' })
    if ($issued.Count -eq 0) { throw 'check_missing' }
    $file = Get-KakaoNoticeCheckPath $Paths $Id
    if (@($events | Where-Object { $_.mode -ceq 'Send' -and $_.phase -ceq 'start' }).Count -gt 0) {
        if ([IO.File]::Exists($file)) { [IO.File]::Delete($file) }
        throw 'check_missing'
    }
    if (@($Log.Rows | Where-Object { $_.mode -ceq 'Cancel' -and $_.list_id -ceq $issued[0].list_id }).Count -gt 0) {
        throw 'list_cancelled'
    }
    if (-not [IO.File]::Exists($file)) { throw 'check_missing' }
    $latest = $Log.Rows | Where-Object { $_.mode -ceq 'Check' -and $_.list_id -ceq $issued[0].list_id } | Select-Object -Last 1
    if ((Get-KakaoField $latest 'check_id') -cne $Id) { throw 'check_superseded' }
    try {
        $bytes = [IO.File]::ReadAllBytes($file)
        $clockEpoch = Get-KakaoField (Get-KakaoField $Log.State 'notice_recovery') 'id'
        if ($issued.Count -ne 1 -or
            -not [string]::Equals($issued[0].check_sha256, (Get-KakaoBytesSha256 $bytes), [StringComparison]::Ordinal) -or
            -not [StringComparer]::Ordinal.Equals((Get-KakaoField $issued[0] 'clock_epoch'), $clockEpoch)) {
            throw 'check_mismatch'
        }
        $check = ConvertFrom-KakaoJson ($script:KakaoUtf8.GetString($bytes))
        $created = ConvertTo-KakaoTime $check.created_at
        $expires = ConvertTo-KakaoTime $check.expires_at
        $now = [DateTimeOffset]::UtcNow
        if (-not [string]::Equals($check.check_id, $Id, [StringComparison]::Ordinal) -or
            -not [string]::Equals($check.list_id, $issued[0].list_id, [StringComparison]::Ordinal) -or
            -not [string]::Equals($check.list_sha256, $issued[0].list_sha256, [StringComparison]::Ordinal) -or $expires -ne $created.AddMinutes(10) -or $created -gt $now) {
            throw 'check_mismatch'
        }
    } catch { throw 'check_mismatch' }
    if ($expires -le $now) { throw 'check_expired' }
    return [pscustomobject]@{ Data = $check; File = $file; Sha256 = $issued[0].check_sha256; Expires = $expires }
}
