[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkDir,
    [switch]$ClockConfirmed,
    [switch]$HistoryReviewed,
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$ReviewNote
)

. (Join-Path $PSScriptRoot 'common.ps1')

function Get-KakaoExistingNoticeListIds {
    param([string]$Directory)
    if (-not [IO.Directory]::Exists($Directory)) { return }
    Assert-KakaoPathAttributes $Directory ([IO.File]::GetAttributes($Directory))
    foreach ($file in [IO.Directory]::EnumerateFiles($Directory, '보내기목록_*.json')) {
        if ([IO.Path]::GetFileName($file) -cmatch '\A보내기목록_([a-f0-9]{32})\.json\z') { $Matches[1] }
    }
    foreach ($child in [IO.Directory]::EnumerateDirectories($Directory)) {
        try { Assert-KakaoPathAttributes $child ([IO.File]::GetAttributes($child)) }
        catch { continue } # 공지 발신도 이 경로를 거부한다.
        Get-KakaoExistingNoticeListIds $child
    }
}

$paths = Get-KakaoPaths $WorkDir
$lock = Enter-KakaoLock $paths
try {
    if (-not $ClockConfirmed -or -not $HistoryReviewed -or [string]::IsNullOrWhiteSpace($ReviewNote) -or
        $ReviewNote.Length -gt 500 -or $ReviewNote -match '[\p{C}]') {
        throw 'PC 날짜·시간대와 기존 발신 기록을 확인한 뒤 확인 표시와 짧은 점검 내용을 남겨 주세요.'
    }
    # 시계 차단만 풀 수 있다. 유실·잘림·손상은 새 기록으로 덮어 해결하지 않는다.
    $history = Read-KakaoSendLedger $paths
    if ($history.reason -cne 'ok') { throw '발신 기록이 맞지 않습니다. 원본과 초기화 표식을 함께 복구해야 합니다.' }
    $clock = Get-KakaoClock
    $now = ConvertTo-KakaoTime $clock.utc
    if (@($history.rows | Where-Object { (ConvertTo-KakaoTime $_.time) -gt $now.AddSeconds(120) }).Count -gt 0) {
        throw '현재보다 뒤인 발신 기록이 있습니다. PC 날짜·시간대를 다시 확인하고 관리자에게 기록 점검을 요청해 주세요.'
    }
    $auditPath = Join-Path $paths.State 'clock-recovery.jsonl'
    $audit = [ordered]@{
        id = [Guid]::NewGuid().ToString('N')
        time = $now.ToString('o', $script:KakaoCulture)
        action = 'clock_recovery_started'
        clock_confirmed = $true
        history_reviewed = $true
        review_note = $ReviewNote.Trim()
        previous_clock = $history.state.clock
        previous_clock_blocked = $history.state.clock_blocked
        current_clock = $clock
        ledger_sha256 = $history.state.sha256
        ledger_count = $history.state.count
        unconfirmed_count = @($history.rows | Where-Object { $_.result -ceq 'send_unconfirmed' }).Count
    }
    Add-KakaoJournal $auditPath $audit
    # 예전 회차의 남은 글은 재개 직후 발신하지 않는다. 새로 수집한 글부터 검사한다.
    [IO.File]::Delete((Join-Path $paths.State 'current-intake.json'))
    # 뒤로 고친 시계에서는 지난 목록의 생성 시각이 지금보다 클 수도 있다.
    $oldRecovery = Get-KakaoField $history.state 'notice_recovery'
    $oldIds = Get-KakaoField $oldRecovery 'lists' @()
    $noticeDir = Resolve-KakaoFile $paths.Root '결과/공지' @('결과') -AllowMissing
    $seenIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $listIds = [string[]]@($oldIds + @(Get-KakaoExistingNoticeListIds $noticeDir) | Where-Object { $seenIds.Add($_) })
    [Array]::Sort($listIds, [StringComparer]::Ordinal)
    $history.state | Add-Member -NotePropertyName notice_recovery -NotePropertyValue ([ordered]@{
        id = $audit.id; time = $now.ToString('o'); lists = $listIds
    }) -Force
    $history.state.clock = $clock
    $history.state.clock_blocked = $false
    Write-KakaoAtomic (Join-Path $paths.State 'send-initialized.json') (ConvertTo-Json -InputObject $history.state -Depth 6 -Compress)
    $audit.action = 'clock_recovery_completed'
    Add-KakaoJournal $auditPath $audit
    [ordered]@{
        result = 'clock_recovery_completed'
        notice = '시계 점검 차단을 해제했습니다. 기존 발신 기록과 시험 모드, 기관·방 스위치는 그대로입니다. 새 글을 수집해 검사하고, 공지는 새 목록을 만들어 다시 점검합니다.'
        audit_path = $auditPath
        ledger_count = $history.state.count
    } | ConvertTo-Json -Depth 4 -Compress
} finally {
    $lock.Dispose()
}
