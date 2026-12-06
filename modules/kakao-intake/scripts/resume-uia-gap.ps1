[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkDir,
    [Parameter(Mandatory)][string]$Room,
    [switch]$GapReviewed,
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$ReviewNote
)

. (Join-Path $PSScriptRoot 'common.ps1')
. (Join-Path $PSScriptRoot 'uia-inbox.ps1')

$paths = Get-KakaoPaths $WorkDir
$lock = Enter-KakaoLock $paths
try {
    if (-not $GapReviewed -or [string]::IsNullOrWhiteSpace($ReviewNote) -or
        $ReviewNote.Length -gt 500 -or $ReviewNote -match '[\p{C}]') {
        throw '놓친 구간을 사람이 확인한 뒤 확인 표시와 짧은 점검 내용을 남겨 주세요.'
    }
    $settings = Read-KakaoSettings $paths
    $rooms = @($settings.rooms | Where-Object { [string]::Equals($_.name, $Room, [StringComparison]::Ordinal) })
    if ($rooms.Count -ne 1 -or (Get-KakaoAdapterId $rooms[0]) -cne 'uia') { throw '화면에서 읽는 등록 방을 확인해 주세요.' }
    $inbox = Read-KakaoUiaInbox $paths
    $states = @($inbox.rooms | Where-Object { [string]::Equals($_.room, $Room, [StringComparison]::Ordinal) })
    if ($states.Count -ne 1 -or $states[0].gap -isnot [bool] -or -not $states[0].gap -or
        $states[0].members -ne $rooms[0].members) { throw '해당 방의 누락 차단과 등록 인원을 확인해 주세요.' }
    $state = $states[0]
    $auditPath = Join-Path $paths.State 'gap-recovery.jsonl'
    $audit = [ordered]@{
        id = [Guid]::NewGuid().ToString('N'); time = [DateTimeOffset]::UtcNow.ToString('o')
        action = 'gap_recovery_started'; room = $Room; members = $state.members
        gap_reviewed = $true; review_note = $ReviewNote.Trim(); previous_latest = $state.latest; previous_floor = $state.floor
    }
    Add-KakaoJournal $auditPath $audit
    # 옛 후보는 해제해도 살아나지 않는다. 새로 확인한 화면 이후 글부터 다시 받는다.
    Invalidate-KakaoRoomCandidates $paths $Room
    $state.started = $false
    $progress = Receive-KakaoUiaRoom $paths $inbox $rooms[0] (Get-KakaoAdapter 'uia')
    if ($progress.status -cne 'ok' -or -not $progress.members_verified) { throw '현재 방 화면을 확인하지 못해 누락 차단을 유지합니다.' }
    $state = $progress.state
    # 기준이 아직 없는 읽기에서 생긴 안내는 다음 정리까지 보존한다.
    if ($state.started) { $state.pending = @() }
    else { $state.pending = @($state.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }) }
    $state.floor = $state.latest
    $state.gap = $false
    $state | Add-Member -NotePropertyName reply_after -NotePropertyValue ([DateTimeOffset]::UtcNow.ToString('o')) -Force
    Save-KakaoUiaInbox $paths $inbox
    $audit.action = 'gap_recovery_completed'
    $audit.time = [DateTimeOffset]::UtcNow.ToString('o')
    $audit.current_latest = $state.latest
    $audit.reply_after = $state.reply_after
    Add-KakaoJournal $auditPath $audit
    $notice = '확인한 방의 누락 차단을 해제했습니다. 지금 화면 뒤에 온 새 글부터 다시 검사합니다. 예전 글은 초안으로 남기며 기관과 방의 승인, 시험 모드는 그대로입니다.'
    if (-not $state.started) { $notice = '아직 기준으로 삼을 글이 화면에 없습니다. 방 창에 읽을 수 있는 글이 보이면 그때부터 정리합니다.' }
    $unreadableCount = @($state.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count
    if ($unreadableCount -gt 0) { $notice += " 읽지 못한 글 $unreadableCount" + '건 — 카톡에서 직접 확인해 주세요' }
    [ordered]@{
        result = 'gap_recovery_completed'
        notice = $notice
        audit_path = $auditPath
    } | ConvertTo-Json -Compress
} finally {
    $lock.Dispose()
}
