[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkDir,
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][ValidateSet('Show', 'Confirm')][string]$Action,
    [int]$Members
)

. (Join-Path $PSScriptRoot 'common.ps1')
. (Join-Path $PSScriptRoot 'notice-common.ps1')

function Invoke-KakaoRoomMembers {
    param($Paths, $Output)
    $settingsHash = Get-KakaoOptionalHash $Paths.Settings
    $roomConfig = Find-KakaoRoom (Read-KakaoSettings $Paths) $Room
    $Output.registered = $null -ne $roomConfig
    if ($null -eq $roomConfig -or ($Action -eq 'Confirm' -and -not (Get-KakaoFlag $roomConfig 'notice' $false))) {
        $Output.reason = 'room_not_noticeable'
        if ($Action -eq 'Show') { return 0 }
        return 1
    }
    $id = Get-KakaoAdapterId $roomConfig
    $Output.members_registered = $roomConfig.members
    $Output.members_expected = $roomConfig.members
    $membersHash = Get-KakaoOptionalHash $Paths.Members
    $confirmations = Get-KakaoNoticeMembersFile $Paths
    $confirmation = Find-KakaoMemberConfirmation $confirmations $Room
    $Output.confirmation = $confirmation
    if ($confirmations.Invalid) {
        $Output.confirmation_reason = 'confirmation_invalid'
        $Output.message = '이 PC의 인원 확인 파일을 읽을 수 없습니다. 방 인원을 확인하고 다시 알려 주세요.'
    } elseif ($null -ne $confirmation) {
        if ($confirmation.registered -ne $roomConfig.members) {
            $Output.confirmation_reason = 'registered_members_changed'
            $Output.message = '관리자가 등록 인원을 바꿔 이 PC의 확인은 쓰지 않습니다.'
        } elseif (-not [string]::Equals((Get-KakaoField $confirmation 'adapter'), $id, [StringComparison]::Ordinal)) {
            $Output.confirmation_reason = 'confirmation_source_changed'
            $Output.message = '예전 확인의 출처가 다르거나 기록되어 있지 않습니다. 지금 방 인원을 다시 확인해 주세요.'
        } else {
            $Output.confirmation_used = $true
            $Output.members_expected = $confirmation.members
        }
    }
    try {
        if ($id -cin @('uia', 'fake')) {
            $adapter = Get-KakaoAdapter $id
            $inspectArgs = @{ Room = $Room }
            if ($id -ceq 'fake') { $inspectArgs.InputPath = Get-KakaoInput $Paths $roomConfig $id }
            $seen = ConvertFrom-KakaoJson (& (Join-Path $adapter.Dir 'inspect.ps1') @inspectArgs)
            $Output.members_seen = Get-KakaoExactRoomMembers $seen $Room
        }
    } catch { $Output.members_seen = $null }

    if ($Action -eq 'Show') { return 0 }
    if ($Output.members_seen -ne $Members) {
        $Output.reason = 'members_not_matching_screen'
        return 1
    }
    if (-not (Test-KakaoMemberChange $roomConfig.members $Members)) {
        $Output.reason = 'members_change_too_large'
        $Output.message = '다른 방일 수 있습니다. 관리자에게 등록 인원을 고쳐 달라고 하세요.'
        return 1
    }
    $evidence = 'uia_exact_title_and_members'
    if ($id -ceq 'fake') { $evidence = 'fake_simulated_confirmation' }
    $entry = [ordered]@{
        room = $Room; registered = $roomConfig.members; members = $Members
        confirmed_at = [DateTimeOffset]::Now.ToString('o'); adapter = $id; evidence = $evidence
    }
    $updated = [ordered]@{
        format = 'staff-kakao-members/1'
        rooms = @($confirmations.Rooms | Where-Object { -not [string]::Equals($_.room, $Room, [StringComparison]::Ordinal) }) + @($entry)
    }
    # 처음 하는 작업이 인원 확인이어도, 그 기록을 남기기 전에 빈 발신 기록부를 만든다.
    Initialize-KakaoSendHistory $Paths
    $file = Resolve-KakaoFile $Paths.Root '내설정/카톡/인원확인.json' @('내설정') -AllowMissing
    if (-not [string]::Equals($settingsHash, (Get-KakaoOptionalHash $Paths.Settings), [StringComparison]::Ordinal) -or -not [string]::Equals($membersHash, (Get-KakaoOptionalHash $file), [StringComparison]::Ordinal)) {
        $Output.reason = 'guard_error'
        $Output.message = '인원을 확인하는 동안 방 설정이 바뀌었습니다. 지금 인원을 다시 확인해 주세요.'
        return 2
    }
    $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $file))
    if ($confirmations.Invalid) {
        $stamp = [DateTime]::Now.ToString('yyyyMMdd-HHmmss-fffffff')
        [IO.File]::Move($file, "$file.손상-$stamp")
    }
    Write-KakaoAtomic $file (ConvertTo-Json -InputObject $updated -Depth 6)
    Add-KakaoJournal (Join-Path $Paths.State 'members-confirm.jsonl') $entry
    $Output.confirmation = $entry
    $Output.confirmation_used = $true
    $Output.confirmation_reason = $null
    $Output.message = '이 PC의 공지에 쓸 방 인원을 확인했습니다.'
    if ($id -ceq 'fake') { $Output.message = '시험 자료에서 공지에 쓸 방 인원을 확인했습니다.' }
    $Output.members_expected = $Members
    $Output.result = 'confirmed'
    return 0
}

if ($PSVersionTable.PSVersion.Major -eq 5) { [Console]::OutputEncoding = $script:KakaoUtf8 }
$output = [ordered]@{
    action = $Action; room = $Room; result = 'rejected'; reason = $null
    registered = $false; members_registered = $null; members_expected = $null; members_seen = $null
    confirmation = $null; confirmation_used = $false; confirmation_reason = $null; message = $null
}
$code = 2
$lock = $null
try {
    if ($Action -eq 'Confirm' -and $Members -lt 1) {
        $output.reason = 'members_required'
    } else {
        $paths = Get-KakaoPaths $WorkDir
        try { $lock = Enter-KakaoLock $paths } catch { $output.reason = 'lock_busy' }
        if ($null -ne $lock) {
            $code = Invoke-KakaoRoomMembers $paths $output
            if ($Action -eq 'Show') { $output.result = 'shown' }
        }
    }
} catch {
    $output.reason = 'guard_error'
} finally {
    if ($null -ne $lock) { $lock.Dispose() }
}
ConvertTo-Json -InputObject $output -Depth 8 -Compress
exit $code
