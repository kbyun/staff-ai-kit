[CmdletBinding()]
param([Parameter(Mandatory)][string]$WorkDir)

. (Join-Path $PSScriptRoot 'common.ps1')
. (Join-Path $PSScriptRoot 'uia-inbox.ps1')

$paths = Get-KakaoPaths $WorkDir
# Claude가 수집 결과를 정리하거나 발신을 확인하는 동안에는 다음 예약에서 다시 읽는다.
try { $lock = Enter-KakaoLock $paths } catch { return }
try {
    $settings = Read-KakaoSettings $paths
    $rooms = @($settings.rooms | Where-Object { (Get-KakaoFlag $_ 'intake' $true) -and (Get-KakaoAdapterId $_) -ceq 'uia' })
    if ($rooms.Count -eq 0) { return }
    $adapter = Get-KakaoAdapter 'uia'
    if (-not $adapter.CanRead -or -not $adapter.Measured) { return }
    $inbox = Read-KakaoUiaInbox $paths
    $errors = 0
    foreach ($room in $rooms) {
        $progress = Receive-KakaoUiaRoom $paths $inbox $room $adapter
        if ($progress.status -cne 'ok') { $errors++ }
    }
    Save-KakaoUiaInbox $paths $inbox
    if ($errors -gt 0) { throw '일부 등록 방을 읽지 못했습니다. Claude에서 카톡 정리를 실행해 안내를 확인해 주세요.' }
} finally {
    $lock.Dispose()
}
