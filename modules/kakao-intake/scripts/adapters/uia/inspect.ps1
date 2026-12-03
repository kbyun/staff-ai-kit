[CmdletBinding()]
param([Parameter(Mandatory)][string]$Room)

. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')
. (Join-Path $PSScriptRoot 'window.ps1')

try {
    $target = Get-KakaoUiaRoom $Room
    [ordered]@{ success = $true; room = $target.room; members = $target.members; evidence = 'uia_exact_title_and_members' } |
        ConvertTo-Json -Compress
} catch {
    [ordered]@{ success = $false; evidence = 'uia_room_unverified' } | ConvertTo-Json -Compress
}
