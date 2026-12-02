[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][string]$InputPath
)
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

$fixture = Read-KakaoJson $InputPath
$observed = $fixture.observed
if ($observed.Count -eq 1) {
    [ordered]@{
        success = $true
        room = $observed[0].room
        members = $observed[0].members
        evidence = 'fake_room_check'
    } | ConvertTo-Json -Compress
} else {
    [ordered]@{ success = $false; evidence = 'fake_room_ambiguous' } | ConvertTo-Json -Compress
}
