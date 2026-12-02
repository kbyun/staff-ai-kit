[CmdletBinding()]
param(
    [string]$WorkDir,
    [string]$BatchId,
    [string]$ReservationId,
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][string]$Text,
    [Parameter(Mandatory)][int]$ExpectMembers,
    [Parameter(Mandatory)][string]$InputPath
)
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

if (-not (Use-KakaoSendReservation $WorkDir $ReservationId $BatchId 'fake' $Room $ExpectMembers $Text)) {
    [ordered]@{ success = $false; evidence = 'send_reservation_rejected' } | ConvertTo-Json -Compress
    return
}


$null = $Text
$observed = ConvertFrom-KakaoJson (& (Join-Path $PSScriptRoot 'inspect.ps1') -Room $Room -InputPath $InputPath)
if (-not $observed.success -or -not [string]::Equals($observed.room, $Room, [StringComparison]::Ordinal) -or $observed.members -ne $ExpectMembers) {
    [ordered]@{ success = $false; evidence = 'fake_room_changed' } | ConvertTo-Json -Compress
    return
}

$fixture = Read-KakaoJson $InputPath
if (Get-KakaoFlag $fixture 'unknown_send_result' $false) {
    [ordered]@{ success = $false; evidence = 'fake_send_unconfirmed' } | ConvertTo-Json -Compress
    return
}
[ordered]@{
    success = $true
    room = $observed.room
    members = $observed.members
    evidence = 'fake_simulated_receipt'
} | ConvertTo-Json -Compress
