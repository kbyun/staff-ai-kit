[CmdletBinding()]
param(
    [string]$WorkDir,
    [string]$BatchId,
    [string]$ReservationId,
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][string]$Text,
    [Parameter(Mandatory)][int]$ExpectMembers
)
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

if ($null -eq (Use-KakaoSendReservation $WorkDir $ReservationId $BatchId 'clipboard' $Room $ExpectMembers $Text)) {
    [ordered]@{ success = $false; evidence = 'send_reservation_rejected' } | ConvertTo-Json -Compress
    return
}

[ordered]@{ success = $false; evidence = 'not_verified' } | ConvertTo-Json -Compress
