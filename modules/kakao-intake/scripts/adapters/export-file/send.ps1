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

if ($null -eq (Use-KakaoSendReservation $WorkDir $ReservationId $BatchId 'export-file' $Room $ExpectMembers $Text)) {
    [ordered]@{ success = $false; evidence = 'send_reservation_rejected' } | ConvertTo-Json -Compress
    return
}

[ordered]@{ success = $false; evidence = 'export_read_only' } | ConvertTo-Json -Compress
