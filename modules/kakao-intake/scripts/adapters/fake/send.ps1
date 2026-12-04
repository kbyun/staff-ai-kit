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

. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'notice-common.ps1')

$permit = Use-KakaoSendReservation $WorkDir $ReservationId $BatchId 'fake' $Room $ExpectMembers $Text
if ($null -eq $permit) {
    [ordered]@{ success = $false; evidence = 'send_reservation_rejected' } | ConvertTo-Json -Compress
    return
}
if (-not (Test-KakaoSendText $permit $Text)) {
    [ordered]@{ success = $false; evidence = 'text_rule_rejected' } | ConvertTo-Json -Compress
    return
}


$observed = ConvertFrom-KakaoJson (& (Join-Path $PSScriptRoot 'inspect.ps1') -Room $Room -InputPath $InputPath)
if (-not $observed.success -or -not [string]::Equals($observed.room, $Room, [StringComparison]::Ordinal) -or $observed.members -ne $ExpectMembers) {
    $evidence = 'fake_room_changed'
    if ($observed.success -and [string]::Equals($observed.room, $Room, [StringComparison]::Ordinal) -and
        $observed.members -ne $ExpectMembers) { $evidence = 'members_changed' }
    [ordered]@{ success = $false; evidence = $evidence } | ConvertTo-Json -Compress
    return
}

$fixture = Read-KakaoJson $InputPath
if (Get-KakaoFlag $fixture 'unknown_send_result' $false) {
    [ordered]@{ success = $false; evidence = 'fake_send_unconfirmed' } | ConvertTo-Json -Compress
    return
}
$ownTexts = Get-KakaoField $fixture 'own_texts' @()
if ($permit.kind -ceq 'notice' -and (-not (Get-KakaoFlag $fixture 'input_empty' $true) -or
    @($ownTexts | Where-Object {
        $_ -is [string] -and [string]::Equals($_.Replace("`r`n", "`n").Replace("`r", "`n"), $Text, [StringComparison]::Ordinal)
    }).Count -gt 0)) {
    [ordered]@{ success = $false; evidence = 'fake_room_changed' } | ConvertTo-Json -Compress
    return
}
if (-not (Test-KakaoPermitActive $permit)) {
    [ordered]@{ success = $false; evidence = 'send_reservation_rejected' } | ConvertTo-Json -Compress
    return
}
if ($permit.kind -ceq 'notice') {
    $reason = Get-KakaoNoticePreinvokeBlock $permit
    if ($reason) {
        [ordered]@{ success = $false; not_sent = $true; evidence = $reason } | ConvertTo-Json -Compress
        return
    }
}
$ownTexts = @($ownTexts) + @($Text.Replace("`r`n", "`n").Replace("`r", "`n"))
$fixture | Add-Member -NotePropertyName own_texts -NotePropertyValue $ownTexts -Force
Write-KakaoAtomic $InputPath (ConvertTo-Json -InputObject $fixture -Depth 15 -Compress)
[ordered]@{
    success = $true
    room = $observed.room
    members = $observed.members
    evidence = 'fake_simulated_receipt'
} | ConvertTo-Json -Compress
