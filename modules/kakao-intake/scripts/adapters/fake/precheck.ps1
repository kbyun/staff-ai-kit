[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][int]$ExpectMembers,
    [Parameter(Mandatory)][string]$Text,
    [Parameter(Mandatory)][string]$InputPath
)

. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')
$result = [ordered]@{
    success = $false; room = $null; members = $null
    input_empty = $null; same_text_visible = $null; send_ready = $null; evidence = 'uia_room_unverified'
}
$fixture = Read-KakaoJson $InputPath
$observed = Get-KakaoField $fixture 'observed' @()
$limit = Get-KakaoField $fixture 'precheck_fail_after'
$missing = $observed.Count -eq 0
if (Test-KakaoInteger $limit 0) {
    $countFile = "$InputPath.precheck-count"
    $count = 0
    if ([IO.File]::Exists($countFile)) { $count = [int][IO.File]::ReadAllText($countFile) }
    Write-KakaoAtomic $countFile ([string]($count + 1))
    $missing = $missing -or $count -ge $limit
}
if ($missing) {
    $result.evidence = 'uia_window_missing'
} elseif ($observed.Count -gt 1) {
    $result.evidence = 'uia_window_duplicate'
} else {
    $result.success = $true
    $result.room = $observed[0].room
    $result.members = $observed[0].members
    $result.send_ready = Get-KakaoFlag $fixture 'send_ready' $true
    $result.input_empty = Get-KakaoFlag $fixture 'input_empty' $true
    $ownTexts = Get-KakaoField $fixture 'own_texts' @()
    $result.same_text_visible = @($ownTexts | Where-Object {
        $_ -is [string] -and [string]::Equals($_.Replace("`r`n", "`n").Replace("`r", "`n"), $Text, [StringComparison]::Ordinal)
    }).Count -gt 0
    $result.evidence = 'fake_room_check'
}
ConvertTo-Json -InputObject $result -Compress
