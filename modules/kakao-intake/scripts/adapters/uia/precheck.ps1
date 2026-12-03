[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][int]$ExpectMembers,
    [Parameter(Mandatory)][string]$Text
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'window.ps1')
. (Join-Path $PSScriptRoot 'compose.ps1')
$result = [ordered]@{
    success = $false; room = $null; members = $null
    input_empty = $null; same_text_visible = $null; evidence = 'uia_room_unverified'
}
try {
    $target = Get-KakaoUiaRoom $Room
    $result.room = $target.room
    $result.members = $target.members
    if ($target.members -eq $ExpectMembers) {
        $edits = @(Get-KakaoUiaInput $target)
        if ($edits.Count -ne 1) { throw '카카오톡 입력칸을 확인할 수 없습니다.' }
        $result.input_empty = $edits[0].Current.Value -ceq ''
        $result.same_text_visible = @(Find-KakaoUiaOwnText $target $Text).Count -gt 0
    }
    $result.evidence = 'uia_exact_title_and_members'
    $result.success = $true
} catch {
    $code = $_.Exception.Data['KakaoEvidence']
    if ($code -cin @('uia_window_missing', 'uia_window_duplicate')) { $result.evidence = $code }
}
ConvertTo-Json -InputObject $result -Compress
