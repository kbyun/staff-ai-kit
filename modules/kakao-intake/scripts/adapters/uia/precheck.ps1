[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][int]$ExpectMembers,
    [Parameter(Mandatory)][string]$Text
)

$ErrorActionPreference = 'Stop'
# 자식 스크립트에서는 부모의 $script: 변수에 의존하지 않는다.
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')
. (Join-Path $PSScriptRoot 'compose.ps1')
$result = [ordered]@{
    success = $false; room = $null; members = $null
    input_empty = $null; same_text_visible = $null; send_ready = $null; send_enabled = $null; compose_mode = $null; evidence = 'uia_room_unverified'
}
try {
    $target = Get-KakaoUiaRoom $Room
    $result.room = $target.room
    $result.members = $target.members
    if ($target.members -eq $ExpectMembers) {
        $edits = @(Get-KakaoUiaInput $target)
        if ($edits.Count -ne 1) { throw '카카오톡 입력칸을 확인할 수 없습니다.' }
        $result.input_empty = [StringComparer]::Ordinal.Equals($edits[0].Current.Value, '')
        $expected = $Text.Replace("`r`n", "`n").Replace("`r", "`n")
        $result.same_text_visible = @(Find-KakaoUiaOwnText $target $expected -AllowPrefix).Count -gt 0
        # 빈 입력칸에서는 버튼이 비활성이다. 점검은 유일한 버튼의 존재만 본다.
        $button = Get-KakaoUiaSendButton $target
        $result.send_ready = $null -ne $button
        # 입력칸 위 답장·수정 띠(reply, edit, unknown). 없으면 null이다.
        $result.compose_mode = Get-KakaoUiaComposeMode $target
        if ($null -ne $button) { $result.send_enabled = $button.Current.IsEnabled }
    }
    $result.evidence = 'uia_exact_title_and_members'
    $result.success = $true
} catch {
    $code = $_.Exception.Data['KakaoEvidence']
    if ($code -cin @('uia_window_missing', 'uia_window_duplicate')) { $result.evidence = $code }
}
ConvertTo-Json -InputObject $result -Compress
