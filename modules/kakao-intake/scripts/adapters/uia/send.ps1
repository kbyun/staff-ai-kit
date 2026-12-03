[CmdletBinding()]
param(
    [string]$WorkDir,
    [string]$BatchId,
    [string]$ReservationId,
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][string]$Text,
    [Parameter(Mandatory)][ValidateRange(1, 2147483647)][int]$ExpectMembers
)

. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'notice-common.ps1')

$permit = Use-KakaoSendReservation $WorkDir $ReservationId $BatchId 'uia' $Room $ExpectMembers $Text
if ($null -eq $permit) {
    [ordered]@{ success = $false; evidence = 'send_reservation_rejected' } | ConvertTo-Json -Compress
    return
}
if (-not (Test-KakaoSendText $permit $Text)) {
    [ordered]@{ success = $false; evidence = 'text_rule_rejected' } | ConvertTo-Json -Compress
    return
}


. (Join-Path $PSScriptRoot 'compose.ps1')

function Send-KakaoUiaMessage {
    $expected = $Text.Replace("`r`n", "`n").Replace("`r", "`n")
    $target = Get-KakaoUiaRoom $Room
    if ($target.members -ne $ExpectMembers) {
        return [ordered]@{ success = $false; evidence = 'members_changed' }
    }
    # 같은 문구가 이미 보이면 새 글 하나를 확인할 수 없다.
    if (@(Find-KakaoUiaOwnText $target $expected).Count -ne 0) { return }
    $edit = @(Get-KakaoUiaInput $target)
    if ($edit.Count -ne 1 -or $edit[0].Current.Value -cne '') { return }
    $button = Get-KakaoUiaSendButton $target
    if ($null -eq $button -or
        ($permit.kind -ceq 'notice' -and $null -eq (Get-KakaoUiaSendPattern $button))) { return }
    if (-not (Test-KakaoPermitActive $permit)) { return }
    # 버튼을 확인하는 동안 직원이 입력했을 수 있다. 바로 읽고 빈칸일 때만 쓴다.
    if ($edit[0].Current.Value -cne '') { return }
    $edit[0].SetValue($Text)
    Start-Sleep -Milliseconds 200
    $same = Get-KakaoUiaRoom $Room
    if ($same.handle -ne $target.handle) { return }
    if ($same.members -ne $ExpectMembers) {
        return [ordered]@{ success = $false; evidence = 'members_changed' }
    }
    $currentEdit = @(Get-KakaoUiaInput $same)
    $invoke = Get-KakaoUiaSendPattern (Get-KakaoUiaSendButton $same)
    if ($currentEdit.Count -ne 1 -or $null -eq $invoke -or -not (Test-KakaoPermitActive $permit)) { return }
    $inputText = $currentEdit[0].Current.Value.Replace("`r`n", "`n").Replace("`r", "`n")
    if (-not [string]::Equals($inputText, $expected, [StringComparison]::Ordinal)) { return }
    $invoke.Invoke()
    $checks = 4
    if ($permit.kind -ceq 'notice') { $checks = 12 }
    for ($i = 0; $i -lt $checks; $i++) {
        Start-Sleep -Milliseconds 900
        $after = Get-KakaoUiaRoom $Room
        if ($after.handle -ne $target.handle -or $after.members -ne $ExpectMembers) { return }
        $matches = @(Find-KakaoUiaOwnText $after $expected)
        if ($matches.Count -gt 1) { return }
        if ($matches.Count -eq 1 -and $currentEdit[0].Current.Value -ceq '') {
            return [ordered]@{ success = $true; room = $after.room; members = $after.members; evidence = 'uia_one_new_own_message' }
        }
    }
}

$receipt = $null
try { $receipt = Send-KakaoUiaMessage } catch { }
if ($null -eq $receipt) { $receipt = [ordered]@{ success = $false; evidence = 'send_unconfirmed' } }
$receipt | ConvertTo-Json -Compress
