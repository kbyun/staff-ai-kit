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


. (Join-Path $PSScriptRoot 'window.ps1')
. (Join-Path $PSScriptRoot 'compose.ps1')

function Send-KakaoUiaMessage {
    $expected = $Text.Replace("`r`n", "`n").Replace("`r", "`n")
    $target = Get-KakaoUiaRoom $Room
    if ($target.members -ne $ExpectMembers) { return }
    # 같은 문구가 이미 보이면 새 글 하나를 확인할 수 없다.
    if (@(Find-KakaoUiaOwnText $target $expected).Count -ne 0) { return }
    $edit = @(Get-KakaoUiaInput $target)
    $send = @($target.elements | Where-Object {
        $_.Current.ControlType -eq [Windows.Automation.ControlType]::Button -and $_.Current.Name -ceq '전송'
    })
    if ($edit.Count -ne 1 -or $send.Count -ne 1 -or $edit[0].Current.Value -cne '') { return }
    $edit[0].SetValue($Text)
    Start-Sleep -Milliseconds 200
    $same = Get-KakaoUiaRoom $Room
    $inputText = $edit[0].Current.Value.Replace("`r`n", "`n").Replace("`r", "`n")
    if ($same.handle -ne $target.handle -or $same.members -ne $ExpectMembers -or
        -not [string]::Equals($inputText, $expected, [StringComparison]::Ordinal)) { return }
    $send[0].GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
    $checks = 4
    if ($permit.kind -ceq 'notice') { $checks = 12 }
    for ($i = 0; $i -lt $checks; $i++) {
        Start-Sleep -Milliseconds 900
        $after = Get-KakaoUiaRoom $Room
        if ($after.handle -ne $target.handle -or $after.members -ne $ExpectMembers) { return }
        $matches = @(Find-KakaoUiaOwnText $after $expected)
        if ($matches.Count -gt 1) { return }
        if ($matches.Count -eq 1 -and $edit[0].Current.Value -ceq '') {
            return [ordered]@{ success = $true; room = $after.room; members = $after.members; evidence = 'uia_one_new_own_message' }
        }
    }
}

$receipt = $null
try { $receipt = Send-KakaoUiaMessage } catch { }
if ($null -eq $receipt) { $receipt = [ordered]@{ success = $false; evidence = 'send_unconfirmed' } }
$receipt | ConvertTo-Json -Compress
