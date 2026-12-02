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

if (-not (Use-KakaoSendReservation $WorkDir $ReservationId $BatchId 'uia' $Room $ExpectMembers $Text)) {
    [ordered]@{ success = $false; evidence = 'send_reservation_rejected' } | ConvertTo-Json -Compress
    return
}

. (Join-Path $PSScriptRoot 'window.ps1')

function Send-KakaoUiaMessage {
    $expected = $Text.Replace("`r`n", "`n").Replace("`r", "`n")
    if (-not $expected.StartsWith("[AI가 답변드립니다]`n", [StringComparison]::Ordinal)) { return }
    $target = Get-KakaoUiaRoom $Room
    if ($target.members -ne $ExpectMembers) { return }
    $prior = @(Get-KakaoUiaRows $target | Where-Object { $_.message_type -ceq 'self' -and [string]::Equals($_.text, $expected, [StringComparison]::Ordinal) })
    # 같은 문구가 이미 보이면 새 글 하나를 확인할 수 없다.
    if ($prior.Count -ne 0) { return }

    $edit = @(foreach ($element in $target.elements) {
        if ($element.Current.ControlType -ne [Windows.Automation.ControlType]::Edit) { continue }
        $value = Get-KakaoUiaValuePattern $element
        if ($null -ne $value -and -not $value.Current.IsReadOnly) { $value }
    })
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
    for ($i = 0; $i -lt 4; $i++) {
        Start-Sleep -Milliseconds 900
        $after = Get-KakaoUiaRoom $Room
        if ($after.handle -ne $target.handle -or $after.members -ne $ExpectMembers) { return }
        $matches = @(Get-KakaoUiaRows $after | Where-Object { $_.message_type -ceq 'self' -and [string]::Equals($_.text, $expected, [StringComparison]::Ordinal) })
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
