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
    $isNotice = $permit.kind -ceq 'notice'
    $invoked = $false
    $inserted = $false
    $insertedValue = $null
    $target = $null
    $receipt = [ordered]@{ success = $false; not_sent = $true; evidence = 'send_preinvoke_failed'; input_cleared = $null }
    try {
        $target = Get-KakaoUiaRoom $Room
        if ($target.members -ne $ExpectMembers) { $receipt.evidence = 'members_changed'; return $receipt }
        if (@(Find-KakaoUiaOwnText $target $expected -AllowPrefix:$isNotice).Count -ne 0) {
            $receipt.evidence = 'same_text_visible'; return $receipt
        }
        $edit = @(Get-KakaoUiaInput $target)
        if ($edit.Count -ne 1) { return $receipt }
        if (-not [StringComparer]::Ordinal.Equals($edit[0].Current.Value, '')) {
            $receipt.evidence = 'input_not_empty'; return $receipt
        }
        # 직원이 답장이나 수정 중이면 그 글로 나가지 않게 멈춘다.
        $mode = Get-KakaoUiaComposeMode $target
        if ($null -ne $mode) { $receipt.evidence = 'compose_mode_active'; $receipt.compose_mode = $mode; return $receipt }
        # 활성은 입력한 뒤 검사한다. 지금은 유일한 전송 버튼만 확인한다.
        $button = Get-KakaoUiaSendButton $target
        if ($null -eq $button) { $receipt.evidence = 'send_button_not_ready'; return $receipt }
        if (-not (Test-KakaoPermitActive $permit)) { return $receipt }
        if ($isNotice) {
            $reason = Get-KakaoNoticePreinvokeBlock $permit
            if ($reason) { $receipt.evidence = $reason; return $receipt }
        }
        if (-not [StringComparer]::Ordinal.Equals($edit[0].Current.Value, '')) {
            $receipt.evidence = 'input_not_empty'; return $receipt
        }
        $inserted = $true
        $edit[0].SetValue($Text)
        # SetValue가 바꾼 실제 값을 기억한다. 이후 다른 글이 되면 지우지 않는다.
        $insertedValue = $edit[0].Current.Value
        Start-Sleep -Milliseconds 200
        $same = Get-KakaoUiaRoom $Room
        if ($same.handle -ne $target.handle) { return $receipt }
        if ($same.members -ne $ExpectMembers) { $receipt.evidence = 'members_changed'; return $receipt }
        $beforeOwn = @()
        if ($isNotice) {
            $beforeOwn = @(Get-KakaoUiaRows $same -IncludeFoldedSelf | Where-Object message_type -CEQ 'self')
            if (@($beforeOwn | Where-Object { Test-KakaoUiaOwnText $_ $expected -AllowPrefix }).Count) {
                $receipt.evidence = 'same_text_visible'; return $receipt
            }
            $same = Get-KakaoUiaRoom $Room
            if ($same.handle -ne $target.handle) { return $receipt }
            if ($same.members -ne $ExpectMembers) { $receipt.evidence = 'members_changed'; return $receipt }
        }
        $currentEdit = @(Get-KakaoUiaInput $same)
        if ($currentEdit.Count -ne 1) { return $receipt }
        $inputText = $currentEdit[0].Current.Value.Replace("`r`n", "`n").Replace("`r", "`n")
        if (-not [string]::Equals($inputText, $expected, [StringComparison]::Ordinal)) {
            $receipt.evidence = 'input_value_mismatch'; return $receipt
        }
        $button = Get-KakaoUiaSendButton $same
        if ($null -eq $button) { $receipt.evidence = 'send_button_not_ready'; return $receipt }
        if (-not $button.Current.IsEnabled) { $receipt.evidence = 'send_button_disabled'; return $receipt }
        $invoke = Get-KakaoUiaSendPattern $button
        if ($null -eq $invoke) { $receipt.evidence = 'send_button_not_ready'; return $receipt }
        if (-not (Test-KakaoPermitActive $permit)) { return $receipt }
        if ($isNotice) {
            $reason = Get-KakaoNoticePreinvokeBlock $permit
            if ($reason) { $receipt.evidence = $reason; return $receipt }
            # 파일·정책 검사 동안 창이나 인원이 바뀔 수 있다. 방을 새로 찾고 그 창의 버튼만 쓴다.
            $same = Get-KakaoUiaRoom $Room
            if ($same.handle -ne $target.handle -or -not [string]::Equals($same.room, $Room, [StringComparison]::Ordinal)) { return $receipt }
            if ($same.members -ne $ExpectMembers) {
                $receipt.evidence = 'members_changed'
                $receipt.room = $same.room
                $receipt.members = $same.members
                return $receipt
            }
            $currentEdit = @(Get-KakaoUiaInput $same)
            if ($currentEdit.Count -ne 1) { return $receipt }
            $button = Get-KakaoUiaSendButton $same
            if ($null -eq $button) { $receipt.evidence = 'send_button_not_ready'; return $receipt }
            if (-not $button.Current.IsEnabled) { $receipt.evidence = 'send_button_disabled'; return $receipt }
            $invoke = Get-KakaoUiaSendPattern $button
            if ($null -eq $invoke) { $receipt.evidence = 'send_button_not_ready'; return $receipt }
        }
        # 바로 앞에서 입력과 활성, 답장·수정 띠를 다시 읽고, Invoke 호출부터는 발신 미확인으로 둔다.
        $mode = Get-KakaoUiaComposeMode $same
        if ($null -ne $mode) { $receipt.evidence = 'compose_mode_active'; $receipt.compose_mode = $mode; return $receipt }
        $inputText = $currentEdit[0].Current.Value.Replace("`r`n", "`n").Replace("`r", "`n")
        if (-not [string]::Equals($inputText, $expected, [StringComparison]::Ordinal)) {
            $receipt.evidence = 'input_value_mismatch'; return $receipt
        }
        if (-not $button.Current.IsEnabled) { $receipt.evidence = 'send_button_disabled'; return $receipt }
        if ($isNotice -and -not (Test-KakaoPermitActive $permit)) { return $receipt }
        $invoked = $true
        $receipt.not_sent = $false
        $receipt.evidence = 'send_unconfirmed'
        $invoke.Invoke()
        $checks = 4
        if ($isNotice) { $checks = 12 }
        for ($i = 0; $i -lt $checks; $i++) {
            Start-Sleep -Milliseconds 900
            $after = Get-KakaoUiaRoom $Room
            if ($after.handle -ne $target.handle -or $after.members -ne $ExpectMembers) { return $receipt }
            if (-not $isNotice) {
                $matches = @(Find-KakaoUiaOwnText $after $expected)
                if ($matches.Count -gt 1) { return $receipt }
                if ($matches.Count -eq 1 -and [StringComparer]::Ordinal.Equals($currentEdit[0].Current.Value, '')) {
                    return [ordered]@{ success = $true; room = $after.room; members = $after.members; evidence = 'uia_one_new_own_message' }
                }
            } else {
                $afterOwn = @(Get-KakaoUiaRows $after -IncludeFoldedSelf | Where-Object message_type -CEQ 'self')
                $visible = @($afterOwn | Where-Object { Test-KakaoUiaOwnText $_ $expected -AllowPrefix })
                if ($visible.Count -gt 1) { return $receipt }
                $afterEdit = @(Get-KakaoUiaInput $after)
                if ($visible.Count -eq 1 -and $afterEdit.Count -eq 1 -and
                    [StringComparer]::Ordinal.Equals($afterEdit[0].Current.Value, '') -and
                    (Get-KakaoField $visible[0] 'full_view' $false) -ne $true -and
                    (Test-KakaoUiaOwnText $visible[0] $expected)) {
                    return [ordered]@{ success = $true; room = $after.room; members = $after.members; evidence = 'uia_one_new_own_message' }
                }
                if ($visible.Count -eq 1 -and
                    (Test-KakaoUiaOneNewOwnRow $beforeOwn $afterOwn) -and
                    (Test-KakaoUiaOwnText $afterOwn[-1] $expected -AllowPrefix -MinPrefix 400) -and
                    (Get-KakaoField $afterOwn[-1] 'full_view' $false) -eq $true) {
                    $observed = $afterOwn[-1].text.Replace("`r`n", "`n").Replace("`r", "`n")
                    if ($observed.Length -lt $expected.Length -and $afterEdit.Count -eq 1 -and
                        [StringComparer]::Ordinal.Equals($afterEdit[0].Current.Value, '')) {
                        return [ordered]@{
                            success = $true; room = $after.room; members = $after.members; evidence = 'uia_one_new_own_message_prefix'
                            confirm = 'prefix'; observed_chars = $observed.Length
                        }
                    }
                }
            }
        }
    } catch {
        # Invoke内の例外も実際に送られた可能性がある。自動再送しない。
    } finally {
        if ($inserted -and -not $invoked) {
            $receipt.input_cleared = $false
            try {
                $cleanup = Get-KakaoUiaRoom $Room
                if ($cleanup.handle -eq $target.handle -and $cleanup.members -eq $ExpectMembers) {
                    $cleanupEdit = @(Get-KakaoUiaInput $cleanup)
                    if ($cleanupEdit.Count -eq 1) {
                        $current = $cleanupEdit[0].Current.Value
                        if ([StringComparer]::Ordinal.Equals($current, '')) { $receipt.input_cleared = $true }
                        elseif ($null -ne $insertedValue -and [string]::Equals($current, $insertedValue, [StringComparison]::Ordinal) -and
                            [string]::Equals($edit[0].Current.Value, $current, [StringComparison]::Ordinal)) {
                            $edit[0].SetValue('')
                            $receipt.input_cleared = [StringComparer]::Ordinal.Equals($cleanupEdit[0].Current.Value, '')
                        }
                    }
                }
            } catch { }
        }
    }
    return $receipt
}

$receipt = $null
try { $receipt = Send-KakaoUiaMessage } catch { }
if ($null -eq $receipt) { $receipt = [ordered]@{ success = $false; evidence = 'send_unconfirmed' } }
$receipt | ConvertTo-Json -Compress
