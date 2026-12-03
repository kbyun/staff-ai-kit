. (Join-Path $PSScriptRoot 'window.ps1')

function Get-KakaoUiaInput {
    param($Target)
    foreach ($element in $Target.elements) {
        if ($element.Current.ControlType -ne [Windows.Automation.ControlType]::Edit) { continue }
        $value = Get-KakaoUiaValuePattern $element
        if ($null -ne $value -and -not $value.Current.IsReadOnly) { $value }
    }
}

function Test-KakaoUiaOwnText {
    param($Row, [string]$Text, [switch]$AllowPrefix, [int]$MinPrefix = 1)
    if ($Row.message_type -cne 'self') { return $false }
    $body = $Row.text.Replace("`r`n", "`n").Replace("`r", "`n")
    if ([string]::Equals($body, $Text, [StringComparison]::Ordinal)) { return $true }
    return ($AllowPrefix -and (Get-KakaoField $Row 'full_view' $false) -eq $true -and
        $body.Length -ge $MinPrefix -and $body.Length -lt $Text.Length -and
        $Text.StartsWith($body, [StringComparison]::Ordinal))
}

function Find-KakaoUiaOwnText {
    param($Target, [string]$Text, [switch]$AllowPrefix)
    Get-KakaoUiaRows $Target -IncludeFoldedSelf:$AllowPrefix | Where-Object { Test-KakaoUiaOwnText $_ $Text -AllowPrefix:$AllowPrefix }
}

function Test-KakaoUiaOneNewOwnRow {
    param([object[]]$Before, [object[]]$After)
    if ($After.Count -eq 0) { return $false }
    # 목록의 앞쪽 글은 화면 밖으로 밀릴 수 있다. 나머지는 같은 순서로 남고,
    # 끝에 새 글 하나만 붙어야 한다. 전부 사라져 비교할 수 없으면 확정하지 않는다.
    $oldCount = $After.Count - 1
    if ($oldCount -gt $Before.Count) { return $false }
    if ($oldCount -eq 0) { return $Before.Count -eq 0 }
    for ($i = 0; $i -lt $oldCount; $i++) {
        $old = Get-KakaoField $Before[($Before.Count - $oldCount + $i)] 'raw_id'
        $new = Get-KakaoField $After[$i] 'raw_id'
        if ($old -isnot [string] -or $old -cnotmatch '\A[a-f0-9]{64}\z' -or -not [string]::Equals($old, $new, [StringComparison]::Ordinal)) { return $false }
    }
    return $true
}

function Get-KakaoUiaSendButton {
    param($Target)
    $buttons = @($Target.elements | Where-Object {
        $_.Current.ControlType -eq [Windows.Automation.ControlType]::Button -and [string]::Equals($_.Current.Name, '전송', [StringComparison]::Ordinal)
    })
    if ($buttons.Count -eq 1) { return $buttons[0] }
}

function Get-KakaoUiaSendPattern {
    param($Button)
    if ($null -eq $Button -or -not $Button.Current.IsEnabled) { return }
    try { return $Button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern) }
    catch { return }
}
