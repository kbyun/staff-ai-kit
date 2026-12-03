. (Join-Path $PSScriptRoot 'window.ps1')

function Get-KakaoUiaInput {
    param($Target)
    foreach ($element in $Target.elements) {
        if ($element.Current.ControlType -ne [Windows.Automation.ControlType]::Edit) { continue }
        $value = Get-KakaoUiaValuePattern $element
        if ($null -ne $value -and -not $value.Current.IsReadOnly) { $value }
    }
}

function Find-KakaoUiaOwnText {
    param($Target, [string]$Text)
    Get-KakaoUiaRows $Target | Where-Object {
        $_.message_type -ceq 'self' -and
            [string]::Equals($_.text.Replace("`r`n", "`n").Replace("`r", "`n"), $Text, [StringComparison]::Ordinal)
    }
}

function Get-KakaoUiaSendButton {
    param($Target)
    $buttons = @($Target.elements | Where-Object {
        $_.Current.ControlType -eq [Windows.Automation.ControlType]::Button -and $_.Current.Name -ceq '전송'
    })
    if ($buttons.Count -eq 1) { return $buttons[0] }
}

function Get-KakaoUiaSendPattern {
    param($Button)
    if ($null -eq $Button -or -not $Button.Current.IsEnabled) { return }
    try { return $Button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern) }
    catch { return }
}
