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
