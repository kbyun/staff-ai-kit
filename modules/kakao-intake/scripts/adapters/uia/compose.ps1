. (Join-Path $PSScriptRoot 'window.ps1')

function Get-KakaoUiaInput {
    param($Target)
    foreach ($element in $Target.elements) {
        if ($element.Current.ControlType -ne [Windows.Automation.ControlType]::Edit) { continue }
        $value = Get-KakaoUiaValuePattern $element
        if ($null -ne $value -and -not $value.Current.IsReadOnly) { $value }
    }
}

# 직원이 답장이나 수정을 하던 중이면 보내지 않는다. 26.10 실측: 답장 중에는 입력칸 위에 「나에게 답장」 띠와 원문 칸,
# 「… 답장 취소」 버튼이 생기고 입력칸 안내가 「답장 메시지 입력」으로 바뀐다. 수정 중에는 「메시지 수정」 띠와
# 「메시지 수정 취소」 버튼이 생긴다. 대화 아래쪽(ChatViewFooter) 안에서 입력칸과 그 안내 「메시지 입력」 말고
# 다른 글자나 읽기 전용 칸이 보여도 확인하지 못한 띠로 보고 멈춘다. 결과는 띠의 종류(reply, edit, unknown)다.
function Get-KakaoUiaComposeMode {
    param($Target)
    $mode = $null
    # Get-KakaoField는 배열을 통째로 돌려주므로 변수에 담은 뒤 하나씩 본다.
    $elements = Get-KakaoField $Target 'elements' @()
    foreach ($element in @($elements)) {
        $current = Get-KakaoField $element 'Current'
        $name = [string](Get-KakaoField $current 'Name' '')
        $class = [string](Get-KakaoField $current 'ClassName' '')
        if ($name.EndsWith('답장 취소', [StringComparison]::Ordinal)) { return 'reply' }
        if ([string]::Equals($name, '메시지 수정 취소', [StringComparison]::Ordinal)) { return 'edit' }
        if (-not $class.StartsWith('ChatViewFooter', [StringComparison]::Ordinal)) { continue }
        foreach ($part in @($element.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition))) {
            $detail = $part.Current
            $text = [string]$detail.Name
            if ($detail.ControlType -eq [Windows.Automation.ControlType]::Text) {
                if (-not $text -or [string]::Equals($text, '메시지 입력', [StringComparison]::Ordinal)) { continue }
                if ($text.EndsWith('에게 답장', [StringComparison]::Ordinal) -or [string]::Equals($text, '답장 메시지 입력', [StringComparison]::Ordinal)) { return 'reply' }
                if ([string]::Equals($text, '메시지 수정', [StringComparison]::Ordinal)) { return 'edit' }
                $mode = 'unknown'
            } elseif ($detail.ControlType -eq [Windows.Automation.ControlType]::Edit) {
                $value = Get-KakaoUiaValuePattern $part
                if ($null -eq $value -or $value.Current.IsReadOnly) { $mode = 'unknown' }
            }
        }
    }
    return $mode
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
