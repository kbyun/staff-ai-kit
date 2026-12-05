. (Join-Path $PSScriptRoot 'parser.ps1')

function Get-KakaoUiaRoom {
    param([string]$Room)
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw '화면 읽기는 윈도우에서만 됩니다. 내보낸 대화 파일을 사용할 수 있습니다.'
    }
    if (-not ('StaffKakaoWindows' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class StaffKakaoWindows
{
    private delegate bool WindowCallback(IntPtr window, IntPtr data);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(WindowCallback callback, IntPtr data);
    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr window, StringBuilder title, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowTextLength(IntPtr window);

    public static IntPtr[] FindRooms(int[] processIds, string title)
    {
        var processSet = new HashSet<int>(processIds);
        var matches = new List<IntPtr>();
        EnumWindows(delegate(IntPtr window, IntPtr data)
        {
            uint process;
            GetWindowThreadProcessId(window, out process);
            if (processSet.Contains((int)process) && IsWindowVisible(window))
            {
                var actual = new StringBuilder(GetWindowTextLength(window) + 1);
                GetWindowText(window, actual, actual.Capacity);
                if (String.Equals(actual.ToString(), title, StringComparison.Ordinal))
                    matches.Add(window);
            }
            return true;
        }, IntPtr.Zero);
        return matches.ToArray();
    }
}
'@
    }
    if (-not ('Windows.Automation.AutomationElement' -as [type])) {
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
    }
    $session = (Get-Process -Id $PID).SessionId
    $ids = @(Get-Process KakaoTalkUI -ErrorAction SilentlyContinue |
        Where-Object { $_.SessionId -eq $session } | ForEach-Object { $_.Id })
    $windows = [StaffKakaoWindows]::FindRooms([int[]]$ids, $Room)
    if ($windows.Count -ne 1) {
        if ($windows.Count -eq 0) {
            $windowError = [InvalidOperationException]::new('카카오톡에 로그인하고 등록한 방 창을 열어 두세요.')
            $windowError.Data['KakaoEvidence'] = 'uia_window_missing'
        } else {
            $windowError = [InvalidOperationException]::new('이름이 같은 방 창이 여러 개입니다. 등록한 방 한 개만 열어 두세요.')
            $windowError.Data['KakaoEvidence'] = 'uia_window_duplicate'
        }
        throw $windowError
    }

    $root = [Windows.Automation.AutomationElement]::FromHandle($windows[0])
    $all = $root.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)
    $memberButtons = @($all | Where-Object {
        $_.Current.ControlType -eq [Windows.Automation.ControlType]::Button -and
        $_.Current.Name.StartsWith('참여자', [StringComparison]::Ordinal)
    })
    $members = 0
    if ($memberButtons.Count -eq 1) {
        $label = $memberButtons[0].Current.Name
        $count = [regex]::Match($label, '^참여자\s*([0-9]+)\s*명\s*정보\s*$')
        if ($count.Success) { $null = [int]::TryParse($count.Groups[1].Value, [ref]$members) }
    }
    if ($members -lt 1) { throw '카카오톡 방의 참여자 수를 확인할 수 없습니다.' }
    [pscustomobject]@{ room = $Room; members = $members; handle = $windows[0]; elements = $all }
}

function Get-KakaoUiaValuePattern {
    param($Element)
    $pattern = $null
    if ($Element.TryGetCurrentPattern([Windows.Automation.ValuePattern]::Pattern, [ref]$pattern)) { return $pattern }
}

function Get-KakaoUiaItems {
    param($Target)
    $contents = @($Target.elements | Where-Object {
        $_.Current.ClassName.StartsWith('ChatViewContent_', [StringComparison]::Ordinal)
    })
    if ($contents.Count -ne 1) { throw '카카오톡 대화 영역을 확인할 수 없습니다. 카카오톡 버전을 확인해 주세요.' }
    $walker = [Windows.Automation.TreeWalker]::RawViewWalker
    $child = $walker.GetFirstChild($contents[0])
    while ($null -ne $child) {
        $current = $child.Current
        $message = [string]::Equals($current.ClassName, 'CommonChatItemDelegate', [StringComparison]::Ordinal)
        if ($message -or $current.ControlType -eq [Windows.Automation.ControlType]::Edit -or $current.Name) {
            $value = $null
            $fullView = $false
            if ($message) {
                $itemChildren = $child.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)
                # 반드시 이 글의 하위 요소에 있는 전체보기만 인정한다.
                $fullView = @($itemChildren | Where-Object {
                    [Array]::IndexOf(@('전체보기','전체 보기'), $_.Current.Name) -ge 0 -and
                    $_.GetCurrentPropertyValue([Windows.Automation.AutomationElement]::IsInvokePatternAvailableProperty) -eq $true
                }).Count -eq 1
                $values = @(foreach ($itemChild in $itemChildren) {
                    if ($itemChild.Current.ControlType -ne [Windows.Automation.ControlType]::Edit) { continue }
                    $pattern = Get-KakaoUiaValuePattern $itemChild
                    if ($null -ne $pattern -and $pattern.Current.IsReadOnly -and $pattern.Current.Value) {
                        $pattern.Current.Value
                    }
                })
                if ($values.Count -eq 1) { $value = $values[0] }
            }
            $ungrouped = $false
            if (-not $message -and $current.ControlType -eq [Windows.Automation.ControlType]::Edit) {
                $pattern = Get-KakaoUiaValuePattern $child
                if ($null -ne $pattern -and $pattern.Current.IsReadOnly) {
                    $value = $pattern.Current.Value
                    $ungrouped = $true
                }
            }
            [pscustomobject]@{ name = $current.Name; value = $value; is_message = ($message -or $ungrouped); full_view = $fullView; ungrouped = $ungrouped }
        }
        $child = $walker.GetNextSibling($child)
    }
}

function Get-KakaoUiaRows {
    param($Target, [switch]$IncludeFoldedSelf)
    $items = @(Get-KakaoUiaItems $Target)
    $rows = @(ConvertFrom-KakaoUiaItems -Room $Target.room -Items $items -IncludeFoldedSelf:$IncludeFoldedSelf)
    if (@($items | Where-Object { $_.is_message }).Count -gt 0 -and $rows.Count -eq 0) {
        throw '카카오톡 화면에서 글 형식을 확인할 수 없습니다. 카카오톡 버전을 확인해 주세요.'
    }
    return $rows
}
