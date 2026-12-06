. (Join-Path $PSScriptRoot 'parser.ps1')

# 배율을 읽지 못해도 수집은 계속한다. null은 모름이다.
function Get-KakaoUiaScreenScale {
    param([IntPtr]$Handle)
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) { return $null }
    try {
        if (-not ('StaffKakaoDpi' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class StaffKakaoDpi
{
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern IntPtr MonitorFromWindow(IntPtr window, uint flags);
    [DllImport("shcore.dll")] private static extern int GetDpiForMonitor(IntPtr monitor, int type, out uint x, out uint y);
    public static double Read(IntPtr window)
    {
        try { uint dpi = GetDpiForWindow(window); if (dpi > 0) return dpi / 96.0; } catch { }
        try {
            IntPtr monitor = MonitorFromWindow(window, 2);
            uint x, y;
            if (monitor != IntPtr.Zero && GetDpiForMonitor(monitor, 0, out x, out y) == 0 && x > 0)
                return x / 96.0;
        } catch { }
        return 0;
    }
}
'@
        }
        $scale = [StaffKakaoDpi]::Read($Handle)
        if ($scale -gt 0) { return $scale }
    } catch { }
    return $null
}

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
    [pscustomobject]@{ room = $Room; members = $members; handle = $windows[0]; screen_scale = (Get-KakaoUiaScreenScale $windows[0]); elements = $all }
}

function Get-KakaoUiaValuePattern {
    param($Element)
    $pattern = $null
    if ($Element.TryGetCurrentPattern([Windows.Automation.ValuePattern]::Pattern, [ref]$pattern)) { return $pattern }
}

function Get-KakaoUiaRect {
    param($Element)
    # 비었거나 크기가 없는 좌표는 쓰지 않는다. 최소화한 창에서도 좌표가 읽힌 실측이 있다.
    try {
        $rect = $Element.Current.BoundingRectangle
        if ($null -eq $rect -or $rect.IsEmpty -or $rect.Width -le 0 -or $rect.Height -le 0) { return }
        $values = @([double]$rect.X, [double]$rect.Y, [double]$rect.Width, [double]$rect.Height)
        foreach ($number in $values) { if ([double]::IsNaN($number) -or [double]::IsInfinity($number)) { return } }
        return [pscustomobject]@{ left = $values[0]; top = $values[1]; right = $values[0] + $values[2]; bottom = $values[1] + $values[3] }
    } catch { return }
}

function Get-KakaoUiaTop {
    param($Element)
    $rect = Get-KakaoUiaRect $Element
    if ($null -ne $rect) { return $rect.top }
}

function Test-KakaoUiaListed {
    param([object[]]$List, $Element)
    # 같은 요소인지는 UIA의 비교(Equals)로 본다. 같은 개체를 다시 받은 경우도 인정한다.
    foreach ($entry in $List) { if ([object]::ReferenceEquals($entry, $Element) -or $entry.Equals($Element)) { return $true } }
    return $false
}

# 글 요소나 화면 밖 조각의 하위 요소에서 본문, 덧붙은 표시, 내용 묶음을 모은다.
function Get-KakaoUiaContentInfo {
    param([object[]]$Parts)
    $all = [Windows.Automation.TreeScope]::Descendants
    $any = [Windows.Automation.Condition]::TrueCondition
    $scrap = @()
    $universal = @()
    foreach ($part in $Parts) {
        $class = [string]$part.Current.ClassName
        if ($class.StartsWith('UniversalScrapContainer', [StringComparison]::Ordinal)) { $scrap += @($part.FindAll($all, $any)) }
        elseif ($class.StartsWith('ChatLogContentUniversal_', [StringComparison]::Ordinal)) { $universal += @($part) + @($part.FindAll($all, $any)) }
    }
    $info = [ordered]@{
        bodies = @(); link_cards = @(); edited_mark = $false; deleted_mark = $false; file_content = $false; file_texts = @()
        images = $false; universal = ($universal.Count -gt 0); poll = $false; universal_title = $null
        reply_header = $false; reply_to = $null; reply_original = $null; board_notice = $false; date_text = $null
    }
    $areas = @()
    $replyTo = @()
    $previousText = $null
    foreach ($part in $Parts) {
        $detail = $part.Current
        $class = [string]$detail.ClassName
        if ($detail.ControlType -eq [Windows.Automation.ControlType]::Edit) {
            # 본문은 TalkObjectText 입력 요소에서만 읽는다. TextArea는 링크 카드, 투표, 답장 원문의 칸이다.
            $isBody = $class.StartsWith('TalkObjectText_', [StringComparison]::Ordinal)
            $isArea = $class.StartsWith('TextArea_', [StringComparison]::Ordinal)
            if ($isBody -or $isArea) {
                $pattern = Get-KakaoUiaValuePattern $part
                if ($null -ne $pattern -and $pattern.Current.IsReadOnly) {
                    $value = [string]$pattern.Current.Value
                    if ($isBody) { $info.bodies += $value }
                    elseif (Test-KakaoUiaListed $universal $part) { if ($null -eq $info.universal_title -and $value) { $info.universal_title = $value } }
                    elseif (Test-KakaoUiaListed $scrap $part) { if ($value) { $info.link_cards += $value } }
                    elseif ($value) { $areas += $value }
                }
            }
        } elseif ($detail.ControlType -eq [Windows.Automation.ControlType]::Text) {
            $name = [string]$detail.Name
            if ([string]::Equals($name, '수정됨', [StringComparison]::Ordinal)) { $info.edited_mark = $true }
            if ([string]::Equals($name, '메시지가 삭제되었습니다.', [StringComparison]::Ordinal)) { $info.deleted_mark = $true }
            if ([string]::Equals($name, '투표하러 가기', [StringComparison]::Ordinal) -and (Test-KakaoUiaListed $universal $part)) { $info.poll = $true }
            # 답장 글의 위쪽 띠: 「나」와 「에게 답장」이 따로 있거나 한 문구로 붙어 있다.
            if ([string]::Equals($name, '에게 답장', [StringComparison]::Ordinal)) {
                $info.reply_header = $true
                $replyTo += [string]$previousText
            } elseif ($name.Length -gt 5 -and $name.EndsWith('에게 답장', [StringComparison]::Ordinal)) {
                $info.reply_header = $true
                $replyTo += $name.Substring(0, $name.Length - 5)
            }
            if ($name -cmatch '\A[0-9]{4}년\s*[0-9]{1,2}월\s*[0-9]{1,2}일\s+[월화수목금토일]요일\z') { $info.date_text = $name }
            if ($name) { $previousText = $name }
        }
        if ($class.StartsWith('ChatLogContentFile_', [StringComparison]::Ordinal)) {
            # 파일 이름은 보낸 사람과의 경계를 확인하는 데만 쓰고 결과에 남기지 않는다.
            $info.file_content = $true
            foreach ($inner in $part.FindAll($all, $any)) {
                if ($inner.Current.ControlType -eq [Windows.Automation.ControlType]::Text -and $inner.Current.Name) { $info.file_texts += [string]$inner.Current.Name }
            }
        }
        if ($class.StartsWith('ChatLogContentImages_', [StringComparison]::Ordinal)) { $info.images = $true }
        if ($class.StartsWith('TalkBoardNotice_', [StringComparison]::Ordinal)) { $info.board_notice = $true }
    }
    if ($info.reply_header) {
        # 받는 사람과 원문이 하나로 정해질 때만 쓴다. 원문은 이름과 맞춰 보는 데만 쓰고 저장하지 않는다.
        if ($replyTo.Count -eq 1 -and $replyTo[0]) { $info.reply_to = $replyTo[0] }
        if ($areas.Count -eq 1) { $info.reply_original = $areas[0] }
    } else {
        $info.link_cards += $areas
    }
    return [pscustomobject]$info
}

# 대화 영역 바로 아래에 흩어진 조각 하나의 종류. 화면 밖으로 밀린 글은 글 요소 없이 이렇게 남는다.
function Get-KakaoUiaPieceKind {
    param($Element)
    $current = $Element.Current
    $class = [string]$current.ClassName
    $name = [string]$current.Name
    if ($current.ControlType -eq [Windows.Automation.ControlType]::Edit) {
        $pattern = Get-KakaoUiaValuePattern $Element
        # 편집할 수 있는 입력칸은 글이 아니다.
        if ($null -eq $pattern -or -not $pattern.Current.IsReadOnly) { return }
        if ($class.StartsWith('TalkObjectText_', [StringComparison]::Ordinal)) { return 'body' }
        return 'unknown'
    }
    foreach ($pair in @(
        @('ChatLogContentFile_', 'file'), @('ChatLogContentImages_', 'images'), @('ChatLogContentUniversal_', 'universal'),
        @('UniversalScrapContainer', 'scrap'), @('Control_', 'control'), @('TalkProfile_', 'profile'))) {
        if ($class.StartsWith($pair[0], [StringComparison]::Ordinal)) { return $pair[1] }
    }
    if ($current.ControlType -eq [Windows.Automation.ControlType]::Text) {
        if (-not $name) { return }
        if ($name -cmatch '\A(?:오전|오후)\s+[0-9]{1,2}:[0-9]{2}\z') { return 'time' }
        if ($name -cmatch '\A[0-9]+\z') { return 'count' }
        if ([string]::Equals($name, '수정됨', [StringComparison]::Ordinal)) { return 'edited' }
        if ($name -ceq '전체보기' -or $name -ceq '전체 보기') { return 'fullview' }
        return 'label'
    }
    if ($current.ControlType -eq [Windows.Automation.ControlType]::Button) {
        if ($name -ceq '리액션 추가' -or $name -ceq '리액션 참여자 보기') { return }
        if (-not $name) {
            # 읽은 사람 수 단추: 숫자 Text만 있다.
            $texts = @($Element.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition) |
                Where-Object { $_.Current.ControlType -eq [Windows.Automation.ControlType]::Text })
            if ($texts.Count -gt 0 -and @($texts | Where-Object { [string]$_.Current.Name -cnotmatch '\A[0-9]+\z' }).Count -eq 0) { return 'count' }
        }
    }
    return 'other'
}

function Get-KakaoUiaItems {
    param($Target)
    $contents = @($Target.elements | Where-Object {
        $_.Current.ClassName.StartsWith('ChatViewContent_', [StringComparison]::Ordinal)
    })
    if ($contents.Count -ne 1) { throw '카카오톡 대화 영역을 확인할 수 없습니다. 카카오톡 버전을 확인해 주세요.' }
    $area = Get-KakaoUiaRect $contents[0]
    $walker = [Windows.Automation.TreeWalker]::RawViewWalker
    $all = [Windows.Automation.TreeScope]::Descendants
    $any = [Windows.Automation.Condition]::TrueCondition
    $child = $walker.GetFirstChild($contents[0])
    while ($null -ne $child) {
        $current = $child.Current
        $rect = Get-KakaoUiaRect $child
        $top = $null
        $bottom = $null
        if ($null -ne $rect) { $top = $rect.top; $bottom = $rect.bottom }
        if ([string]::Equals($current.ClassName, 'CommonChatItemDelegate', [StringComparison]::Ordinal)) {
            $itemChildren = @($child.FindAll($all, $any))
            # 반드시 이 글의 하위 요소에 있는 전체보기만 인정한다.
            $fullView = @($itemChildren | Where-Object {
                [Array]::IndexOf(@('전체보기','전체 보기'), $_.Current.Name) -ge 0 -and
                $_.GetCurrentPropertyValue([Windows.Automation.AutomationElement]::IsInvokePatternAvailableProperty) -eq $true
            }).Count -eq 1
            $info = Get-KakaoUiaContentInfo $itemChildren
            $value = $null
            if ($info.bodies.Count -eq 1 -and $info.bodies[0]) { $value = $info.bodies[0] }
            [pscustomobject]@{
                name = $current.Name; value = $value; is_message = $true; full_view = $fullView; ungrouped = $false
                top = $top; bottom = $bottom; body_edits = $info.bodies.Count; link_cards = $info.link_cards
                edited_mark = $info.edited_mark; deleted_mark = $info.deleted_mark; file_content = $info.file_content; file_texts = $info.file_texts
                universal = $info.universal; poll = $info.poll; universal_title = $info.universal_title; board_notice = $info.board_notice
                reply_header = $info.reply_header; reply_to = $info.reply_to; reply_original = $info.reply_original
            }
        } else {
            $kind = Get-KakaoUiaPieceKind $child
            if ($null -ne $kind) {
                $parts = @()
                if ($kind -cin @('body', 'file', 'images', 'universal', 'scrap', 'control')) { $parts = @($child) + @($child.FindAll($all, $any)) }
                $info = Get-KakaoUiaContentInfo $parts
                $value = $null
                if ($kind -cin @('body', 'unknown')) { $value = [string](Get-KakaoUiaValuePattern $child).Current.Value }
                $item = [pscustomobject]@{
                    name = $current.Name; value = $value; is_message = ($kind -cin @('body', 'file', 'images', 'universal', 'scrap', 'control', 'unknown'))
                    piece = $kind; top = $top; bottom = $bottom; left = $null; right = $null; area_left = $null; area_right = $null
                    edited_mark = $info.edited_mark; deleted_mark = $info.deleted_mark; poll = $info.poll; link_cards = $info.link_cards
                    board_notice = $info.board_notice; date_text = $info.date_text
                }
                if ($null -ne $rect) { $item.left = $rect.left; $item.right = $rect.right }
                if ($null -ne $area) { $item.area_left = $area.left; $item.area_right = $area.right }
                $item
            }
        }
        $child = $walker.GetNextSibling($child)
    }
}

function Get-KakaoUiaRows {
    param($Target, [switch]$IncludeFoldedSelf)
    $items = @(Get-KakaoUiaItems $Target)
    $rows = @(ConvertFrom-KakaoUiaItems -Room $Target.room -Items $items -ScreenScale (Get-KakaoField $Target 'screen_scale') -IncludeFoldedSelf:$IncludeFoldedSelf)
    if (@($items | Where-Object { $_.is_message }).Count -gt 0 -and $rows.Count -eq 0) {
        throw '카카오톡 화면에서 글 형식을 확인할 수 없습니다. 카카오톡 버전을 확인해 주세요.'
    }
    return $rows
}
