[CmdletBinding()]
param()
# 0.7.2 3차: 화면 밖 조각 묶기, 읽지 못한 글 다시 세지 않기, 답장, 공지 등록, 투표, 시각 없는 행, 답장·수정 중 발신 멈춤.
# 실측한 화면 구조를 지어낸 이름과 문장으로 재현한다. Windows UIA와 실제 카카오톡에는 연결하지 않는다.
$source = Join-Path (Split-Path $PSScriptRoot) 'scripts'
Add-Type @'
namespace Windows.Automation {
    public static class ControlType { public static int Edit = 1; public static int Button = 2; public static int Text = 3; public static int Group = 4; public static int Pane = 5; public static int Hyperlink = 6; }
    public static class TreeScope { public static int Descendants = 1; }
    public static class Condition { public static object TrueCondition = new object(); }
    public static class AutomationElement { public static int IsInvokePatternAvailableProperty = 1; }
    public static class TreeWalker { public static object RawViewWalker; }
}
'@
. (Join-Path $source 'common.ps1')
. (Join-Path $source 'notice-common.ps1')
. (Join-Path $source 'uia-inbox.ps1')
. (Join-Path $source 'reply-policy.ps1')
. (Join-Path $source 'adapters/uia/compose.ps1')
function Get-KakaoUiaValuePattern { param($Element) return $Element.Pattern }
$checks = 0
function Assert-Frag {
    param($Actual, $Expected, [string]$Label)
    $script:checks++
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대값 [$Expected], 결과 [$Actual]" }
}

# 대화 영역은 왼쪽 1000, 너비 380(오른쪽 끝 1380)이다. 내 말풍선은 오른쪽 끝 1360, 다른 사람은 1300 근처에서 끝난다.
function New-Node {
    param([int]$Type, [string]$Name = '', [string]$Class = 'BaseText_QMLTYPE_1', [string]$Value = '', [object[]]$Children = @(),
        $Top = $null, [double]$Left = 1100, [double]$Width = 260, [double]$Height = 32, [bool]$ReadOnly = $true, [switch]$Invoke)
    $rect = [pscustomobject]@{ IsEmpty = ($null -eq $Top); X = $Left; Y = [double]::PositiveInfinity; Width = $Width; Height = $Height }
    if ($null -ne $Top) { $rect.Y = [double]$Top }
    $node = [pscustomobject]@{
        Current = [pscustomobject]@{ ControlType = $Type; Name = $Name; ClassName = $Class; BoundingRectangle = $rect; IsEnabled = $false }
        Children = $Children; Next = $null; CanInvoke = [bool]$Invoke
        Pattern = [pscustomobject]@{ Current = [pscustomobject]@{ Value = $Value; IsReadOnly = $ReadOnly } }
    }
    $node | Add-Member ScriptMethod FindAll { param($Scope, $Condition) foreach ($child in $this.Children) { $child; $child.FindAll($Scope, $Condition) } }
    $node | Add-Member ScriptMethod GetCurrentPropertyValue { param($Property) return $this.CanInvoke }
    return $node
}
$walker = [pscustomobject]@{}
$walker | Add-Member ScriptMethod GetFirstChild { param($Element) if ($Element.Children.Count -gt 0) { return $Element.Children[0] } }
$walker | Add-Member ScriptMethod GetNextSibling { param($Element) return $Element.Next }
[Windows.Automation.TreeWalker]::RawViewWalker = $walker

# 조각(묶음 없이 대화 영역 바로 아래에 있는 요소)
function F-Body { param([string]$Value, [double]$Top, [switch]$Edited, [double]$Left = 1100, [double]$Width = 260, [double]$Height = 32)
    $children = @()
    if ($Edited) { $children = @(New-Node 3 '수정됨' 'BaseText_QMLTYPE_2' '' @() ($Top + $Height - 4) ($Left + $Width - 40) 30 13) }
    New-Node 1 '' 'TalkObjectText_QMLTYPE_1' $Value $children $Top $Left $Width $Height
}
function F-Time { param([string]$Clock, [double]$Top, [string]$Period = '오전') New-Node 3 "$Period $Clock" 'BaseText_QMLTYPE_1' '' @() $Top 1050 46 15 }
function F-Count { param([double]$Top) New-Node 2 '' 'AbstractButton_QMLTYPE_1' '' @(New-Node 3 '1' 'BaseText_QMLTYPE_1' '' @() $Top 1090 6 15) $Top 1080 39 22 }
function F-One { param([double]$Top) New-Node 3 '1' 'BaseText_QMLTYPE_1' '' @() $Top 1090 6 15 }
function F-Profile { param([double]$Top) New-Node 2 '프로필' 'TalkProfile_QMLTYPE_1' '' @() $Top 1014 40 40 }
function F-Name { param([string]$Name, [double]$Top) New-Node 3 $Name 'BaseText_QMLTYPE_1' '' @() $Top 1060 71 16 }
function F-Group { param([string]$Class, [object[]]$Children, [double]$Top, [double]$Height = 100, [double]$Left = 1130, [double]$Width = 230)
    New-Node 4 '' $Class '' $Children $Top $Left $Width $Height }
function F-File { param([double]$Top) F-Group 'ChatLogContentFile_QMLTYPE_1' @((New-Node 3 'practice_note.txt' 'EmojiText_QMLTYPE_1'), (New-Node 3 '유효기간: ~2027.01.01.'), (New-Node 3 '용량: 12bytes'), (New-Node 2 '저장' 'LinkButton_QMLTYPE_1')) $Top 103 }
function F-Universal { param([string]$Title, [double]$Top, [switch]$NoPoll, [double]$Left = 1130)
    $children = @((New-Node 1 '' 'TextArea_QMLTYPE_1' $Title), (New-Node 1 '' 'TextArea_QMLTYPE_1' '1'), (New-Node 1 '' 'TextArea_QMLTYPE_1' '찬성'))
    if (-not $NoPoll) { $children += New-Node 3 '투표하러 가기' }
    F-Group 'ChatLogContentUniversal_QMLTYPE_1' $children $Top 189 $Left
}
function F-Images { param([double]$Top) F-Group 'ChatLogContentImages_QMLTYPE_1' @() $Top 250 }
function F-Scrap { param([double]$Top) F-Group 'UniversalScrapContainer' @((New-Node 1 '' 'TextArea_QMLTYPE_1' '예시 사이트'), (New-Node 1 '' 'TextArea_QMLTYPE_1' 'example.com')) $Top 210 }
function F-Control { param([object[]]$Children, [double]$Top) New-Node 4 '' 'Control_QMLTYPE_1' '' $Children $Top 1000 366 40 }
function F-Deleted { param([double]$Top) F-Control @(New-Node 3 '메시지가 삭제되었습니다.' 'SimpleText_QMLTYPE_1') $Top }
function F-DateLine { param([double]$Top, [string]$Day = '2026년 12월 6일 일요일') F-Control @(New-Node 3 $Day) $Top }
function F-Board { param([double]$Top) F-Control @(New-Node 3 "공지가 등록되었습니다.`n상세보기" 'TalkBoardNotice_QMLTYPE_1') $Top }
# 내 글 조각 한 건: 본문, 「1」, 시각(없으면 같은 분 이어 보낸 글).
function F-Mine { param([string]$Value, [double]$Top, [string]$Clock = '', [switch]$Edited)
    F-Body $Value $Top -Edited:$Edited
    F-One ($Top + 18)
    if ($Clock) { F-Time $Clock ($Top + 20) }
}
# 다른 사람의 글 조각 한 건: 프로필과 이름이 위에, 본문은 왼쪽에 붙는다.
function F-Other { param([string]$Sender, [string]$Value, [double]$Top, [string]$Clock = '', [switch]$NoHeader)
    if (-not $NoHeader) { F-Profile $Top; F-Name $Sender $Top }
    F-Body $Value ($Top + 22) -Left 1060 -Width 230 -Height 50
    if ($Clock) { F-Time $Clock ($Top + 55) }
}

# 묶인 글(CommonChatItemDelegate)
function D-Message { param([string]$Name, [object[]]$Children, [double]$Top, [double]$Height = 40) New-Node 3 $Name 'CommonChatItemDelegate' '' $Children $Top 1000 366 $Height }
function D-Talk { param([string]$Body, [string]$Clock, [double]$Top, [string]$Sender = '', [switch]$Edited, [string[]]$Marks = @('읽지 않음 1'))
    $parts = @()
    if ($Sender) { $parts += $Sender }
    $parts += $Body
    if ($Edited) { $parts += '수정됨' }
    $parts += $Marks
    $parts += "오전 $Clock"
    D-Message ($parts -join ', ') @((F-Body $Body $Top -Edited:$Edited), (New-Node 3 "오전 $Clock")) $Top
}
function D-File { param([string]$Clock, [double]$Top) D-Message "practice_note.txt, 유효기간: ~2027.01.01., 용량: 12bytes, 오전 $Clock" @(F-File $Top) $Top }
function D-Poll { param([string]$Title, [string]$Clock, [double]$Top, [string]$Sender = '', [switch]$NoPoll, [string]$NameTitle = '')
    if (-not $NameTitle) { $NameTitle = $Title }
    $name = "$NameTitle, 오전 $Clock"
    if ($Sender) { $name = "$Sender, $name" }
    D-Message $name @(F-Universal $Title $Top -NoPoll:$NoPoll) $Top 200
}
function D-Deleted { param($Top) D-Message '삭제된 메시지' @(F-Deleted $Top) $Top }
function D-Folded { param([string]$Prefix, [string]$Clock, [double]$Top)
    D-Message "$Prefix, 읽지 않음 1, 오전 $Clock" @((F-Body ($Prefix + '...') $Top), (New-Node 3 '전체보기' -Invoke)) $Top 480
}
# 답장 글: 위쪽 띠(받는 사람 Text, 「에게 답장」 Text, 원문 TextArea)와 본문.
function D-Reply { param([string]$Name, [string]$Body, [string]$To = '나', [string]$Original = '앞선 안내 글', [double]$Top, [switch]$JoinedHeader, [switch]$NoOriginal, [switch]$TwoHeaders)
    $head = @()
    if ($JoinedHeader) { $head += New-Node 3 ($To + '에게 답장') } else { $head += New-Node 3 $To; $head += New-Node 3 '에게 답장' }
    if ($TwoHeaders) { $head += New-Node 3 '김철수'; $head += New-Node 3 '에게 답장' }
    if (-not $NoOriginal) { $head += New-Node 1 '' 'TextArea_QMLTYPE_1' $Original }
    $box = New-Node 4 '' 'Control_QMLTYPE_2' '' @((New-Node 4 '' 'Control_QMLTYPE_1' '' $head), (F-Body $Body $Top))
    D-Message $Name @($box) $Top 100
}
function D-Board { param($Top, [switch]$NoBoard)
    $children = @()
    if (-not $NoBoard) { $children = @(F-Board $Top) }
    D-Message '공지가 등록되었습니다.' $children $Top 56
}

$room = '○○센터 합성 시험방'
$now = [DateTimeOffset]::new(2026, 12, 6, 10, 0, 0, [TimeSpan]::FromHours(9))
function New-Target {
    param([object[]]$Nodes, [object[]]$Outside = @())
    $flat = @($Nodes | ForEach-Object { $_ })
    for ($i = 0; $i -lt $flat.Count; $i++) {
        for ($j = $i + 1; $j -lt $flat.Count; $j++) { if ([object]::ReferenceEquals($flat[$i], $flat[$j])) { throw '합성 화면에 같은 요소를 두 번 넣었습니다.' } }
    }
    foreach ($node in $flat) { $node.Next = $null }
    for ($i = 0; $i -lt $flat.Count - 1; $i++) { $flat[$i].Next = $flat[$i + 1] }
    $content = New-Node 4 '' 'ChatViewContent_QMLTYPE_1' '' $flat 180 1000 380 430
    [pscustomobject]@{ room = $room; members = 2; elements = @($content) + @($Outside) }
}
function Read-View {
    param([object[]]$Nodes, [switch]$NoFolded)
    $items = @(Get-KakaoUiaItems (New-Target $Nodes))
    ConvertFrom-KakaoUiaItems -Room $room -Items $items -Now $now -IncludeFoldedSelf:(-not $NoFolded)
}
function New-State {
    [pscustomobject]@{ started = $false; anchors = @(); pending = @(); latest = [DateTimeOffset]::MinValue.ToString('o'); floor = [DateTimeOffset]::MinValue.ToString('o'); gap = $false }
}
function Step-State { param($State, [object[]]$Nodes) Update-KakaoUiaRoom $State @(Read-View $Nodes) }
function Get-Kinds { param([object[]]$Rows) ($Rows | ForEach-Object { $_.screen_kind }) -join ',' }

# 1. 조각 묶기(D14): 긴 글 하나가 화면을 채우면 그 위의 글은 모두 조각이 된다(s04 모양).
$p1a = '[합성] 첫 기준 안내 하나입니다'
$p1b = '[합성] 첫 기준 안내 둘입니다'
$p2 = '[합성] 고친 안내입니다 고침'
$long = '[합성] 내 긴 안내입니다. 가상의 연수 장소와 시간을 확인해 주세'
$before = @(
    (D-File '8:02' 100), (D-Poll '합성 투표 제목' '8:08' 150), (D-Talk $p1a '9:01' 200), (D-Talk $p1b '9:01' 240),
    (D-Talk $p2 '9:02' 280 -Edited), (D-Deleted 320)
)
$after = @(F-File -374) + @(F-Time '8:02' -286) + @(F-Universal '합성 투표 제목' -259) + @(F-Time '8:08' -85) +
    @(F-Mine $p1a -58) + @(F-Mine $p1b -19 '9:01') + @(F-Mine $p2 26 '9:02' -Edited) + @(F-Deleted 81) + @(D-Folded $long '9:08' 121)
$rows = @(Read-View $after)
Assert-Frag (Get-Kinds $rows) 'message,message,message,message,message,deleted,message' '조각을 글 단위로 묶음'
Assert-Frag (($rows | ForEach-Object { $_.text }) -join '|') "파일|투표|$p1a|$p1b|$p2|삭제된 글|$long" '조각의 표시와 본문'
Assert-Frag $rows[2].time_source 'next_message' '시각 없는 조각은 바로 아래 같은 쪽 글의 시각'
Assert-Frag $rows[2].time.Substring(11, 5) '09:01' '빌린 시각'
Assert-Frag $rows[3].time_source 'uia_inferred_date' '자기 시각이 있는 조각'
Assert-Frag $rows[4].edited $true '조각의 수정 표시'
Assert-Frag $rows[5].time_source 'previous_context' '삭제 표시는 앞 글 기준 시각'
Assert-Frag $rows[6].truncated $true '묶인 긴 글은 그대로'
foreach ($i in 0..4) { Assert-Frag $rows[$i].sender '[나]' "오른쪽 끝에 붙은 조각은 내 글 $i" }
$joined = @(Read-View $before)
foreach ($i in 0..5) { Assert-Frag $rows[$i].raw_id $joined[$i].raw_id "조각과 묶인 글의 지문이 같음 $i" }
$state = New-State
Step-State $state $before
Step-State $state $after
Assert-Frag $state.gap $false '긴 글 뒤 조각이 앞 기준과 이어져 놓침 아님'
Assert-Frag $state.pending.Count 1 '새 글은 긴 글 하나'
Assert-Frag $state.pending[0].truncated $true '새 긴 글은 잘린 내 글'
Assert-Frag @($state.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 0 '이미 읽은 글을 읽지 못한 글로 다시 세지 않음'
Assert-Frag @($state.pending | Where-Object { $_.screen_kind -ceq 'deleted' }).Count 0 '이미 센 삭제 표시를 다시 세지 않음'
# 트리 순서가 화면 순서와 달라도 좌표로 묶는다.
$shuffled = @(F-Mine $p1b -19 '9:01') + @(F-Mine $p1a -58) + @(D-Folded $long '9:08' 121)
Assert-Frag ((@(Read-View $shuffled) | ForEach-Object { $_.text }) -join '|') "$p1a|$p1b|$long" '조각 트리 순서와 무관'

# 1-1. 다른 사람의 조각: 프로필과 이름이 위에 있으면 그 사람의 글이다.
$otherRows = @(Read-View (@(F-Other '홍길동' '교육 장소 안내를 확인해 주세요' 100 '7:30') + @(D-Talk '확인했습니다 고맙습니다' '7:31' 200 '김철수')))
Assert-Frag $otherRows[0].sender '홍길동' '이름 조각의 보낸 사람'
Assert-Frag $otherRows[0].message_type 'user' '다른 사람 조각은 일반 글'
Assert-Frag $otherRows[0].raw_id @(Read-View @(D-Talk '교육 장소 안내를 확인해 주세요' '7:30' 100 '홍길동' -Marks @()))[0].raw_id '다른 사람 조각과 묶인 글의 지문'
# 링크 카드 조각은 바로 앞 본문에 붙는다(실측: 본문 6 아래). 지문은 본문과 같다.
$linkRows = @(Read-View (@(F-Body '안내 링크 https://example.com' 100 -Height 49) + @(F-Scrap 155) + @(F-Time '7:43' 340) + @(D-Talk '다음 안내입니다' '7:50' 400)))
Assert-Frag (Get-Kinds $linkRows) 'message,message' '링크 카드 조각을 본문에 붙임'
Assert-Frag $linkRows[0].link_card $true '조각의 링크 표시'
Assert-Frag $linkRows[0].time.Substring(11, 5) '07:43' '카드 안의 시각'
# 접힌 내 글 조각: 본문 끝 '...'과 「전체보기」 조각이 있으면 앞부분만 잘린 내 글.
$foldRows = @(Read-View (@(F-Body ($long + '...') -669 -Height 576) + @(New-Node 3 '전체보기' 'BaseText_QMLTYPE_1' '' @() -93 1110 219 16) + @(F-Time '9:08' -80)))
Assert-Frag $foldRows[0].truncated $true '접힌 내 글 조각의 앞부분'
Assert-Frag $foldRows[0].raw_id @(Read-View @(D-Folded $long '9:08' 121))[0].raw_id '접힌 조각과 묶인 접힌 글의 지문'
Assert-Frag @(Read-View (@(F-Body ($long + '...') -669 -Height 576) + @(New-Node 3 '전체보기' 'BaseText_QMLTYPE_1' '' @() -93 1110 219 16) + @(F-Time '9:08' -80)) -NoFolded)[0].unreadable_reason 'folded_fragment' '접힌 글 읽기를 켜지 않으면 읽지 못한 글'
Assert-Frag @(Read-View (@(F-Body $long -669 -Height 576) + @(New-Node 3 '전체보기' 'BaseText_QMLTYPE_1' '' @() -93 1110 219 16) + @(F-Time '9:08' -80)))[0].unreadable_reason 'folded_fragment' '끝이 ...가 아닌 접힌 조각'
$otherFold = @(F-Profile -700) + @(F-Name '홍길동' -700) + @(F-Body ($long + '...') -678 -Left 1060 -Width 230 -Height 500) + @(New-Node 3 '전체보기' 'BaseText_QMLTYPE_1' '' @() -200 1070 200 16) + @(F-Time '9:08' -190)
Assert-Frag @(Read-View $otherFold)[0].unreadable_reason 'folded_other_message' '다른 사람의 접힌 조각은 추측하지 않음'
# 날짜, 공지 등록 조각
$controlRows = @(Read-View (@(F-DateLine 50) + @(F-Board 100) + @(D-Talk '날짜 아래 안내입니다' '7:00' 200 '홍길동')))
Assert-Frag (Get-Kinds $controlRows) 'date,notice,message' '날짜와 공지 등록 조각'
Assert-Frag $controlRows[2].time_source 'observed' '날짜 조각 아래 글은 관찰한 날짜'

# 1-2. 반대 시험: 묶을 수 없거나 애매하면 읽지 못한 글로 남기고 추측하지 않는다.
function Get-Reason { param([object[]]$Nodes, [int]$Index = 0) @(Read-View $Nodes)[$Index].unreadable_reason }
Assert-Frag (Get-Reason (@(F-Mine '시각 없는 내 글입니다' 100) + @(D-Talk '다른 사람 글입니다' '7:30' 139 '홍길동'))) 'fragment_time_unknown' '다음 글이 다른 사람이면 시각을 빌리지 않음'
Assert-Frag (Get-Reason (@(F-Mine '시각 없는 내 글입니다' 100) + @(F-Mine '떨어진 다음 글입니다' 200 '7:30'))) 'fragment_time_unknown' '사이가 떨어진 글의 시각은 빌리지 않음'
Assert-Frag (Get-Reason (@(F-Mine '맨 아래 시각 없는 글입니다' 100))) 'fragment_time_unknown' '다음 글이 없으면 시각 모름'
Assert-Frag (Get-Reason (@(F-Mine '시각 없는 내 글입니다' 100) + @(New-Node 2 '알 수 없는 버튼' 'OtherButton_QMLTYPE_1' '' @() 133 1100 40 3) + @(F-Mine '바로 아래 글입니다' 139 '7:30'))) 'fragment_time_unknown' '모르는 조각을 건너 시각을 빌리지 않음'
Assert-Frag (Get-Reason (@(F-Body '왼쪽에 붙은 글입니다' 100 -Left 1060 -Width 230) + @(F-Time '7:30' 110))) 'fragment_sender_unknown' '프로필 없이 왼쪽이면 보낸 사람 모름'
Assert-Frag (Get-Reason (@(F-Profile 100) + @(F-Name '홍길동' 100) + @(F-Body '오른쪽 끝 글입니다' 122) + @(F-Time '7:30' 140))) 'fragment_sender_unknown' '이름이 있는데 오른쪽이면 애매'
Assert-Frag (Get-Reason (@(F-Profile 100) + @(F-Body '이름 없는 프로필 아래 글입니다' 122 -Left 1060 -Width 230) + @(F-Time '7:30' 140))) 'fragment_sender_unknown' '이름 조각이 없으면 보낸 사람 모름'
Assert-Frag (Get-Reason (@(F-Other '김철수' '이어 보낸 다른 사람 글입니다' 100 '' -NoHeader) + @(F-Time '7:30' 160))) 'fragment_sender_unknown' '이어진 다른 사람 조각도 이름 없으면 모름'
Assert-Frag (Get-Reason (@(F-Images 100) + @(F-Time '7:42' 330))) 'fragment_images_count_unknown' '사진 묶음 조각은 장수를 몰라 읽지 못한 글'
Assert-Frag (Get-Reason (@(F-Universal '합성 카드' 100 -NoPoll) + @(F-Time '8:08' 270))) 'unknown_universal' '투표가 아닌 묶음 카드 조각'
Assert-Frag (Get-Reason (@(F-One 100) + @(F-Time '7:49' 115))) 'fragment_without_body' '내용 없는 시각 조각(이모티콘 등)'
Assert-Frag (Get-Reason (@(F-Mine '시각이 둘인 글입니다' 100 '7:30') + @(F-Time '7:31' 125))) 'fragment_conflict' '한 조각에 시각 둘'
Assert-Frag (Get-Reason (@(F-Scrap 100) + @(F-Time '7:43' 290))) 'fragment_without_body' '본문 없는 링크 카드'
Assert-Frag (Get-Reason (@(F-Control @(New-Node 3 '알 수 없는 안내') 100))) 'unrecognized_label' '모르는 안내 칸'
$noRect = @(F-Mine '좌표 없는 조각입니다' 100 '7:30')
foreach ($node in $noRect) { $node.Current.BoundingRectangle.IsEmpty = $true }
Assert-Frag (Get-Reason $noRect) 'ungrouped_message' '좌표 없는 조각은 묶지 않음'
Assert-Frag @(Read-View $noRect)[0].order_source 'tree' '좌표 없는 조각은 순서 미확인'
$plainArea = @(F-Body '대화 영역 좌표 없는 글입니다' 100) + @(F-Time '7:30' 120)
$target = New-Target $plainArea
$target.elements[0].Current.BoundingRectangle.IsEmpty = $true
Assert-Frag @(ConvertFrom-KakaoUiaItems -Room $room -Items @(Get-KakaoUiaItems $target) -Now $now)[0].unreadable_reason 'fragment_sender_unknown' '대화 영역 좌표가 없으면 내 글로 보지 않음'

# 2. 읽지 못한 글 세기(놓침 화면): 이미 읽은 글보다 위나 이전 시각의 읽지 못한 글은 다시 세지 않는다.
$a = D-Talk '첫 안내를 확인해 주세요' '7:10' 100 '홍길동'
$b = D-Talk '둘째 안내를 확인해 주세요' '7:11' 150 '홍길동'
$c = D-Talk '셋째 안내를 확인해 주세요' '7:12' 200 '홍길동'
$state = New-State
Step-State $state @($a, $b, $c)
# 시각 없이 왼쪽에 붙은 조각: 시각으로는 거를 수 없고 앞서 읽은 글(둘째 안내)보다 위라서 세지 않는다.
$oldUnreadable = @(F-Body '첫 안내를 확인해 주세요' 40 -Left 1060 -Width 230)
$newUnreadable = D-Message '알 수 없는 새 형식, 오전 7:20' @() 250
$b2 = D-Talk '둘째 안내를 확인해 주세요' '7:11' 150 '홍길동'
Step-State $state ($oldUnreadable + @($b2, $newUnreadable, (D-Talk '놓친 뒤 새 안내입니다' '7:21' 300 '홍길동')))
Assert-Frag $state.gap $true '기준 글이 사라지면 놓침'
Assert-Frag @($state.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '앞서 읽은 글 위의 조각은 세지 않고 새 읽지 못한 글만'
$state = New-State
Step-State $state @($a, $b, $c)
$oldTimed = D-Message '알 수 없는 옛 형식, 오전 7:05' @() 50
$newTimed = D-Message '알 수 없는 새 형식, 오전 7:30' @() 250
Step-State $state @($oldTimed, $newTimed, (D-Talk '모르는 위치의 새 안내입니다' '7:31' 300 '홍길동'))
Assert-Frag @($state.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '기준 시각 이전의 읽지 못한 글은 세지 않음'
Assert-Frag $state.pending[0].time.Substring(11, 5) '07:30' '기준 시각 뒤의 읽지 못한 글은 셈'

# 3. 답장 글(Q8)
$reply = D-Reply '답장, 답장 본문입니다, 나에게 답장, 원본 메시지, 앞선 안내 글, 읽지 않음 1, 오전 9:19' '답장 본문입니다' -Top 400
$replyRows = @(Read-View @($reply))
Assert-Frag $replyRows[0].screen_kind 'message' '내 답장 글'
Assert-Frag $replyRows[0].message_type 'self' '내 답장의 유형'
Assert-Frag $replyRows[0].sender '[나]' '「답장」을 보낸 사람으로 읽지 않음'
Assert-Frag $replyRows[0].text '답장 본문입니다' '본문은 본문 칸만'
Assert-Frag $replyRows[0].reply $true '답장 표시'
Assert-Frag ((ConvertTo-Json -InputObject $replyRows[0] -Compress).Contains('앞선 안내 글')) $false '원문은 결과에 없음'
$other = @(Read-View @(D-Reply '홍길동, 답장, 질문 드립니다, 김철수에게 답장, 원본 메시지, 앞선 안내 글, 오전 9:20' '질문 드립니다' '김철수' -Top 400))
Assert-Frag $other[0].sender '홍길동' '다른 사람 답장의 보낸 사람(같은 규칙)'
Assert-Frag $other[0].message_type 'user' '다른 사람 답장의 유형'
Assert-Frag @(Read-View @(D-Reply '답장, 답장 본문입니다, 나에게 답장, 원본 메시지, 앞선 안내 글, 오전 9:19' '답장 본문입니다' -JoinedHeader -Top 400))[0].reply $true '한 문구로 붙은 「나에게 답장」'
$edited = @(Read-View @(D-Reply '답장, 고친 답장입니다, 나에게 답장, 원본 메시지, 앞선 안내 글, 수정됨, 오전 9:19' '고친 답장입니다' -Top 400))
Assert-Frag $edited[0].edited $true '고친 답장'
Assert-Frag (Get-Reason @(D-Reply '답장, 답장 본문입니다, 김철수에게 답장, 원본 메시지, 앞선 안내 글, 오전 9:19' '답장 본문입니다' '이영희' -Top 400)) 'reply_unrecognized' '받는 사람이 다르면 읽지 않음'
Assert-Frag (Get-Reason @(D-Reply '답장, 답장 본문입니다, 나에게 답장, 원본 메시지, 다른 원문, 오전 9:19' '답장 본문입니다' -Top 400)) 'reply_unrecognized' '원문이 다르면 읽지 않음'
Assert-Frag (Get-Reason @(D-Reply '답장, 답장 본문입니다, 나에게 답장, 원본 메시지, 사진, 오전 9:19' '답장 본문입니다' -NoOriginal -Top 400)) 'reply_unrecognized' '원문 칸이 없는 답장'
Assert-Frag (Get-Reason @(D-Reply '답장, 답장 본문입니다, 나에게 답장, 원본 메시지, 앞선 안내 글, 오전 9:19' '답장 본문입니다' -TwoHeaders -Top 400)) 'reply_unrecognized' '받는 사람 띠가 둘이면 읽지 않음'
# 받는 사람과 원문을 모두 맞춰 보므로 이름은 한 가지로만 풀린다. 원문 뒤에 모르는 표시가 붙으면 읽지 않는다.
Assert-Frag (Get-Reason @(D-Reply '답장, 답장 본문입니다, 나에게 답장, 원본 메시지, 앞선 안내 글, 처음 보는 표시, 오전 9:19' '답장 본문입니다' -Top 400)) 'reply_unrecognized' '모르는 표시가 붙은 답장'
Assert-Frag (Get-Reason @(D-Reply '홍길동, 답장, 답장 본문입니다, 나에게 답장, 원본 메시지, 앞선 안내 글, 오전 9:19' '다른 본문' -Top 400)) 'reply_unrecognized' '본문 칸과 이름이 다른 답장'
$message = ConvertTo-KakaoMessage $replyRows[0] $room 'uia'
Assert-Frag $message.reply $true '수집 결과의 답장 표시'
Assert-Frag (Test-KakaoDraftOnly $message) $true '답장 글은 사람이 확인할 초안까지만'

# 4. 공지 등록 줄(Q9)
$band = New-Node 5 '' 'Pane_QMLTYPE_1' '' @((New-Node 2 '텍스트 공지, 합성 공지 본문' 'AbstractButton_QMLTYPE_1'), (New-Node 2 '닫기' 'GrayIconButton_QMLTYPE_1'))
$noticeTarget = New-Target @((D-Talk '공지 앞 안내입니다' '9:19' 300), (D-Board 400)) @($band)
$noticeRows = @(ConvertFrom-KakaoUiaItems -Room $room -Items @(Get-KakaoUiaItems $noticeTarget) -Now $now)
Assert-Frag (Get-Kinds $noticeRows) 'message,notice' '공지 등록은 시스템 안내, 위쪽 공지 띠는 읽지 않음'
Assert-Frag $noticeRows[1].message_type 'system' '공지 등록 유형'
Assert-Frag $noticeRows[1].time_source 'previous_context' '공지 등록은 앞 글 기준 시각'
Assert-Frag $noticeRows[1].time.Substring(11, 5) '09:19' '앞 글 시각을 빌림'
Assert-Frag (Get-Reason @(D-Board 400 -NoBoard)) 'unrecognized_label' '공지 칸 없는 같은 이름은 읽지 못한 글'
$state = New-State
$q = D-Talk '공지 전 기준 안내입니다' '9:19' 300
Step-State $state @($q)
Step-State $state @($q, (D-Board 340))
Assert-Frag $state.pending.Count 1 '공지 등록 한 건'
Assert-Frag $state.gap $false '공지 등록은 놓침이 아님'
Step-State $state @($q, (D-Board 340))
Assert-Frag $state.pending.Count 1 '같은 공지 등록을 다시 세지 않음'
$noticeMessage = ConvertTo-KakaoMessage $state.pending[0] $room 'uia'
Assert-Frag $noticeMessage.message_type 'system' '공지 등록은 자동 답장 대상이 아님'

# 5. 투표(D12)
$poll = @(Read-View @(D-Poll '합성 투표 제목' '8:08' 100))
Assert-Frag $poll[0].message_type 'attachment' '투표는 첨부 표시'
Assert-Frag $poll[0].text '투표' '투표 표시 문구'
Assert-Frag $poll[0].sender '[나]' '내 투표'
Assert-Frag ((ConvertTo-Json -InputObject $poll[0] -Compress).Contains('찬성')) $false '항목은 쓰지 않음'
Assert-Frag @(Read-View @(D-Poll '합성 투표 제목' '8:08' 100 '홍길동'))[0].sender '홍길동' '다른 사람 투표의 보낸 사람'
Assert-Frag (Get-Reason @(D-Poll '합성 투표 제목' '8:08' 100 -NoPoll)) 'unknown_empty_body' '「투표하러 가기」 없는 카드는 읽지 못한 글'
Assert-Frag (Get-Reason @(D-Poll '합성 투표 제목' '8:08' 100 -NameTitle '다른 제목')) 'unknown_empty_body' '이름과 제목이 다르면 읽지 못한 글'
Assert-Frag @(Read-View @(D-Poll '사진' '8:08' 100))[0].text '투표' '제목이 「사진」이어도 투표'
Assert-Frag (Get-Reason @(D-Poll '사진' '8:08' 100 -NoPoll)) 'unknown_empty_body' '투표 아닌 카드를 사진으로 읽지 않음'

# 6. 시각 없는 행이 기준 시각을 되돌리지 않음(Q3)
$x = D-Talk '먼저 보낸 안내입니다' '9:02' 100
$y = D-Talk '나중에 지울 안내입니다' '9:06' 140
$state = New-State
Step-State $state @($x)
Step-State $state @($x, $y)
Assert-Frag (ConvertTo-KakaoTime $state.latest).ToString('HH:mm') '09:06' '마지막 글 시각'
Step-State $state @($x, (D-Deleted 140))
Assert-Frag $state.gap $false '마지막 글 삭제는 놓침 아님'
Assert-Frag (ConvertTo-KakaoTime $state.latest).ToString('HH:mm') '09:06' '삭제 뒤 latest가 줄지 않음'
Assert-Frag (ConvertTo-KakaoTime $state.anchor_time).ToString('HH:mm') '09:02' '연결 기준은 남은 마지막 글'
$deletedRow = @($state.pending | Where-Object { $_.screen_kind -ceq 'deleted' })[0]
Assert-Frag $deletedRow.time_source 'previous_context' '삭제 표시는 시각 모름(앞 글 기준)'
Step-State $state @($x, (D-Deleted 140))
Assert-Frag $state.gap $false '같은 화면을 다시 읽어도 놓침 아님'
Step-State $state @($x, (D-Deleted 140), (D-Talk '삭제 뒤 새 안내입니다' '9:10' 180))
Assert-Frag $state.pending[-1].text '삭제 뒤 새 안내입니다' '삭제 뒤 새 글'
Assert-Frag (ConvertTo-KakaoTime $state.latest).ToString('HH:mm') '09:10' '새 글 뒤 latest'
# 0.4.3 상태(anchor_time 없음)에서도 이어진다.
$legacy = New-State
Step-State $legacy @($x, $y)
$legacy.PSObject.Properties.Remove('anchor_time')
Step-State $legacy @($x, $y, (D-Talk '업데이트 뒤 새 안내입니다' '9:12' 180))
Assert-Frag $legacy.gap $false '예전 상태에서 이어 읽기'
Assert-Frag $legacy.pending[-1].text '업데이트 뒤 새 안내입니다' '예전 상태의 새 글'

# 7. 답장·수정 중 발신 멈춤(Q8 관찰)
function New-Footer { param([object[]]$Extra = @(), [string]$Hint = '메시지 입력', [string]$Value = '')
    $input = New-Node 1 '' 'TextObjectTextArea_QMLTYPE_1' $Value @() 600 1000 366 64 -ReadOnly $false
    $children = @($Extra) + @(New-Node 4 '' 'ChatInput_QMLTYPE_1' '' @($input, (New-Node 3 $Hint)) 600 1000 366 64)
    $children += New-Node 2 '전송' 'AbstractButton_QMLTYPE_1'
    New-Node 5 '' 'ChatViewFooterNormal_QMLTYPE_1' '' $children 580 1000 380 125
}
$replyBand = @((New-Node 3 '나에게 답장'), (New-Node 1 '' 'TextArea_QMLTYPE_1' '앞선 안내 글'), (New-Node 2 '나에게 답장 취소' 'GrayIconButton_QMLTYPE_1'))
$editBand = @((New-Node 3 '메시지 수정'), (New-Node 1 '' 'TextArea_QMLTYPE_1' '고칠 글'), (New-Node 2 '메시지 수정 취소' 'GrayIconButton_QMLTYPE_1'))
function Get-ModeTarget { param($Footer, [object[]]$Extra = @())
    $chat = New-Target @($reply) @($Footer)
    $all = @($chat.elements) + @($Footer.FindAll(1, $null)) + @($Extra)
    [pscustomobject]@{ room = $room; members = 2; handle = 1; elements = $all }
}
Assert-Frag (Get-KakaoUiaComposeMode (Get-ModeTarget (New-Footer))) $null '보통 입력칸과 대화 속 답장 글은 멈추지 않음'
Assert-Frag (Get-KakaoUiaComposeMode (Get-ModeTarget (New-Footer $replyBand '답장 메시지 입력'))) 'reply' '답장 띠'
Assert-Frag (Get-KakaoUiaComposeMode (Get-ModeTarget (New-Footer @() '답장 메시지 입력'))) 'reply' '답장 입력 안내만 있어도'
Assert-Frag (Get-KakaoUiaComposeMode (Get-ModeTarget (New-Footer $editBand '메시지 입력' '고칠 글'))) 'edit' '수정 띠'
Assert-Frag (Get-KakaoUiaComposeMode (Get-ModeTarget (New-Footer @(New-Node 3 '처음 보는 띠')))) 'unknown' '모르는 글자 띠'
Assert-Frag (Get-KakaoUiaComposeMode (Get-ModeTarget (New-Footer @(New-Node 1 '' 'TextArea_QMLTYPE_1' '원문')))) 'unknown' '읽기 전용 칸만 있는 띠'
Assert-Frag (Get-KakaoUiaComposeMode (Get-ModeTarget (New-Node 5 '' 'OtherPane_QMLTYPE_1') @(New-Node 2 '홍길동에게 답장 취소' 'GrayIconButton_QMLTYPE_1'))) 'reply' '아래쪽 칸을 못 찾아도 취소 버튼'

# 실제 발신 함수(send.ps1의 Send-KakaoUiaMessage)에 합성 화면을 연결한다.
$tokens = $null
$errors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $source 'adapters/uia/send.ps1'), [ref]$tokens, [ref]$errors)
$sendFunction = $ast.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Send-KakaoUiaMessage' }, $false)
Assert-Frag ($errors.Count -eq 0 -and $null -ne $sendFunction) $true '발신 함수 읽기'
. ([scriptblock]::Create($sendFunction.Extent.Text))
function Start-Sleep { param([int]$Milliseconds) }
function Test-KakaoPermitActive { param($Permit) $true }
function Get-KakaoNoticePreinvokeBlock { param($Permit) }
function Get-KakaoUiaRoom {
    param([string]$Room)
    $script:fixture.Rooms++
    $footer = New-Footer
    if ($script:fixture.Rooms -ge $script:fixture.BandFrom) { $footer = New-Footer $replyBand '답장 메시지 입력' $script:fixture.Edit.Current.Value }
    Get-ModeTarget $footer
}
function Get-KakaoUiaInput { param($Target) $script:fixture.Edit }
function Find-KakaoUiaOwnText { param($Target, [string]$Text, [switch]$AllowPrefix) if ($script:fixture.Invokes -gt 0) { [pscustomobject]@{ message_type = 'self'; text = $Text } } }
function Get-KakaoUiaSendButton { param($Target) [pscustomobject]@{ Current = [pscustomobject]@{ IsEnabled = $true } } }
function Get-KakaoUiaSendPattern {
    param($Button)
    $pattern = [pscustomobject]@{}
    $pattern | Add-Member ScriptMethod Invoke { $script:fixture.Invokes++; $script:fixture.Edit.Current.Value = '' }
    return $pattern
}
function Invoke-ModeSend {
    param([string]$Kind, [int]$BandFrom)
    $script:fixture = @{ Invokes = 0; Rooms = 0; BandFrom = $BandFrom; Sets = 0 }
    $script:fixture.Edit = [pscustomobject]@{ Current = [pscustomobject]@{ Value = '' } }
    $script:fixture.Edit | Add-Member ScriptMethod SetValue { param($Value) $script:fixture.Sets++; $this.Current.Value = $Value }
    $Room = $room
    $ExpectMembers = 2
    $Text = '합성 자동 답장 문구'
    $permit = @{ kind = $Kind }
    return Send-KakaoUiaMessage
}
foreach ($kind in @('auto_reply', 'notice')) {
    $result = Invoke-ModeSend $kind 1
    Assert-Frag $result.evidence 'compose_mode_active' "$kind 답장 중이면 입력 전에 멈춤"
    Assert-Frag $result.compose_mode 'reply' "$kind 멈춘 이유"
    Assert-Frag $result.not_sent $true "$kind 누르지 않음"
    Assert-Frag $script:fixture.Sets 0 "$kind 입력칸을 건드리지 않음"
    $result = Invoke-ModeSend $kind 2
    Assert-Frag $result.evidence 'compose_mode_active' "$kind 입력 뒤 답장 띠가 생기면 누르기 전에 멈춤"
    Assert-Frag $script:fixture.Invokes 0 "$kind 전송 버튼을 누르지 않음"
    Assert-Frag $result.input_cleared $true "$kind 넣은 글을 지움"
    $result = Invoke-ModeSend $kind 99
    Assert-Frag $script:fixture.Invokes 1 "$kind 띠가 없으면 기존대로 보냄"
}

# 화면 점검(precheck.ps1)과 공지 발신의 점검 관문이 띠를 이유로 멈춘다.
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-uia-fragments-' + [Guid]::NewGuid().ToString('N'))
try {
    $scripts = Join-Path $root 'scripts'
    $null = [IO.Directory]::CreateDirectory($root)
    Copy-Item -LiteralPath $source -Destination $scripts -Recurse
    $adapter = Join-Path $scripts 'adapters/uia'
    $stub = @'

function Get-KakaoUiaRoom { param($Room) return $global:FragmentModeTarget }
function Get-KakaoUiaValuePattern { param($Element) return $Element.Pattern }
function Get-KakaoUiaRows { param($Target, [switch]$IncludeFoldedSelf) }
'@
    [IO.File]::AppendAllText((Join-Path $adapter 'window.ps1'), $stub, [Text.UTF8Encoding]::new($true))
    $global:FragmentModeTarget = Get-ModeTarget (New-Footer $editBand '메시지 입력')
    $seen = ConvertFrom-KakaoJson (& (Join-Path $adapter 'precheck.ps1') -Room $room -ExpectMembers 2 -Text '합성 공지')
    Assert-Frag $seen.compose_mode 'edit' '화면 점검에 수정 띠 기록'
    Assert-Frag $seen.success $true '띠가 있어도 점검 자체는 성공'
    $global:FragmentModeTarget = Get-ModeTarget (New-Footer)
    $seen = ConvertFrom-KakaoJson (& (Join-Path $adapter 'precheck.ps1') -Room $room -ExpectMembers 2 -Text '합성 공지')
    Assert-Frag $seen.compose_mode $null '보통 입력칸은 띠 없음'
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $source 'notice-send.ps1'), [ref]$tokens, [ref]$errors)
    $gate = $ast.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-KakaoNoticePrecheckBlock' }, $true)
    . ([scriptblock]::Create($gate.Extent.Text))
    function Get-KakaoNoticeEntry {
        [pscustomobject]@{
            Item = [pscustomobject]@{ text = '합성 공지'; room = $room }
            Report = [pscustomobject]@{ members_expected = 2; members_seen = $null; room_evidence = $null }
            Args = @{ Room = $room }; Adapter = [pscustomobject]@{ Dir = $adapter }; AdapterId = 'uia'
        }
    }
    Assert-Frag (Get-KakaoNoticePrecheckBlock (Get-KakaoNoticeEntry)) $null '띠가 없으면 공지 점검 통과'
    $global:FragmentModeTarget = Get-ModeTarget (New-Footer $replyBand '답장 메시지 입력')
    Assert-Frag (Get-KakaoNoticePrecheckBlock (Get-KakaoNoticeEntry)) 'compose_mode_active' '답장 중이면 공지 점검에서 멈춤'
} finally {
    Remove-Variable -Name FragmentModeTarget -Scope Global -ErrorAction SilentlyContinue
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
}
# 8. 4차 검수 반례: 조각의 지문 호환과 화면 연속성은 별개다.
$baseText = '보존되는 오래된 기준 안내입니다'
$tailText = '사라지는 마지막 기준 글입니다'
$questionText = '장소가 어디인가요?'
$s = New-State
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $tailText '9:02' 160 '홍길동'))
Step-State $s (@(F-Other '홍길동' $baseText -400 '9:01') + @((D-Talk '새로 보내고 고친 별개 글입니다' '9:02' 160 '홍길동' -Edited), (D-Talk $questionText '9:03' 220 '홍길동')))
Assert-Frag $s.gap $true '옛 조각만으로 다른 수정 글을 사라진 마지막 글에 맞추지 않음'
Assert-Frag $s.pending.Count 0 '수정으로 위장한 놓침 뒤 질문을 수집하지 않음'
$s = New-State
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $tailText '9:02' 160 '홍길동'))
Step-State $s (@(F-Other '홍길동' $baseText -400 '9:01') + @((D-Message '모르는 새 첨부, 오전 9:03' @() 120), (D-Deleted 180), (D-Talk $questionText '9:04' 240 '홍길동')))
Assert-Frag $s.gap $true '새 읽지 못한 행을 삭제 맞추기에서 건너뛰지 않음'
Assert-Frag @($s.pending | Where-Object screen_kind -CEQ 'unreadable').Count 1 '삭제 앞 새 읽지 못한 행을 셈'
Step-State $s (@(F-Other '홍길동' $baseText -400 '9:01') + @((D-Message '모르는 새 첨부, 오전 9:03' @() 120), (D-Deleted 180), (D-Talk $questionText '9:04' 240 '홍길동')))
Assert-Frag @($s.pending | Where-Object screen_kind -CEQ 'unreadable').Count 1 '놓침 화면의 같은 읽지 못한 행을 다시 세지 않음'
$s = New-State
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $tailText '9:02' 160 '홍길동'))
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Message '모르는 새 글, 오전 9:02' @() 140), (D-Talk '고친 마지막 글입니다' '9:02' 200 '홍길동' -Edited))
Assert-Frag $s.gap $true '수정 구간 안 읽지 못한 행은 경계'
Assert-Frag @($s.pending | Where-Object screen_kind -CEQ 'unreadable').Count 1 '수정 구간의 읽지 못한 행을 남김'
$s = New-State
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $tailText '9:02' 160 '홍길동'))
Step-State $s @((D-Message '모르는 새 글, 오전 9:03' @() 40), (D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk '고친 마지막 글입니다' '9:02' 160 '홍길동' -Edited))
Assert-Frag $s.gap $true '위의 새 글 시각이 아래 기준보다 늦으면 수정 설명 실패'
Assert-Frag @($s.pending | Where-Object screen_kind -CEQ 'unreadable').Count 1 '날짜 추정으로 전날이 된 새 시각 모순 행도 알림'
foreach ($distance in @(-3, -2, -1, 0, 7, 23, 32, 38, 39, 40, 41, 406)) {
    $s = New-State
    Step-State $s @(D-Talk $baseText '9:01' 100)
    $fragmentRows = @(Read-View (@(F-Mine $baseText 100 '9:01') + @(D-Talk $questionText '9:02' (132 + $distance) '홍길동')))
    Assert-Frag $fragmentRows[0].fragment $true '조각 출처를 이어 읽기까지 보존'
    Assert-Frag $fragmentRows[0].screen_top 100 '조각 위쪽 좌표'
    Assert-Frag $fragmentRows[0].screen_height 32 '조각 높이'
    Assert-Frag $fragmentRows[1].fragment $false '일반 묶음 출처'
    Update-KakaoUiaRoom $s $fragmentRows
    Assert-Frag $s.gap ($distance -lt -2 -or $distance -gt 40) "실측 연결 간격 경계 $distance"
    Assert-Frag $s.pending.Count ([int]($distance -ge -2 -and $distance -le 40)) "연속성이 확인된 질문만 수집 $distance"
}
$s = New-State
Step-State $s @(D-Talk $baseText '9:01' 100)
Step-State $s (@(F-Mine $baseText -3000 '9:01') + @(D-Talk $questionText '9:02' 200 '홍길동'))
Assert-Frag $s.gap $true '마지막 조각이 남아도 중간 다량 누락은 놓침'
$s = New-State
Step-State $s @(D-Talk $baseText '9:01' 100)
$noCoordinates = @(Read-View (@(F-Mine $baseText 100 '9:01') + @(D-Talk $questionText '9:02' 139 '홍길동')))
$noCoordinates[0].screen_height = $null
Update-KakaoUiaRoom $s $noCoordinates
Assert-Frag $s.gap $true '높이 없는 조각으로 연결하지 않음'
$s = New-State
Step-State $s @((D-Talk $baseText '9:01' 100), (D-Talk $tailText '9:02' 160))
$noCoordinates = @(Read-View @((D-Talk $baseText '9:01' 100), (D-Talk '고친 마지막 글입니다' '9:02' 160 -Edited)))
$noCoordinates[0].screen_top = $null
Update-KakaoUiaRoom $s $noCoordinates
Assert-Frag $s.gap $true '좌표 없는 수정 맞추기는 놓침'

# 마지막 기준이 남은 경우에도 위쪽 수정 구간의 경계를 건너뛰지 않는다.
$s = New-State
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $questionText '9:02' 160 '홍길동'), (D-Talk $tailText '9:03' 220))
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Message '모르는 새 글, 오전 9:02' @() 140), (D-Talk '고친 질문입니다' '9:02' 200 '홍길동' -Edited), (D-Talk $tailText '9:03' 260))
Assert-Frag $s.gap $true '아래 기준이 남아도 위쪽 수정과 앞 기준 사이의 읽지 못한 행은 놓침'
Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'message' }).Count 0 '불완전한 위쪽 수정 연결로 새 질문을 만들지 않음'
Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '수정 앞에 처음 보인 읽기 불가 행은 시각만으로 버리지 않음'
$s = New-State
Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $questionText '9:02' 160 '홍길동'), (D-Talk $tailText '9:03' 220))
Step-State $s @((D-Talk $baseText '9:01' -400 '홍길동'), (D-Deleted 200), (D-Talk $tailText '9:03' 260))
Assert-Frag $s.gap $true '아래 기준이 남아도 위쪽 삭제와 앞 기준이 떨어졌으면 놓침'

# 9. 이름만 답장 구조인 글과 모호한 보낸 사람을 일반 질문으로 승격하지 않는다.
$badReply = D-Message '홍길동, 답장, 장소가 어디인가요?, 나에게 답장, 원본 메시지, 원문 예시, 오전 9:03' @(F-Body $questionText 200) 200
$r = @(Read-View @($badReply))[0]
Assert-Frag $r.screen_kind 'unreadable' '하위 띠 없는 답장은 읽지 못한 글'
Assert-Frag $r.unreadable_reason 'reply_unrecognized' '답장 구조 누락 이유'
$r = @(Read-View @(D-Reply '답장, 장소가 어디인가요?, 나에게 답장, 원본 메시지, 오전 9:03' $questionText -Top 200 -NoOriginal))[0]
Assert-Frag $r.unreadable_reason 'reply_unrecognized' '원문 칸 없이 이름만 맞는 답장도 읽지 않음'
$multilineBody = "첫 줄`n장소가 어디인가요?"
$r = @(Read-View @(D-Message "답장, $multilineBody, 나에게 답장, 원본 메시지, 원문 예시, 오전 9:03" @(F-Body $multilineBody 200) 200))[0]
Assert-Frag $r.screen_kind 'unreadable' '여러 줄 내 답장도 일반 글로 승격하지 않음'
Assert-Frag $r.unreadable_reason 'reply_unrecognized' '여러 줄 답장 구조 누락 이유'
foreach ($sender in @('홍길동, 답장', '홍길동, 모르는 표시', '홍길동，표시')) {
    $r = @(Read-View @(D-Talk $questionText '9:03' 200 $sender -Marks @('모르는 뒷표시')))[0]
    Assert-Frag $r.screen_kind 'unreadable' '알 수 없는 꼬리 경로에서도 쉼표 낀 보낸 사람을 확정하지 않음'
}
foreach ($body in @('답장 부탁드립니다', '답장', '답장, 안내를 확인해 주세요', "첫 줄`n답장 부탁드립니다")) {
    $r = @(Read-View @(D-Talk $body '9:03' 200 '홍길동'))[0]
    Assert-Frag $r.screen_kind 'message' '본문의 답장 낱말은 보통 글'
    Assert-Frag $r.reply $false '본문의 답장 낱말로 답장 표시하지 않음'
    Assert-Frag $r.sender '홍길동' '일반 글 보낸 사람'
}
$r = @(Read-View @(D-Reply '홍길동, 답장, 장소가 어디인가요?, 나에게 답장, 원본 메시지, 앞선 안내 글, 오전 9:03' $questionText -Top 200))[0]
Assert-Frag $r.reply $true '정상 구조의 답장은 답장으로 읽음'
Assert-Frag (Test-KakaoDraftOnly $r) $true '정상 답장도 초안만'

# 10. 본문이 같아도 새 안전 표시를 비교한다. 이전 상태의 필드 누락은 모름으로 처리한다.
foreach ($legacy in @('current', 'no_marks', 'no_places')) {
    foreach ($mark in @('edited', 'reply', 'truncated', 'link_card')) {
        $s = New-State
        Step-State $s @(D-Talk $baseText '9:01' 100 '홍길동')
        Step-State $s @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $questionText '9:02' 140 '홍길동'))
        if ($legacy -ceq 'no_marks') { foreach ($place in $s.places) { foreach ($field in @('edited','reply','truncated','link_card')) { $place.PSObject.Properties.Remove($field) } } }
        if ($legacy -ceq 'no_places') { $s.PSObject.Properties.Remove('places') }
        $id = $s.pending[0].screen_id
        $rows = @(Read-View @((D-Talk $baseText '9:01' 100 '홍길동'), (D-Talk $questionText '9:02' 140 '홍길동')))
        $rows[1].$mark = $true
        Update-KakaoUiaRoom $s $rows
        Assert-Frag $rows[1].raw_id $id '안전 표시는 본문 지문을 바꾸지 않음'
        Assert-Frag $s.changed $true "같은 지문의 새 $mark 표시는 후보 무효화, 예전 상태 $legacy"
        Assert-Frag $s.pending.Count 1 '같은 글을 새로 세지 않음'
        Assert-Frag $s.pending[0].changed_later $true '아직 정리하지 않은 옛 글은 바뀐 글 표시'
        Assert-Frag $s.pending[0].$mark $true '새 안전 표시를 옛 글에도 보존'
        Assert-Frag (Test-KakaoDraftOnly $s.pending[0]) $true '바뀐 글은 발신 후보가 아님'
        Assert-Frag $s.places[-1].$mark $true '이어 읽기 상태의 안전 표시'
        $s.changed = $false
        Update-KakaoUiaRoom $s $rows
        Assert-Frag $s.changed $false '같은 표시를 반복 관측하면 다시 변경 처리하지 않음'
        Assert-Frag $s.pending.Count 1 '반복 관측해도 글 수 유지'
    }
}
function Assert-R2Case {
    param([string]$Name, $State, [string]$Expect)
    Assert-Frag $State.gap ($Expect.StartsWith('gap=true')) "$Name 놓침"
    if ($Expect.StartsWith('gap=true')) { Assert-Frag $State.pending.Count 0 "$Name 질문을 수집하지 않음" }
    if ($Name -cmatch 'CTRL8|FA5') {
        $candidates = @($State.pending | Where-Object { $_.message_type -ceq 'user' -and -not (Test-KakaoDraftOnly $_) })
        Assert-Frag $candidates.Count 1 "$Name 정상 새 질문 한 건"
    }
    if ($Name -cmatch 'FA[0-5]') { Assert-Frag $State.changed $true "$Name 옛 후보 무효화" }
    if ($Name -cmatch 'FA3') {
        Assert-Frag $State.pending.Count 0 '읽지 못한 앞 행으로 수정 본문을 확정하지 않음'
        Assert-Frag $State.places.Count 3 '읽지 못한 행도 자리 목록에 보존'
    }
}

# 11. R2 반례: 묶음도 끝까지 연결하고 앞 기준의 종류로 거짓 놓침을 만들지 않는다.
# R2-CE8: last anchor survives as a far stale GROUP (s08 measured: group then 3,569 gap), middle burst absent.
$s = New-State
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' 100), (D-Talk '사라지지 않은 마지막 기준 안내입니다' '9:01' 160))
Step-State $s @((D-Talk '사라지지 않은 마지막 기준 안내입니다' '9:01' -3000), (D-Talk '장소가 어디인가요?' '9:02' 200 '홍길동'))
Assert-R2Case 'R2_CE8_stale_group_anchor_hides_burst' $s 'gap=true'
$s = New-State
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' 100), (D-Talk '사라지지 않은 마지막 기준 안내입니다' '9:01' 160))
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' -3060), (D-Talk '사라지지 않은 마지막 기준 안내입니다' '9:01' -3020), (D-Talk '장소가 어디인가요?' '9:02' 200 '홍길동'))
Assert-R2Case 'R2_CE8b_stale_group_pair_hides_burst' $s 'gap=true'
$s = New-State
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' 100), (D-Talk '사라지지 않은 마지막 기준 안내입니다' '9:01' 160))
Step-State $s @((D-Talk '사라지지 않은 마지막 기준 안내입니다' '9:01' 160), (D-Talk '장소가 어디인가요?' '9:02' 200 '홍길동'))
Assert-R2Case 'R2_CTRL8_adjacent_group_anchor' $s 'gap=false, candidates=1'
# R2-CE9: deletion alignment ending on a stale group, then a big gap.
$s = New-State
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' 100), (D-Talk '사라지는 마지막 기준 글입니다' '9:01' 160))
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' -3060), (D-Deleted -3020), (D-Talk '장소가 어디인가요?' '9:02' 200 '홍길동'))
Assert-R2Case 'R2_CE9_stale_group_deleted_hides_burst' $s 'gap=true'
$s = New-State
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' 100), (D-Talk '고칠 마지막 기준 글입니다' '9:01' 160))
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' -3060), (D-Talk '고친 마지막 기준 글입니다' '9:01' -3020 -Edited), (D-Talk '장소가 어디인가요?' '9:02' 200 '홍길동'))
Assert-R2Case 'R2_CE9b_stale_group_edited_hides_burst' $s 'gap=true'

# R2-FA: false alarm. Edited message directly below deleted / notice line / unreadable / attachment.
$s = New-State
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Talk '고칠 마지막 글입니다' '9:01' 140))
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Talk '고친 마지막 글입니다' '9:01' 140 -Edited))
Assert-R2Case 'R2_FA0_edit_after_message_control' $s 'gap=false, changed=true'
$s = New-State
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Deleted 140), (D-Talk '고칠 마지막 글입니다' '9:01' 180))
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Deleted 140), (D-Talk '고친 마지막 글입니다' '9:01' 180 -Edited))
Assert-R2Case 'R2_FA1_edit_after_deleted' $s 'gap=false (observe false alarm)'
$s = New-State
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Board 140), (D-Talk '고칠 마지막 글입니다' '9:01' 196))
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Board 140), (D-Talk '고친 마지막 글입니다' '9:01' 196 -Edited))
Assert-R2Case 'R2_FA2_edit_after_notice_line' $s 'gap=false (observe false alarm)'
$s = New-State
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Message '확인되지 않은 첨부, 오전 9:00' @() 140), (D-Talk '고칠 마지막 글입니다' '9:01' 180))
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Message '확인되지 않은 첨부, 오전 9:00' @() 140), (D-Talk '고친 마지막 글입니다' '9:01' 180 -Edited))
Assert-R2Case 'R2_FA3_edit_after_unreadable' $s 'gap=false (observe false alarm)'
$s = New-State
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-File '9:00' 140), (D-Talk '고칠 마지막 글입니다' '9:01' 180))
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-File '9:00' 140), (D-Talk '고친 마지막 글입니다' '9:01' 180 -Edited))
Assert-R2Case 'R2_FA4_edit_after_attachment' $s 'gap=false (observe false alarm)'
$s = New-State
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Deleted 140), (D-Talk '고칠 기준 글입니다' '9:01' 180), (D-Talk '마지막으로 남는 안내입니다' '9:01' 220))
Step-State $s @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Deleted 140), (D-Talk '고친 기준 글입니다' '9:01' 180 -Edited), (D-Talk '마지막으로 남는 안내입니다' '9:01' 220), (D-Talk '장소가 어디인가요?' '9:02' 260 '홍길동'))
Assert-R2Case 'R2_FA5_edit_after_deleted_with_last_kept' $s 'gap=false (observe false alarm)'

# R2-CE10: boundary. One single-line fragment (h32) missing gives 7+32+7=46.
$s = New-State
Step-State $s @((D-Talk '이전의 첫 기준 안내입니다' '9:00' 100), (D-Talk '사라지지 않은 마지막 기준 안내입니다' '9:01' 160))
Step-State $s (@(F-Mine '사라지지 않은 마지막 기준 안내입니다' 100 '9:01') + @((D-Talk '장소가 어디인가요?' '9:02' 178 '홍길동')))
Assert-R2Case 'R2_CE10_fragment_gap_46' $s 'gap=true'

# 12. 처음 붙은 묶음에서 멈추지 않고 뒤의 모든 이웃을 확인한다.
foreach ($fragment in @($false, $true)) {
    foreach ($badEdge in @(1, 2, 3)) {
        foreach ($distance in @(-3, -2, -1, 0, 7, 38, 39, 40, 41, 400)) {
            $s = New-State
            Step-State $s @(D-Talk $baseText '9:01' 100)
            $rows = @(Read-View @((D-Talk $baseText '9:01' 100), (D-Talk '첫 새 안내입니다' '9:02' 140), (D-Talk '둘째 새 안내입니다' '9:03' 180), (D-Talk '셋째 새 안내입니다' '9:04' 220)))
            foreach ($row in $rows) { $row.fragment = $fragment }
            for ($n = $badEdge; $n -lt $rows.Count; $n++) { $rows[$n].screen_top += $distance }
            Update-KakaoUiaRoom $s $rows
            $limit = 9; if ($fragment) { $limit = 40 }
            Assert-Frag $s.gap ($distance -lt -2 -or $distance -gt $limit) "모든 이웃 검사: 조각 $fragment, 이웃 $badEdge, 간격 $distance"
            Assert-Frag $s.pending.Count $(if ($distance -ge -2 -and $distance -le $limit) { 3 } else { 0 }) '불확실한 연결에서는 질문 후보를 만들지 않음'
        }
    }
    $s = New-State
    Step-State $s @(D-Talk $baseText '9:01' 100)
    $rows = @(Read-View @(D-Talk $baseText '9:01' 100))
    $rows[0].fragment = $fragment
    $rows[0].screen_top = $null
    Update-KakaoUiaRoom $s $rows
    Assert-Frag $s.gap $false '마지막 기준 행 뒤에 이웃이 없으면 거리 검사할 구간 없음'
    Assert-Frag $s.pending.Count 0 '그대로인 마지막 기준 행은 다시 세지 않음'
}
foreach ($field in @('screen_top', 'screen_height', 'continuity_break_before')) {
    $s = New-State
    Step-State $s @(D-Talk $baseText '9:01' 100)
    $rows = @(Read-View @((D-Talk $baseText '9:01' 100), (D-Talk '첫 새 안내입니다' '9:02' 140), (D-Talk $questionText '9:03' 180 '홍길동')))
    $rows[2].$field = $null
    if ($field -ceq 'continuity_break_before') { $rows[2].$field = $true }
    Update-KakaoUiaRoom $s $rows
    Assert-Frag $s.gap $true '두 번째 새 행의 위치 누락과 모르는 조각 경계도 놓침'
}
# 빈 화면은 기준이 아니다. 다음 화면이 첫 기준이 되며 떨어진 이웃이 있어도 새 글과 후보를 만들지 않는다.
# 실측 화면 맨 위에는 멀리 떨어진 낡은 묶음이 남으므로 첫 기준에서 놓침을 켜면 처음 등록마다 거짓 경보가 된다.
$s = New-State
Update-KakaoUiaRoom $s @()
Assert-Frag $s.started $false '빈 화면은 기준이 아님'
Step-State $s @((D-Talk '새 첫 안내입니다' '9:01' 100), (D-Talk $questionText '9:02' 300 '홍길동'))
Assert-Frag $s.started $true '빈 화면 뒤 첫 정상 화면이 첫 기준'
Assert-Frag @($s.pending).Count 0 '첫 기준 화면은 떨어진 이웃이 있어도 새 글과 후보 없음'
Assert-Frag $s.gap $false '첫 기준 화면은 놓침 경보를 켜지 않음'
# 실제 수집기처럼 빈 자리 목록을 가진 새 상태에서 낡은 묶음이 멀리 떨어져 있어도 첫 기준은 놓침이 아니다.
$s = New-State
$s | Add-Member -NotePropertyName places -NotePropertyValue @() -Force
Step-State $s @((D-Talk '오래된 안내입니다' '8:01' -3000 '홍길동'), (D-Talk $baseText '9:01' 100))
Assert-Frag $s.started $true '빈 자리 목록 새 상태의 첫 기준'
Assert-Frag $s.gap $false '첫 기준의 낡은 묶음은 놓침 아님'
Assert-Frag @($s.pending).Count 0 '첫 기준은 새 글 없음'
Step-State $s @((D-Talk '오래된 안내입니다' '8:01' -3000 '홍길동'), (D-Talk $baseText '9:01' 100), (D-Talk '이어진 새 안내입니다' '9:02' 145))
Assert-Frag $s.gap $false '첫 기준 뒤 붙은 새 글은 정상 연결'
Assert-Frag @($s.pending).Count 1 '첫 기준 뒤 붙은 새 글 수집'

# 앞 행을 이미 관측한 경우만 불확실한 변경으로 남긴다. 처음 본 앞 행이면 놓침이다.
foreach ($deleted in @($false, $true)) {
    foreach ($known in @($false, $true)) {
        $s = New-State
        $first = @((D-Talk $baseText '9:00' 100))
        if ($known) { $first += D-Message '확인되지 않은 첨부, 오전 9:00' @() 140 }
        $first += D-Talk '고칠 마지막 글입니다' '9:01' 180
        Step-State $s $first
        $tail = D-Talk '고친 마지막 글입니다' '9:01' 180 -Edited
        if ($deleted) { $tail = D-Deleted 180 }
        Step-State $s @((D-Talk $baseText '9:00' 100), (D-Message '확인되지 않은 첨부, 오전 9:00' @() 140), $tail)
        Assert-Frag $s.gap (-not $known) '수정과 삭제의 읽기 불가 앞 행은 이전 관측 여부로 구분'
        Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count ([int](-not $known)) '처음 본 읽기 불가 행만 한 번 알림'
        if ($known) {
            Assert-Frag $s.changed $true '관측된 읽기 불가 앞 행이면 옛 후보 무효화'
            Assert-Frag $s.pending.Count 0 '확정하지 못한 수정이나 삭제 본문은 수집하지 않음'
        }
        Step-State $s @((D-Talk $baseText '9:00' 100), (D-Message '확인되지 않은 첨부, 오전 9:00' @() 140), $tail)
        Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count ([int](-not $known)) '다시 관측한 읽기 불가 행은 더 세지 않음'
    }
}
# 13. 원문 칸의 표시가 무엇이든 구조를 못 확인한 답장은 읽지 않는다.
foreach ($prefix in @('', '홍길동, ')) {
    foreach ($originalMark in @('원본 메시지, 원문 예시', '사진', '파일', '확인하지 못한 원문 표시', '')) {
        foreach ($body in @($questionText, "첫 줄`n장소가 어디인가요?")) {
            $name = $prefix + '답장, ' + $body + ', 나에게 답장, ' + $originalMark + ', 오전 9:03'
            $r = @(Read-View @(D-Message $name @(F-Body $body 200 -Left 1060 -Width 230) 200))[0]
            Assert-Frag $r.screen_kind 'unreadable' '원문 표시와 무관하게 답장 이름 구조 확인'
            Assert-Frag $r.unreadable_reason 'reply_unrecognized' '원문 표시가 달라도 답장 구조 누락 이유'
        }
    }
}
foreach ($sender in @('답장', '홍길동, 답장', '홍길동，표시')) {
    $r = @(Read-View @(D-Talk $questionText '9:03' 200 $sender))[0]
    Assert-Frag $r.screen_kind 'unreadable' '모호한 보낸 사람은 일반 질문으로 읽지 않음'
    $r = @(Read-View @(F-Other $sender $questionText 200 '9:03'))[0]
    Assert-Frag $r.screen_kind 'unreadable' '조각에서도 모호한 보낸 사람은 읽지 않음'
}
$r = @(Read-View @(D-Reply '답장, 답장, 장소가 어디인가요?, 나에게 답장, 원본 메시지, 앞선 안내 글, 오전 9:03' $questionText -Top 200))[0]
Assert-Frag $r.screen_kind 'unreadable' '하위 답장 띠가 있어도 보낸 사람이 답장이면 읽지 않음'
# 14. 배율과 무관한 이웃 종류별 고정 상한, 좌표를 따로 반올림한 오차.
foreach ($scale in @(1.0, 1.25, 1.5)) {
    foreach ($rounded in @($false, $true)) {
        foreach ($decimalInput in @($false, $true)) {
            foreach ($kind in @('bundles', 'left_fragment', 'right_fragment')) {
                $maximum = 7.0; if ($kind -cne 'bundles') { $maximum = 38.0 }
                foreach ($distance in @(-3.0, -2.0, -1.0, 0.0, (5 * $scale), (7 * $scale), (38 * $scale), (39 * $scale), (40 * $scale), (46 * $scale), ($maximum + 2), ($maximum + 3))) {
                    $s = New-State
                    Step-State $s @(D-Talk $baseText '9:01' 100)
                    $rows = @(Read-View @((D-Talk $baseText '9:01' 100), (D-Talk $questionText '9:02' 140 '홍길동')))
                    $rows[0].screen_top = 100.0 * $scale
                    $rows[0].screen_height = 39.0 * $scale
                    $rows[1].screen_top = 139.0 * $scale + $distance
                    $rows[1].screen_height = 39.0 * $scale
                    if ($kind -ceq 'left_fragment') { $rows[0].fragment = $true }
                    if ($kind -ceq 'right_fragment') { $rows[1].fragment = $true }
                    if ($rounded) {
                        foreach ($row in $rows) {
                            $row.screen_top = [Math]::Round([double]$row.screen_top, 0, [MidpointRounding]::AwayFromZero)
                            $row.screen_height = [Math]::Round([double]$row.screen_height, 0, [MidpointRounding]::AwayFromZero)
                        }
                    }
                    $dpi = [double]$scale
                    if ($decimalInput) {
                        $dpi = [decimal]$scale
                        foreach ($row in $rows) { $row.screen_top = [decimal]$row.screen_top; $row.screen_height = [decimal]$row.screen_height }
                    }
                    $actualDistance = [double]$rows[1].screen_top - ([double]$rows[0].screen_top + [double]$rows[0].screen_height)
                    Update-KakaoUiaRoom $s $rows -ScreenScale $dpi
                    Assert-Frag $s.screen_scale_effective 1.0 '좌표와 창 배율에 관계없이 실효 배율 100%'
                    $expectedGap = $actualDistance -lt -2 -or $actualDistance -gt ($maximum + 2)
                    Assert-Frag $s.gap $expectedGap "배율 $scale, 반올림 $rounded, decimal $decimalInput, 이웃 $kind, 간격 $distance"
                    Assert-Frag $s.pending.Count $(if ($expectedGap) { 0 } else { 1 }) '묶음 구멍과 조각 구멍은 후보 0'
                }
            }
        }
    }
}
# 7차 반례: DPI만 커지고 좌표는 100%이며 묶음 높이가 60이어도 상한은 늘지 않는다.
foreach ($dpi in @($null, [decimal]1.0, [decimal]1.25, [decimal]1.5)) {
    foreach ($height in @(39, 60)) {
        foreach ($fragment in @($false, $true)) {
            foreach ($distance in @(0, 5, 39, 40, 46)) {
                $s = New-State
                Step-State $s @(D-Talk $baseText '9:01' 100)
                $rows = @(Read-View @((D-Talk $baseText '9:01' 100), (D-Talk $questionText '9:02' 140 '홍길동')))
                $rows[0].screen_height = [decimal]$height
                $rows[1].screen_height = [decimal]$height
                $rows[0].fragment = $fragment
                $rows[1].screen_top = [decimal](100 + $height + $distance)
                # 옛 행 필드나 상태에 큰 실효 배율이 있어도 판정에 쓰지 않는다.
                $rows[1] | Add-Member -NotePropertyName screen_scale_effective -NotePropertyValue ([decimal]1.5) -Force
                $s | Add-Member -NotePropertyName screen_scale_effective -NotePropertyValue ([decimal]1.5) -Force
                Update-KakaoUiaRoom $s $rows -ScreenScale $dpi
                Assert-Frag $s.screen_scale_effective 1.0 '실효 배율은 항상 100%'
                $expectedGap = $distance -gt 9; if ($fragment) { $expectedGap = $distance -gt 40 }
                Assert-Frag $s.gap $expectedGap "DPI $dpi, 높이 $height, 조각 $fragment, 간격 $distance"
                Assert-Frag $s.pending.Count $(if ($expectedGap) { 0 } else { 1 }) '빠진 글은 후보로 남기지 않음'
            }
        }
    }
}
# 38점 정상 조각 간격도 확대 좌표에서 40점을 넘으면 놓침이다(안전 쪽의 알려진 한계).
foreach ($dpi in @([decimal]1.25, [decimal]1.5)) {
    foreach ($rounded in @($false, $true)) {
        $s = New-State
        Step-State $s @(D-Talk $baseText '9:01' 100)
        $rows = @(Read-View @((D-Talk $baseText '9:01' 100), (D-Talk $questionText '9:02' 140 '홍길동')))
        $rows[0].fragment = $true
        $rows[0].screen_top = [decimal](100.0 * [double]$dpi)
        $rows[0].screen_height = [decimal](39.0 * [double]$dpi)
        $rows[1].screen_top = [decimal](177.0 * [double]$dpi)
        $rows[1].screen_height = [decimal](39.0 * [double]$dpi)
        if ($rounded) {
            foreach ($row in $rows) {
                $row.screen_top = [decimal][Math]::Round([double]$row.screen_top, 0, [MidpointRounding]::AwayFromZero)
                $row.screen_height = [decimal][Math]::Round([double]$row.screen_height, 0, [MidpointRounding]::AwayFromZero)
            }
        }
        Update-KakaoUiaRoom $s $rows -ScreenScale $dpi
        Assert-Frag $s.gap $true '확대한 정상 조각 간격도 40을 넘으면 놓침'
        Assert-Frag $s.pending.Count 0 '확인하지 못한 연결은 후보 없음'
    }
}
. (Join-Path $source 'adapters/uia/versions.ps1')
Assert-Frag (Get-KakaoUiaScaleNotice 1.0) $null '100% 배율은 추가 안내 없음'
Assert-Frag (Get-KakaoUiaScaleNotice 1.25 '담당 부서') '확인하지 않은 화면 배율 125% — 긴 글 뒤 놓친 구간 안내가 더 자주 날 수 있습니다. 잦으면 담당 부서에게 알려 주세요' '확인하지 않은 배율 안내'
Assert-Frag (Get-KakaoUiaScaleNotice $null '담당 부서') '확인하지 않은 화면 배율 모름 — 긴 글 뒤 놓친 구간 안내가 더 자주 날 수 있습니다. 잦으면 담당 부서에게 알려 주세요' '배율 읽기 실패 안내'
Assert-Frag (Get-KakaoUiaScaleNotice ([decimal]1.25) '담당 부서') '확인하지 않은 화면 배율 125% — 긴 글 뒤 놓친 구간 안내가 더 자주 날 수 있습니다. 잦으면 담당 부서에게 알려 주세요' 'Windows PowerShell 5.1의 JSON 소수(decimal) 배율 안내'
Assert-Frag (Get-KakaoUiaScaleNotice ([decimal]1.0)) $null 'JSON 소수(decimal) 100% 배율은 추가 안내 없음'
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    Assert-Frag (Get-KakaoUiaScreenScale ([IntPtr]::Zero)) $null '맥에서 배율 읽기는 실패하지 않고 모름'
}

# 15. 화면 끝의 모르는 조각과 본문 없는 머리는 한 번만 센다. 중간 경계는 계속 놓침이다.
foreach ($headerOnly in @('unknown', 'profile_name', 'profile')) {
    $s = New-State
    Step-State $s @(D-Talk $baseText '9:01' 100)
    $tail = @(F-Group 'ChatLogContentSticker_QMLTYPE_1' @() 146 90)
    if ($headerOnly -ceq 'profile_name') { $tail = @(F-Profile 146) + @(F-Name '홍길동' 146) }
    if ($headerOnly -ceq 'profile') { $tail = @(F-Profile 146) }
    $view = @((D-Talk $baseText '9:01' 100)) + $tail
    Step-State $s $view
    Assert-Frag $s.gap $false '끝 조각 높이 0도 거짓 놓침 경보 없음'
    Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '끝 조각 읽지 못한 글 한 건'
    Assert-Frag $s.pending[0].unreadable_reason 'fragment_without_body' '끝 조각은 본문을 추측하지 않음'
    $s.pending = @()
    Step-State $s $view
    Assert-Frag $s.pending.Count 0 '같은 끝 조각을 다시 세지 않음'
    if ($headerOnly -ceq 'unknown') {
        Step-State $s @((D-Talk $baseText '9:01' 100), (D-Talk '다음에 온 별도 안내입니다' '9:02' 140), (F-Group 'ChatLogContentSticker_QMLTYPE_1' @() 186 90))
        Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '새 기준 글 뒤의 별도 끝 조각은 새로 알림'
    } else {
        Step-State $s ($view + @(D-Talk $questionText '9:02' 190 '홍길동'))
        Assert-Frag $s.gap $true '머리 조각 아래에 새 행이 오면 놓침 유지'
    }
}
$s = New-State
Step-State $s @(D-Talk $baseText '9:01' 100)
Step-State $s @((D-Talk $baseText '9:01' 100), (F-Group 'ChatLogContentSticker_QMLTYPE_1' @() 140 40), (D-Talk $questionText '9:02' 180 '홍길동'))
Assert-Frag $s.gap $true '중간 모르는 조각은 놓침 유지'

# 16. 본문을 확정하지 못한 수정은 방별 변경 안내 한 건으로 남긴다.
foreach ($mode in @('last', 'overlap', 'date')) {
    $s = New-State
    $first = @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Message '확인되지 않은 첨부, 오전 9:00' @() 140), (D-Talk '모임은 10시입니다' '9:01' 180))
    $next = @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Message '확인되지 않은 첨부, 오전 9:00' @() 140), (D-Talk '모임은 11시로 바뀌었습니다' '9:01' 180 -Edited))
    if ($mode -ceq 'overlap') {
        $first += D-Talk '마지막으로 남는 안내입니다' '9:01' 220
        $next += D-Talk '마지막으로 남는 안내입니다' '9:01' 220
    } elseif ($mode -ceq 'date') {
        $first = @((D-Talk '앞쪽 기준 안내입니다' '9:00' 100), (D-Talk '모임은 10시입니다' '9:01' 140), (D-Talk '마지막으로 남는 안내입니다' '9:01' 180))
        $next = @((D-Talk '앞쪽 기준 안내입니다' '9:00' 60), (D-Message '날짜 2026년 12월 6일 일요일' @(New-Node 3 '2026년 12월 6일 일요일') 100), (D-Talk '모임은 11시로 바뀌었습니다' '9:01' 140 -Edited), (D-Talk '마지막으로 남는 안내입니다' '9:01' 180))
    }
    Step-State $s $first
    Step-State $s $next
    Assert-Frag $s.changed_unconfirmed_count 1 "확정하지 못한 수정 안내 $mode"
    Assert-Frag $s.pending.Count 0 '확정하지 못한 본문은 남기지 않음'
    Step-State $s $next
    Assert-Frag $s.changed_unconfirmed_count 1 '같은 화면의 변경 안내는 누적하지 않음'
}


# 17. R5: 기준 없는 첫 화면은 안내만 남긴다. 첫 정상 화면도 후보가 아닌 기준이다.
function D-TalkH { param([string]$Body, [string]$Clock, [double]$Top, [double]$Height, [string]$Sender = '')
    $parts = @(); if ($Sender) { $parts += $Sender }; $parts += $Body; $parts += '읽지 않음 1'; $parts += "오전 $Clock"
    D-Message ($parts -join ', ') @((F-Body $Body $Top), (New-Node 3 "오전 $Clock")) $Top $Height }
function D-OtherFolded { param([string]$Sender, [string]$Prefix, [string]$Clock, [double]$Top, [double]$Height = 126)
    D-Message "$Sender, $Prefix, 오전 $Clock" @((F-Body ($Prefix + '...') $Top -Left 1060 -Width 243 -Height 66), (New-Node 3 '전체보기' -Invoke)) $Top $Height }
# 같은 글의 조각 모양: 프로필, 이름, 본문, 전체보기, 시각.
function F-OtherFolded { param([string]$Sender, [string]$Prefix, [string]$Clock, [double]$Top)
    F-Profile $Top; F-Name $Sender $Top
    F-Body ($Prefix + '...') ($Top + 22) -Left 1060 -Width 243 -Height 66
    New-Node 3 '전체보기' 'BaseText_QMLTYPE_1' '' @() ($Top + 70) 1070 50 15
    F-Time $Clock ($Top + 75) }


foreach ($mode in @('unreadable', 'deleted', 'empty', 'legacy', 'resume')) {
    $s = New-State
    if ($mode -ceq 'legacy') { $s.started = $true }
    if ($mode -ceq 'resume') { $s.gap = $false; $s.floor = $now.AddHours(-2).ToString('o') }
    $first = @((D-OtherFolded '홍길동' '합성 접힌 안내 앞부분' '9:30' 200))
    if ($mode -ceq 'deleted') { $first = @((D-Deleted 300)) }
    if ($mode -ceq 'empty') { $first = @() }
    Step-State $s $first
    Assert-Frag $s.started $false "읽은 기준 없는 시작은 보류 $mode"
    Assert-Frag @($s.pending | Where-Object { $_.screen_kind -cne 'unreadable' }).Count 0 '기준 전 정상 발신 후보 없음'
    $expectedUnreadable = [int]($mode -cnotin @('deleted', 'empty'))
    Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count $expectedUnreadable '기준 없어도 읽지 못한 글은 알림'
    $s.pending = @()
    Step-State $s $first
    Assert-Frag $s.pending.Count 0 '기준 없는 같은 화면은 다시 세지 않음'
    Step-State $s @((D-TalkH '장소가 어디인가요' '8:10' 100 45 '김영희'), (D-OtherFolded '홍길동' '합성 접힌 안내 앞부분' '9:30' 145))
    Assert-Frag $s.started $true '처음 읽은 정상 글로 기준 시작'
    Assert-Frag $s.pending.Count 0 '처음 읽힌 옛 질문도 기준만 됨'
}
$s = New-State
Step-State $s @((D-OtherFolded '홍길동' '합성 접힌 안내 앞부분' '9:30' 155))
$s.pending = @()
$baseline = @((D-OtherFolded '홍길동' '합성 접힌 안내 앞부분' '9:30' 155), (D-TalkH '장소가 어디인가요' '9:40' 281 45 '김영희'))
Step-State $s $baseline
Assert-Frag $s.pending.Count 0 'E1c 첫 정상 글도 기준만 됨'
Step-State $s ($baseline + @(D-TalkH '다음 준비물도 알려 주세요' '9:41' 326 45 '김영희'))
Assert-Frag $s.pending.Count 1 'E1c 기준 뒤 진짜 새 글 수집'
Assert-Frag (Test-KakaoDraftOnly $s.pending[0]) $false 'E1c 기준 뒤 정상 질문은 후보 가능'

# 같은 기준, 순서, 분과 호환되는 종류를 일대일로 맞춘다. 새 행 하나가 더 생기면 한 건 더 센다.
foreach ($extra in @($false, $true)) {
    $s = New-State
    Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45))
    $view = @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '합성 접힌 긴 안내입니다' '9:02' 145))
    Step-State $s $view
    Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 'B1 새 읽기 불가 한 건'
    $s.pending = @()
    # 저장과 다시 읽기(소수 좌표는 decimal) 뒤에도 새 필드가 유지된다.
    $s = $s | ConvertTo-Json -Depth 8 | ConvertFrom-Json
    Step-State $s $view
    Assert-Frag $s.pending.Count 0 'B1 같은 묶음 다시 세지 않음'
    $s.pending = @()
    $next = @(F-Mine '오늘 일정 안내 드립니다' -200 '9:01') + @(F-OtherFolded '홍길동' '합성 접힌 긴 안내입니다' '9:02' -161)
    $newTop = -40
    if ($extra) {
        $next += F-OtherFolded '홍길동' '진짜 새로 온 별도 긴 글입니다' '9:02' -55
        $newTop = 66
    }
    $next += D-Folded '내가 길게 쓴 합성 안내 앞부분' '9:03' $newTop
    Step-State $s $next
    Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count ([int]$extra) 'B1 모양 변화는 제외하고 같은 분에 더 온 새 글은 셈'
    Assert-Frag (Get-KakaoField $s 'unreadable_repeat_possible' $false) $true '모양이 바뀐 글은 건수 대신 같은 글일 수 있다는 안내'
    Assert-Frag $s.gap $false 'B1 연속성 판정 유지'
    $s.pending = @()
    Step-State $s $next
    Assert-Frag $s.pending.Count 0 '조각으로 바뀐 뒤 반복도 중복 없음'
}
# 다른 분, 다른 사유, 확인한 보낸 쪽이 다르면 처음 보는 행을 숨기지 않는다.
$before = [pscustomobject]@{id='old';anchor='base';ordinal=1;unique=$true;tail=$true;minute='2026-12-06T09:02';sender='sender-a';family='folded';unreadable=$true}
foreach ($different in @('minute','sender','family','ordinal','anchor')) {
    $after = $before.PSObject.Copy(); $after.id = 'new'
    $after | Add-Member -NotePropertyName index -NotePropertyValue 1
    if ($different -ceq 'ordinal') { $after.ordinal = 2 } else { $after.$different = 'different' }
    Assert-Frag (Find-KakaoUiaRepeatedUnreadable @($before) @($after)).Count 0 "다른 행은 숨기지 않음 $different"
}
# 직전 기준보다 위였던 모르는 행은 모양이 바뀐 새 행의 중복 근거가 아니다.
$old = $before.PSObject.Copy(); $old.tail = $false
$after = $before.PSObject.Copy(); $after.id = 'new'
$after | Add-Member -NotePropertyName index -NotePropertyValue 1
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @($old) @($after)).Count 0 '직전 기준 위의 옛 행으로 새 읽기 불가를 숨기지 않음'
# 같은 분의 같은 모양이라도 기준 글 뒤 새 자리에 더해졌으면 한 건 더 알린다.
$s = New-State
$view = @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '합성 접힌 긴 안내입니다' '9:02' 145))
Step-State $s @($view[0]); Step-State $s $view; $s.pending = @()
$next = $view + @(D-OtherFolded '홍길동' '합성 접힌 긴 안내입니다' '9:02' 271)
Step-State $s $next
Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '같은 분 같은 모양 두 번째 행도 새로 셈'
$s.pending = @()
Step-State $s ($next + @(D-TalkH '두 번째 기준 안내입니다' '9:02' 397 45))
$s.pending = @()
Step-State $s ($next + @((D-TalkH '두 번째 기준 안내입니다' '9:02' 397 45), (D-OtherFolded '홍길동' '합성 접힌 긴 안내입니다' '9:02' 442)))
Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '같은 분 같은 모양도 새 기준 뒤 새 글은 숨기지 않음'
# 옛 버전에서 잘못 남긴 기준 없는 정상 대기 글도 발신 후보가 되지 않는다.
$s = New-State; $s.started = $true
$s.pending = @(New-KakaoUiaPending @(Read-View @(D-TalkH '장소가 어디인가요' '8:10' 100 45 '김영희'))[0] ([DateTimeOffset]::UtcNow.ToString('o')) $false)
Step-State $s @()
Assert-Frag (Test-KakaoDraftOnly $s.pending[0]) $true '옛 빈 기준 상태의 정상 대기 글도 후보 아님'
# P1: 마지막 사진 기준을 잃는 놓침은 남기되 사진 자체를 새 읽기 불가로 세지 않는다.
foreach ($keptLast in @($false, $true)) {
    $s = New-State
    Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45))
    $view = @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-Message '사진, 묶어보내기 3장, 읽지 않음 1, 오전 9:02' @(F-Images 145) 145 260))
    if ($keptLast) { $view += D-TalkH '사진 올렸습니다 확인해 주세요' '9:02' 405 39 }
    Step-State $s $view; $s.pending = @()
    $next = @(F-Mine '오늘 일정 안내 드립니다' -330 '9:01') + @(F-Images -291) + @(F-One -60) + @(F-Time '9:02' -58)
    if ($keptLast) {
        $next = @(F-Mine '오늘 일정 안내 드립니다' -369 '9:01') + @(F-Images -330) + @(F-Mine '사진 올렸습니다 확인해 주세요' -73 '9:02')
    }
    $next += D-Folded '내가 길게 쓴 합성 안내 앞부분' '9:03' -34
    Step-State $s $next
    Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 0 'P1 사진 조각을 새 읽기 불가로 다시 세지 않음'
    Assert-Frag $s.gap (-not $keptLast) 'P1 기준 상실은 놓침, P1c는 정상 연결'
}

# 18. R6: 앞 화면 맨 위의 같은 모양 조각 때문에 기준 글 뒤에 새로 온 읽지 못한 글을 숨기지 않는다.
function F-ImagesT { param([double]$Top, [string]$Clock = '') $n = @(F-Images $Top); $n += F-One ($Top + 230); if ($Clock) { $n += F-Time $Clock ($Top + 232) }; $n }
function Unr { param($s) @($s.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count }
$repeatNotice = 'unreadable_repeat_possible'
foreach ($case in @('C1', 'C1t', 'C1c', 'C1legacy')) {
    $s = New-State
    $n = @()
    if ($case -ceq 'C1t') { $n += F-ImagesT -150 '9:02'; $n += D-TalkH '네 확인했습니다' '9:02' 100 45 '김영희' }
    elseif ($case -ceq 'C1c') { $n += D-TalkH '사진 정리했습니다' '9:02' 100 45 }
    else { $n += F-ImagesT -150; $n += D-TalkH '사진 정리했습니다' '9:02' 100 45 }
    Step-State $s $n
    $s.pending = @()
    if ($case -ceq 'C1legacy') {
        # 기록 필드가 없는 옛 상태는 꼬리 기록만 쓴다. 꼬리가 아닌 맨 위 조각은 중복 근거가 아니다.
        $s.PSObject.Properties.Remove('unreadable_places')
        $s.PSObject.Properties.Remove('unreadable_observed')
    }
    $n = @()
    if ($case -ceq 'C1t') { $n += F-Other '김영희' '네 확인했습니다' -380 '9:02'; $n += F-ImagesT -305 '9:02'; $n += D-Folded '내가 이어서 길게 쓴 안내입니다' '9:03' -40 }
    else { $n += F-Mine '사진 정리했습니다' -330 '9:02'; $n += F-ImagesT -291; $n += D-Folded '내가 이어서 길게 쓴 안내입니다' '9:03' -34 }
    Step-State $s $n
    Assert-Frag (Unr $s) 1 "R6 $case 기준 글 뒤에 새로 온 사진 조각은 한 건으로 셈"
    Assert-Frag $s.gap $false "R6 $case 연속성 판정 유지"
    Assert-Frag (Get-KakaoField $s $repeatNotice $false) $false "R6 $case 새 글을 같은 글일 수 있다고 안내하지 않음"
    $s.pending = @()
    Step-State $s $n
    Assert-Frag (Unr $s) 0 "R6 $case 같은 화면 다시 읽어도 다시 세지 않음"
}
# 기록 필드가 없는 옛 상태라도 마지막 기준 글 뒤에서 이미 알린 행은 다시 세지 않는다(8차와 같음).
$s = New-State
Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45))
$view = @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '합성 접힌 긴 안내입니다' '9:02' 145))
Step-State $s $view
Assert-Frag (Unr $s) 1 '옛 상태 준비 새 읽기 불가 한 건'
$s.pending = @()
$s.PSObject.Properties.Remove('unreadable_places'); $s.PSObject.Properties.Remove('unreadable_observed')
Step-State $s $view
Assert-Frag (Unr $s) 0 '옛 상태의 꼬리 기록은 같은 행을 다시 세지 않음'
# 안내 문구: 같은 글이거나 고쳐진 글일 수 있다.
$s = New-State
Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45))
Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 145))
$s.pending = @()
# C2: 같은 모양으로 고쳐져 이름에 수정됨이 붙고 앞부분이 바뀜. 건수는 늘리지 않고 안내만 한다.
Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-Message '홍길동, 회의 자료를 다시 정리했습니다 바뀐 곳, 수정됨, 오전 9:02' @((F-Body '회의 자료를 다시 정리했습니다 바뀐 곳...' 145 -Left 1060 -Width 243 -Height 66 -Edited), (New-Node 3 '전체보기' -Invoke)) 145 126))
Assert-Frag (Unr $s) 0 'R6 C2 고쳐진 같은 자리 글은 건수를 늘리지 않음'
Assert-Frag (Get-KakaoField $s $repeatNotice $false) $true 'R6 C2 고쳐졌을 수 있다는 안내 표시'
# C3: 앞 글이 사라지고 같은 자리에 같은 종류의 다른 글이 보임.
$s = New-State
Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45))
Step-State $s @((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 145))
$s.pending = @()
$n = @(); $n += F-Mine '오늘 일정 안내 드립니다' -200 '9:01'; $n += F-OtherFolded '홍길동' '두 번째 자료도 길게 올립니다 확인' '9:02' -161; $n += D-Folded '내가 길게 쓴 공지 앞부분입니다' '9:03' -40
Step-State $s $n
Assert-Frag (Get-KakaoField $s $repeatNotice $false) $true 'R6 C3 같은 자리의 다른 글도 같은 문구로 안내'
# C4: 기준을 기다리는 동안 알린 읽지 못한 글 아래에 같은 종류가 하나 더 오면 한 건 더 센다.
$s = New-State
Step-State $s @(F-ImagesT 200)
Assert-Frag (Unr $s) 1 'R6 C4 첫 읽지 못한 글'
$s.pending = @()
Step-State $s (@(F-ImagesT 120) + @(F-ImagesT 380))
Assert-Frag (Unr $s) 1 'R6 C4 기준 대기 중 같은 종류가 하나 더 오면 한 건 더 셈'
# 비교 규칙: 직전 기준 글 뒤의 같은 기준 글(빈 값은 빈 값하고만 같음)에서만 같은 행으로 본다.
function New-Obs { param([string]$Id, $Anchor, [bool]$Tail = $true, [bool]$Legacy = $false, [int]$Index = 0, [int]$Ordinal = 1)
    $o = [pscustomobject]@{ index = $Index; id = $Id; anchor = $Anchor; ordinal = $Ordinal; unique = $true; minute = $null; sender = $null; family = 'images'; unreadable = $true; tail = $Tail; last_attachment = $false }
    if ($Legacy) { $o = [pscustomobject]@{ index = $Index; id = $Id; unreadable = $true; unique = $false; tail = $true; legacy = $true } }
    $o }
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a') @(New-Obs 'x' 'a')).Count 1 '같은 기준 뒤 같은 행은 같은 행'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a' $false) @(New-Obs 'x' 'a')).Count 0 '직전 기준 위의 같은 식별값은 새 행을 숨기지 않음'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' '') @(New-Obs 'x' 'a')).Count 0 '빈 기준 글은 다른 기준 글과 같지 않음(앞이 빔)'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a') @(New-Obs 'x' '')).Count 0 '빈 기준 글은 다른 기준 글과 같지 않음(뒤가 빔)'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' '') @(New-Obs 'x' '')).Count 1 '빈 기준 글은 빈 기준 글하고만 같음'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' $null -Legacy $true) @(New-Obs 'x' 'a')).Count 1 '기준 글을 기록하지 않은 옛 꼬리 기록은 식별값으로 맞춤'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a') @((New-Obs 'x' 'a' $true $false 0), (New-Obs 'x' 'a' $true $false 1))).Count 1 '같은 식별값이 하나 더 오면 한 건은 새 행'
# 놓침 읽기('place')만 꼬리가 아닌 같은 자리(같은 기준 글, 같은 순서, 유일한 기준)의 행을 같은 행으로 본다.
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a' $false) @(New-Obs 'x' 'a') 'tail').Count 0 '연결이 확인된 읽기는 꼬리가 아닌 행을 같은 행으로 보지 않음'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a' $false) @(New-Obs 'x' 'a') 'place').Count 1 '놓침 읽기는 같은 기준 글 뒤 같은 순서의 행을 같은 행으로 봄'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' '' $false) @(New-Obs 'x' '') 'place').Count 0 '놓침 읽기도 기준 글이 빈 꼬리 아닌 행은 새 행'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a' $false) @(New-Obs 'x' 'a' $true $false 0 2) 'place').Count 0 '놓침 읽기도 순서가 다르면 새 행'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a' $false) @(New-Obs 'x' 'b') 'place').Count 0 '놓침 읽기도 기준 글이 다르면 새 행'

# 19. R7: 직전 마지막 기준 글이 수정되거나 삭제 표시로 바뀌어도, 그 자리 바로 뒤에 이미 알린 읽지 못한 글은 같은 자리다.
# 읽을 수 있는 글이 하나도 없는 읽기(재개 직후 등)에서는 행이 모두 앞 기준 글 뒤에 있다. 앞에 알리지 않은 행은 어느 경로에서나 센다.
$r7a = { D-TalkH '오늘 일정 안내 드립니다' '9:00' 100 45 }
$r7b = { D-TalkH '모임은 열 시에 시작합니다' '9:01' 145 45 }
$r7u1 = { D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 190 }
$r7u2 = { D-OtherFolded '홍길동' '새 자료도 길게 올렸습니다 확인해 주세요' '9:02' 316 }
$r7u1same = { D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 316 }
$r7edit = { D-Talk '모임은 열한 시에 시작합니다' '9:01' 145 -Edited }
function New-R7State { param([switch]$Legacy)
    $s = New-State
    Step-State $s @((& $r7a), (& $r7b))
    Step-State $s @((& $r7a), (& $r7b), (& $r7u1))
    Assert-Frag (Unr $s) 1 'R7 준비 읽지 못한 글 한 건을 알림'
    $s.pending = @()
    if ($Legacy) { $s.PSObject.Properties.Remove('unreadable_places'); $s.PSObject.Properties.Remove('unreadable_observed') }
    return $s
}
function Get-R7Screens { param([string]$Mode)
    if ($Mode -ceq 'edit') { return @{ one = @((& $r7a), (& $r7edit), (& $r7u1)); two = @((& $r7a), (& $r7edit), (& $r7u1), (& $r7u2)); dup = @((& $r7a), (& $r7edit), (& $r7u1), (& $r7u1same)) } }
    return @{ one = @((& $r7a), (D-Deleted 145), (& $r7u1)); two = @((& $r7a), (D-Deleted 145), (& $r7u1), (& $r7u2)); dup = @((& $r7a), (D-Deleted 145), (& $r7u1), (& $r7u1same)) }
}
# 경로: 바뀐 자리 맞추기($change). 수정(E1)과 삭제(E2), 옛 상태, 같은 분에 같은 모양이 하나 더 온 경우.
foreach ($mode in @('edit', 'delete')) {
    foreach ($legacy in @($false, $true)) {
        $tag = "R7 바뀐 자리 $mode legacy=$legacy"
        $screens = Get-R7Screens $mode
        $s = New-R7State -Legacy:$legacy
        Step-State $s $screens.one
        Assert-Frag (Unr $s) 0 "$tag 기준 글이 바뀌어도 이미 알린 읽지 못한 글을 다시 세지 않음"
        Assert-Frag $s.gap $false "$tag 연속성 판정 유지"
        Assert-Frag (Get-KakaoField $s $repeatNotice $false) $false "$tag 확신하는 같은 행은 안내도 붙이지 않음"
        Assert-Frag @($s.pending | Where-Object { $_.screen_kind -cin @('message', 'deleted') }).Count 1 "$tag 수정·삭제 사실은 그대로 남김"
        $s.pending = @()
        Step-State $s $screens.one
        Assert-Frag (Unr $s) 0 "$tag 같은 화면 다시 읽어도 다시 세지 않음"
        $s = New-R7State -Legacy:$legacy
        Step-State $s $screens.two
        Assert-Frag (Unr $s) 1 "$tag 앞에 알리지 않은 새 읽지 못한 글은 한 건으로 셈"
        $s = New-R7State -Legacy:$legacy
        Step-State $s $screens.dup
        Assert-Frag (Unr $s) 1 "$tag 같은 분에 같은 모양이 하나 더 오면 한 건 더 셈"
        Assert-Frag $s.gap $false "$tag 새 행도 연속성 판정 유지"
    }
}
# E3: 수정과 새 질문이 함께 와도 새 질문만 후보이고 읽지 못한 글은 다시 세지 않는다.
$s = New-R7State
Step-State $s @((& $r7a), (& $r7edit), (& $r7u1), (D-TalkH '장소는 어디인가요' '9:05' 316 45 '박민수'))
Assert-Frag (Unr $s) 0 'R7 E3 수정과 새 질문이 함께 와도 읽지 못한 글은 다시 세지 않음'
Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'message' -and $_.message_type -ceq 'user' -and -not (Test-KakaoDraftOnly $_) }).Count 1 'R7 E3 새 질문 후보는 그대로 한 건'
# E5: 접힌 글이 아닌 다른 읽지 못한 글(투표하러 가기 없는 카드)도 같다.
$s = New-State
Step-State $s @((& $r7a), (& $r7b))
Step-State $s @((& $r7a), (& $r7b), (D-Poll '참석 여부' '9:02' 190 -NoPoll))
$first = Unr $s; $s.pending = @()
Step-State $s @((& $r7a), (& $r7edit), (D-Poll '참석 여부' '9:02' 190 -NoPoll))
Assert-Frag ($first - (Unr $s)) $first 'R7 E5 다른 종류의 읽지 못한 글도 기준 글이 바뀌어도 다시 세지 않음'
# 바뀐 자리 경로에서 알린 글의 모양이 묶음에서 조각으로 바뀐 경우: 건수를 늘리지 않고 같은 글일 수 있다는 안내만 한다. 맨 아래 다른 새 글은 그대로 읽는다.
foreach ($mode in @('edit', 'delete')) {
    $s = New-R7State
    $n = @(& $r7a)
    if ($mode -ceq 'edit') { $n += & $r7edit } else { $n += D-Deleted 145 }
    $n += F-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 190
    $n += D-Folded '내가 길게 쓴 합성 안내 앞부분' '9:03' 311
    Step-State $s $n
    Assert-Frag (Unr $s) 0 "R7 바뀐 자리 $mode 알린 글이 조각 모양으로 바뀌어도 건수를 늘리지 않음"
    Assert-Frag (Get-KakaoField $s $repeatNotice $false) $true "R7 바뀐 자리 $mode 모양이 바뀐 글은 같은 글일 수 있다고 안내"
    Assert-Frag $s.gap $false "R7 바뀐 자리 $mode 모양이 바뀌어도 연속성 판정 유지"
}
# 경로: 겹친 구간 맞추기($overlapAlignment). 기준 글은 그대로이고 그 위쪽 글이 수정됨.
$aEdit = { D-Talk '오늘 일정을 바꿔 안내 드립니다' '9:00' 100 -Edited }
$s = New-R7State
Step-State $s @((& $aEdit), (& $r7b), (& $r7u1))
Assert-Frag (Unr $s) 0 'R7 겹친 구간 위쪽이 고쳐져도 기준 글 뒤의 알린 글을 다시 세지 않음'
$s = New-R7State
Step-State $s @((& $aEdit), (& $r7b), (& $r7u1), (& $r7u2))
Assert-Frag (Unr $s) 1 'R7 겹친 구간에서도 앞에 알리지 않은 새 읽지 못한 글은 셈'
# 경로: 정상 이어 읽기. 같은 화면은 다시 세지 않고 같은 분의 같은 모양이 하나 더 오면 셈.
$s = New-R7State
Step-State $s @((& $r7a), (& $r7b), (& $r7u1))
Assert-Frag (Unr $s) 0 'R7 정상 이어 읽기 같은 화면은 다시 세지 않음'
Step-State $s @((& $r7a), (& $r7b), (& $r7u1), (& $r7u1same))
Assert-Frag (Unr $s) 1 'R7 정상 이어 읽기 같은 분의 같은 모양이 하나 더 오면 셈'
# 경로: 놓침 읽기(연결을 확인하지 못함). 같은 기준 글 뒤의 같은 자리는 다시 세지 않고 새 행은 센다.
$farU1 = { D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 400 }
$farU2 = { D-OtherFolded '홍길동' '새 자료도 길게 올렸습니다 확인해 주세요' '9:02' 526 }
$s = New-R7State
Step-State $s @((& $r7a), (& $r7b), (& $farU1))
Assert-Frag $s.gap $true 'R7 놓침 읽기 준비 연결이 끊김'
Assert-Frag (Unr $s) 0 'R7 놓침 읽기도 같은 기준 글 뒤 같은 자리는 다시 세지 않음'
$s = New-R7State
Step-State $s @((& $r7a), (& $r7b), (& $farU1), (& $farU2))
Assert-Frag $s.gap $true 'R7 놓침 읽기 준비 둘째 연결이 끊김'
Assert-Frag (Unr $s) 1 'R7 놓침 읽기에서도 앞에 알리지 않은 행은 센다'
# 경로: 기준 글이 바뀌고 연결도 확인할 수 없으면 같은 자리라고 장담하지 않고 센다(놓침 안내와 함께).
$s = New-R7State
Step-State $s @((& $r7a), (& $r7edit), (& $farU1))
Assert-Frag (Unr $s) 1 'R7 기준 글이 바뀌고 연결이 끊긴 읽기는 같은 자리로 맞추지 못해 셈'
Assert-Frag $s.gap $true 'R7 이 경우는 놓침 안내가 함께 나감'
# 경로: 시작한 상태에서 읽을 글이 하나도 없는 화면. 상태에 남은 마지막 기준 글 뒤에 있는 것으로 보고 다시 세지 않고, 새 행은 센다.
$s = New-R7State
Step-State $s @(& $r7u1)
Assert-Frag (Unr $s) 0 'R7 시작한 상태에서 읽을 글 없는 화면도 이미 알린 행을 다시 세지 않음'
$s = New-R7State
Step-State $s @((& $r7u1), (D-OtherFolded '홍길동' '새 자료도 길게 올렸습니다 확인해 주세요' '9:02' 316))
Assert-Frag (Unr $s) 1 'R7 시작한 상태에서 읽을 글 없는 화면도 앞에 알리지 않은 행은 센다'
# 경로: 재개 직후(시작 안 한 상태) 읽을 글이 없는 화면. 앞서 알린 행은 다시 세지 않고 새 행은 센다.
function New-R7GapState {
    $s = New-State
    Step-State $s @((& $r7a))
    Step-State $s @((D-TalkH '내일 준비물 안내입니다' '9:20' 100 45 '김영희'), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 145))
    Assert-Frag $s.gap $true 'R7 재개 준비 놓침'
    Assert-Frag (Unr $s) 1 'R7 재개 준비 놓침 읽기에서 읽지 못한 글을 알림'
    $s.pending = @(); $s.started = $false
    return $s
}
$s = New-R7GapState
Step-State $s @(D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100)
Assert-Frag (Unr $s) 0 'R7 G1 재개 화면에 읽을 글이 없으면 앞서 알린 읽지 못한 글을 다시 세지 않음'
Assert-Frag $s.started $false 'R7 G1 읽을 글이 없으면 시작하지 않음'
$s.pending = @()
Step-State $s @(D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100)
Assert-Frag (Unr $s) 0 'R7 G1 같은 화면을 다시 읽어도 세지 않음'
$s = New-R7GapState
Step-State $s @((D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100), (D-OtherFolded '홍길동' '새 자료도 길게 올렸습니다 확인해 주세요' '9:21' 226))
Assert-Frag (Unr $s) 1 'R7 G1 재개 화면의 앞에 알리지 않은 행은 센다'
$s = New-R7GapState
Step-State $s @((D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 226))
Assert-Frag (Unr $s) 1 'R7 G1 같은 분의 같은 모양이 하나 더 있으면 한 건 더 셈'
$s = New-R7GapState
Step-State $s @(D-OtherFolded '김영희' '다른 분이 올린 긴 글입니다 확인해 주세요' '9:21' 100)
Assert-Frag (Unr $s) 1 'R7 G1 식별값이 다른 행은 같은 행으로 보지 않음'
# G2: 재개 화면에 읽을 글이 있으면 기준만 잡고 새 글을 만들지 않는다.
$s = New-R7GapState
Step-State $s @((D-TalkH '내일 준비물 안내입니다' '9:20' 100 45 '김영희'), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 145))
Assert-Frag (Unr $s) 0 'R7 G2 재개 화면에 읽을 글이 보이면 읽지 못한 글을 다시 세지 않음'
Assert-Frag $s.started $true 'R7 G2 읽을 글이 보이면 기준으로 시작'
# 비교 규칙: 읽을 글이 하나도 없는 읽기만 기준 글 비교를 건너뛴다. 읽을 글이 있는 화면의 빈 기준 행은 맞추지 않는다(R6 C1).
function Set-Headless { param($Obs, [bool]$Value) $Obs | Add-Member -NotePropertyName headless -NotePropertyValue $Value -Force; $Obs }
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a') @(Set-Headless (New-Obs 'x' '') $true)).Count 1 '읽을 글이 없는 읽기는 앞 꼬리 기록과 식별값으로 맞춤'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a') @(Set-Headless (New-Obs 'x' '') $false)).Count 0 '읽을 글이 있는 화면의 빈 기준 행은 맞추지 않음'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a' $false) @(Set-Headless (New-Obs 'x' '') $true)).Count 0 '읽을 글이 없는 읽기도 꼬리가 아닌 옛 행은 맞추지 않음'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a') @((Set-Headless (New-Obs 'x' '' $true $false 0) $true), (Set-Headless (New-Obs 'x' '' $true $false 1) $true))).Count 1 '읽을 글이 없는 읽기에서 같은 식별값이 하나 더 오면 한 건은 새 행'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Obs 'x' 'a') @(Set-Headless (New-Obs 'y' '') $true)).Count 0 '읽을 글이 없는 읽기는 모양만 같은 다른 식별값을 같은 행으로 보지 않음'
# 바뀐 자리 맞추기로 알려 준 직전 마지막 기준 글의 행과 기준 글.
$places = @([pscustomobject]@{ id = 'a'; kind = 'message' }, [pscustomobject]@{ id = 'b'; kind = 'message' }, [pscustomobject]@{ id = 'd'; kind = 'deleted' }, [pscustomobject]@{ id = 'u'; kind = 'unreadable' })
$aligned = Get-KakaoUiaAlignedAnchor $places ([pscustomobject]@{ end = 5 })
Assert-Frag "$($aligned.row)/$($aligned.anchor)" '4/b' '직전 마지막 기준 글의 자리는 삭제 표시 앞에 있고 그 글의 식별값을 돌려줌'
Assert-Frag ($null -eq (Get-KakaoUiaAlignedAnchor @([pscustomobject]@{ id = 'u'; kind = 'unreadable' }) ([pscustomobject]@{ end = 0 }))) $true '기준 글이 없던 앞 기록은 맞추지 않음'

# 20. R8: 앞 기록과 지금 행을 자리(직전 마지막 기준 글 뒤의 순서, 「읽지 않음」 표시 행은 세지 않음)로 먼저 맞춘다.
# 식별값·분·보낸 쪽·종류는 그 자리의 행이 같은 글인지 확인하는 데만 쓴다. 알린 글의 자리에 삭제 표시가 있으면 그 기록은 그 삭제로 소비된다.
# 그래서 지워진 자리 아래에 같은 분·같은 모양의 다른 글이 와도 새 글로 센다(H). 읽을 글이 없는 화면은 자리를 모르므로 건수 대신 안내한다(G3).
function D-VideoMine { param($Top) D-Message '동영상, 읽지 않음 1, 오전 9:02' @(F-Group 'ChatLogContentVideo_QMLTYPE_1' @() $Top 150 1200 150) $Top 160 }
$r8shapes = [ordered]@{
    folded = { param($t) D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' $t }
    images = { param($t) F-ImagesT $t }
    video = { param($t) D-VideoMine $t }
}
function New-R8State { param([scriptblock]$Shape, [switch]$Legacy)
    $s = New-State
    Step-State $s @((& $r7a), (& $r7b))
    Step-State $s (@((& $r7a), (& $r7b)) + @(& $Shape 190))
    Assert-Frag (Unr $s) 1 'R8 준비 읽지 못한 글 한 건을 알림'
    $s.pending = @()
    if ($Legacy) { $s.PSObject.Properties.Remove('unreadable_places'); $s.PSObject.Properties.Remove('unreadable_observed') }
    return $s
}
function Get-R8Upper { param([string]$Mode)
    if ($Mode -ceq 'edit') { return @((& $r7a), (& $r7edit)) }
    if ($Mode -ceq 'delete') { return @((& $r7a), (D-Deleted 145)) }
    return @((& $r7a), (& $r7b))
}
# H1·H4·H9(정상 이어 읽기), H2·H5·H10(내 마지막 글 수정), H3(내 마지막 글 삭제)와 옛 상태. 대조 C1(지워지기만 함).
foreach ($shapeName in $r8shapes.Keys) {
    $shape = $r8shapes[$shapeName]
    foreach ($mode in @('same', 'edit', 'delete')) {
        foreach ($legacy in @($false, $true)) {
            $tag = "R8 $shapeName $mode legacy=$legacy"
            $view = @(Get-R8Upper $mode) + @(D-Deleted 190) + @(& $shape 235)
            $s = New-R8State $shape -Legacy:$legacy
            Step-State $s $view
            Assert-Frag (Unr $s) 1 "$tag 알린 글이 지워진 자리 아래 같은 모양의 새 글은 한 건으로 셈"
            Assert-Frag $s.gap $false "$tag 연속성 판정 유지"
            Assert-Frag (Get-KakaoField $s $repeatNotice $false) $false "$tag 새 글을 같은 글일 수 있다고 안내하지 않음"
            $deleted = 1; if ($mode -ceq 'delete') { $deleted = 2 }
            Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'deleted' }).Count $deleted "$tag 삭제 표시는 그대로 알림"
            Assert-Frag @($s.pending | Where-Object { (Get-KakaoField $_ 'edited' $false) -eq $true }).Count ([int]($mode -ceq 'edit')) "$tag 수정 사실은 그대로 알림"
            Assert-Frag @($s.pending | Where-Object { $_.message_type -ceq 'user' -and $_.screen_kind -ceq 'message' -and -not (Test-KakaoDraftOnly $_) }).Count 0 "$tag 발신 후보 없음"
            $s.pending = @()
            Step-State $s $view
            Assert-Frag (Unr $s) 0 "$tag 같은 화면을 다시 읽어도 새 글을 다시 세지 않음"
            Assert-Frag @($s.pending | Where-Object { $_.screen_kind -ceq 'deleted' }).Count 0 "$tag 같은 화면의 삭제 표시도 다시 알리지 않음"
            # 대조 C1: 지워지기만 하고 새 글이 없으면 읽지 못한 글은 0건이다.
            $s = New-R8State $shape -Legacy:$legacy
            Step-State $s (@(Get-R8Upper $mode) + @(D-Deleted 190))
            Assert-Frag (Unr $s) 0 "$tag 대조 지워지기만 하면 읽지 못한 글 없음"
            # 대조 C2·C3: 알린 글이 그대로 있고 아래에 같은 모양의 글이 하나 더 오면 한 건만 셈.
            $s = New-R8State $shape -Legacy:$legacy
            $below = @{ folded = 316; images = 445; video = 355 }[$shapeName]
            Step-State $s (@(Get-R8Upper $mode) + @(& $shape 190) + @(& $shape $below))
            Assert-Frag (Unr $s) 1 "$tag 대조 알린 글은 그대로이고 아래 같은 모양의 새 글만 셈"
        }
    }
}
# 「읽지 않음」 표시 행이 생기거나 사라져도 자리는 밀리지 않는다(다시 세지 않음). 그 아래 새 행은 센다.
function D-UnreadMark { param($Top) New-Node 3 '읽지 않음 1' 'BaseText_QMLTYPE_1' '' @() $Top 1000 366 15 }
$s = New-R8State $r8shapes.folded
Step-State $s @((& $r7a), (& $r7b), (D-UnreadMark 190), (& $r7u1))
Assert-Frag (Unr $s) 0 'R8 읽지 않음 표시가 끼어도 알린 글을 다시 세지 않음'
$s = New-R8State $r8shapes.folded
Step-State $s @((& $r7a), (& $r7b), (D-UnreadMark 190), (& $r7u1), (& $r7u1same))
Assert-Frag (Unr $s) 1 'R8 읽지 않음 표시가 끼어도 아래 새 글은 셈'
# 경로: 겹친 구간 맞추기. 위쪽 글이 고쳐지고, 알린 글이 지워지고 같은 모양의 새 글이 옴.
$s = New-R8State $r8shapes.folded
Step-State $s @((& $aEdit), (& $r7b), (D-Deleted 190), (& $r7u1same))
Assert-Frag (Unr $s) 1 'R8 겹친 구간에서도 지워진 자리 아래 새 글은 셈'
# 경로: 놓침 읽기. 지워진 자리 아래의 새 글은 센다(놓침 안내와 함께). 알린 글이 그대로면 다시 세지 않는다(R7).
$s = New-R8State $r8shapes.folded
Step-State $s @((& $r7a), (& $r7b), (D-Deleted 190), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 400))
Assert-Frag $s.gap $true 'R8 놓침 읽기 준비 연결이 끊김'
Assert-Frag (Unr $s) 1 'R8 놓침 읽기에서도 지워진 자리 아래 새 글은 셈'
# S1(놓침 읽기 다음 읽기): 창을 위로 올려 옛 글만 보인 놓침 읽기 뒤 원래 화면으로 돌아오면 알린 글을 다시 세지 않는다. 새 글은 센다.
$scrolledUp = @((D-TalkH '지난주 회의 정리입니다' '8:10' 100 45 '김영희'), (D-TalkH '네 확인했습니다 감사합니다' '8:12' 145 45 '박민수'))
$s = New-R8State $r8shapes.folded
Step-State $s $scrolledUp
Assert-Frag $s.gap $true 'R8 S1 위로 올린 화면은 놓침'
Assert-Frag (Unr $s) 0 'R8 S1 위로 올린 화면에는 읽지 못한 글 없음'
Step-State $s @((& $r7a), (& $r7b), (& $r7u1))
Assert-Frag (Unr $s) 0 'R8 S1 놓침 읽기 다음 읽기에서 알린 글을 다시 세지 않음'
Assert-Frag $s.gap $true 'R8 S1 놓침 안내는 재개 전까지 유지'
$s.pending = @()
Step-State $s $scrolledUp
Step-State $s $scrolledUp
Step-State $s @((& $r7a), (& $r7b), (& $r7u1), (& $r7u1same))
Assert-Frag (Unr $s) 1 'R8 S1 놓침 읽기가 여러 번 끼어도 알린 글은 그대로이고 새 글만 셈'
Assert-Frag @(@(Get-KakaoField $s 'unreadable_places' @()) | Where-Object { (Get-KakaoField $_ 'gap_read' $false) -eq $true }).Count 0 'R8 S1 이어진 읽기는 놓침 읽기 기록을 남기지 않음'
# 놓침 읽기에서 센 행은 같은 놓침 화면을 다시 읽어도 다시 세지 않는다.
$s = New-R8State $r8shapes.folded
$gapView = @((D-TalkH '지난주 회의 정리입니다' '8:10' 100 45 '김영희'), (D-OtherFolded '김영희' '지난 자료도 다시 올립니다 확인' '8:11' 145))
Step-State $s $gapView
$firstGap = Unr $s; $s.pending = @()
Step-State $s $gapView
Assert-Frag (Unr $s) 0 "R8 같은 놓침 화면을 다시 읽어도 다시 세지 않음(첫 놓침 읽기 $firstGap 건)"
# G3(재개 직후 읽을 글이 없는 화면): 자리를 모르므로 같은 식별값의 행은 건수를 늘리지 않되 같은 글일 수 있다고 안내한다. R7 G1도 같다.
$s = New-State
Step-State $s @((& $r7a))
Step-State $s (@((D-TalkH '내일 준비물 안내입니다' '9:20' 100 45 '김영희')) + @(F-ImagesT 145))
Assert-Frag $s.gap $true 'R8 G3 준비 놓침'
Assert-Frag (Unr $s) 1 'R8 G3 준비 놓침 읽기에서 사진 조각을 알림'
$s.pending = @(); $s.started = $false
Step-State $s @(F-ImagesT 120)
Assert-Frag (Unr $s) 0 'R8 G3 읽을 글 없는 재개 화면의 같은 모양 사진 조각은 건수를 늘리지 않음'
Assert-Frag (Get-KakaoField $s $repeatNotice $false) $true 'R8 G3 같은 글일 수 있다는 안내'
$s = New-R7GapState
Step-State $s @(D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100)
Assert-Frag (Unr $s) 0 'R8 G1 재개 화면의 알린 글은 건수를 늘리지 않음'
Assert-Frag (Get-KakaoField $s $repeatNotice $false) $true 'R8 G1 바뀐 기대: 자리를 모르므로 같은 글일 수 있다고 안내'
# 시작한 상태에서 읽을 글이 없는 화면도 자리를 모르므로 같다. 새 행은 센다(R7).
$s = New-R7State
Step-State $s @(& $r7u1)
Assert-Frag (Unr $s) 0 'R8 시작한 상태 읽을 글 없는 화면 건수 늘리지 않음'
Assert-Frag (Get-KakaoField $s $repeatNotice $false) $true 'R8 시작한 상태 읽을 글 없는 화면 같은 글일 수 있다는 안내'
# 기준 대기(읽을 글이 없는 화면이 이어짐): 지워진 자리를 확정할 수 없으므로 같은 식별값은 안내만 하고, 식별값이 다른 새 행은 센다.
$s = New-State
Step-State $s @(F-ImagesT 200)
$s.pending = @()
Step-State $s (@(D-Deleted 120) + @(F-ImagesT 165))
Assert-Frag (Unr $s) 0 'R8 기준 대기 중 자리를 모르는 같은 모양은 건수를 늘리지 않음'
Assert-Frag (Get-KakaoField $s $repeatNotice $false) $true 'R8 기준 대기 중 같은 글일 수 있다는 안내'
$s = New-State
Step-State $s @(F-ImagesT 200)
$s.pending = @()
Step-State $s @(D-Deleted 120)
Step-State $s @(D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100)
Assert-Frag (Unr $s) 1 'R8 기준 대기 중 식별값이 다른 새 행은 셈'
# 비교 규칙: 자리를 아는 행은 그 자리의 기록과만 맞춘다.
function New-Seat { param([string]$Id, [string]$Anchor, [int]$Seat, [bool]$Tail = $true, [int]$Index = 0, [switch]$Deleted, [switch]$Aligned, [bool]$Unique = $true)
    [pscustomobject]@{ index = $Index; id = $Id; anchor = $Anchor; ordinal = $Seat; seat = $Seat; unique = $Unique; aligned = [bool]$Aligned; minute = $null; sender = $null
        family = 'images'; unreadable = -not $Deleted; deleted = [bool]$Deleted; tail = $Tail; last_attachment = $false; headless = $false } }
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Seat 'x' 'a' 1) @(New-Seat 'x' 'a' 2)).Count 0 '자리가 다르면 같은 식별값이라도 새 행'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Seat 'x' 'a' 1) @((New-Seat 'd' 'a' 1 -Deleted), (New-Seat 'x' 'a' 2 $true 1))).Count 0 '자리에 삭제 표시가 있으면 그 기록은 소비되고 아래 행은 새 행'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Seat 'x' 'a' 1) @(New-Seat 'x' 'a' 1 -Unique $false)).Count 1 '기준 글이 겹치는 맞추지 않은 행은 식별값으로 맞추되'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Seat 'x' 'a' 1) @(New-Seat 'x' 'a' 1 -Unique $false)).Values[0] $true '그때는 같은 글일 수 있다고 안내'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Seat 'x' 'a' 1) @(New-Seat 'x' 'a' 1 -Unique $false -Aligned)).Values[0] $false '직전 기준 글의 행을 확인한 구간은 기준 글이 겹쳐도 자리로 맞춤'
Assert-Frag (Find-KakaoUiaRepeatedUnreadable @(New-Seat 'x' 'a' 1) @(Set-Headless (New-Obs 'x' '') $true)).Values[0] $true '읽을 글이 없는 읽기의 식별값 맞춤은 안내'

# 실제 intake 경로도 시험 모드와 발신 예외를 둔 임시 사본으로 확인한다.
$ErrorActionPreference = 'Stop'
$results = @()
# Actual intake with synthetic nodes only. Configuration off, test mode true, send replaced with throw in a temporary copy.
$tempRoot = Join-Path ([IO.Path]::GetTempPath()) ('review-f16-integration-' + [Guid]::NewGuid().ToString('N'))
try {
    $scriptCopy = Join-Path $tempRoot 'scripts'
    $null = [IO.Directory]::CreateDirectory($tempRoot)
    Copy-Item -LiteralPath $source -Destination $scriptCopy -Recurse
    $uia = Join-Path $scriptCopy 'adapters/uia'
    [IO.File]::AppendAllText((Join-Path $uia 'window.ps1'), @'

function Get-KakaoUiaRoom { param($Room) return $global:ReviewScreen }
function Get-KakaoUiaValuePattern { param($Element) return $Element.Pattern }
'@, [Text.UTF8Encoding]::new($true))
    [IO.File]::WriteAllText((Join-Path $uia 'send.ps1'), "throw 'Review: send prohibited'", [Text.UTF8Encoding]::new($true))
    function D-OtherFolded { param([string]$Sender, [string]$Prefix, [string]$Clock, [double]$Top, [double]$Height = 126)
        D-Message "$Sender, $Prefix, 오전 $Clock" @((F-Body ($Prefix + '...') $Top -Left 1060 -Width 243 -Height 66), (New-Node 3 '전체보기' -Invoke)) $Top $Height }
    function F-OtherFolded { param([string]$Sender, [string]$Prefix, [string]$Clock, [double]$Top)
        F-Profile $Top; F-Name $Sender $Top
        F-Body ($Prefix + '...') ($Top + 22) -Left 1060 -Width 243 -Height 66
        New-Node 3 '전체보기' 'BaseText_QMLTYPE_1' '' @() ($Top + 70) 1070 50 15
        F-Time $Clock ($Top + 75) }
    foreach ($case in @('E1','E2','E1c','B1','C1','C2','R7E1','R7E2','R7G1','R8H6','R8H7','R8H8','R8C3')) {
        $work = Join-Path $tempRoot $case
        $org = Join-Path $work '기관설정/카톡'
        $null = [IO.Directory]::CreateDirectory($org)
        $null = [IO.Directory]::CreateDirectory((Join-Path $work '지식'))
        Write-KakaoAtomic (Join-Path $org '방목록.json') (ConvertTo-Json -InputObject @{auto_reply_enabled=$false; rooms=@(@{name=$room; members=2; adapter='uia'; auto_reply=$false})} -Depth 8)
        $paths = Get-KakaoPaths $work
        $null = [IO.Directory]::CreateDirectory((Split-Path $paths.Local))
        Write-KakaoAtomic $paths.Local '{"test_mode":true}'
        $clockNow = [DateTimeOffset]::Now
        $fence = [string][char]96 * 3
        $meta = @{ id='review-notice'; approved=$true; valid_from=$clockNow.AddDays(-1).ToString('o'); valid_until=$clockNow.AddDays(1).ToString('o') }
        Write-KakaoAtomic (Join-Path $work '지식/공지.md') "$($fence)kakao-notice-json`n$(ConvertTo-Json -InputObject $meta -Compress)`n$fence`n`n장소: ○○센터 본관`n"
        $rule = @{id='review-place'; approved=$true; type='place'; room=$room; questions=@('장소가 어디인가요?'); answer=@{value='○○센터 본관'}; notice_file='지식/공지.md'; notice_id='review-notice'; notice_line_number=5; notice_line='장소: ○○센터 본관'; reply_template='{공지원문}'; valid_from=$clockNow.AddHours(-12).ToString('o'); valid_until=$clockNow.AddHours(12).ToString('o')}
        Write-KakaoAtomic (Join-Path $org '자동답장_기준.md') "$($fence)kakao-auto-reply-json`n$(ConvertTo-Json -InputObject @{rules=@($rule)} -Depth 8)`n$fence`n"
        $screens = @()
        if ($case -ceq 'E1') {
            # 첫 기준 화면에는 다른 사람의 접힌 긴 글(읽지 못한 글)만 있다. 다음에 직원이 창을 늘리거나 위로 올려 예전 질문이 보인다.
            $screens += ,@((D-OtherFolded '홍길동' '오늘 안내문 전체를 올립니다 길게' '9:30' 200))
            $screens += ,@((D-TalkH '장소가 어디인가요?' '8:10' 100 45 '김영희'), (D-OtherFolded '홍길동' '오늘 안내문 전체를 올립니다 길게' '9:30' 145))
        } elseif ($case -ceq 'E2') {
            $screens += ,@((D-Deleted 300))
            $screens += ,@((D-TalkH '장소가 어디인가요?' '8:10' 255 45 '김영희'), (D-Deleted 300))
        } elseif ($case -ceq 'E1c') {
            $screens += ,@((D-OtherFolded '홍길동' '오늘 안내문 전체를 올립니다 길게' '9:30' 200))
            $screens += ,@((D-OtherFolded '홍길동' '오늘 안내문 전체를 올립니다 길게' '9:30' 155), (D-TalkH '장소가 어디인가요?' '9:40' 281 45 '김영희'))
            $screens += ,@((D-OtherFolded '홍길동' '오늘 안내문 전체를 올립니다 길게' '9:30' 155), (D-TalkH '장소가 어디인가요?' '9:40' 281 45 '김영희'), (D-TalkH '장소가 어디인가요?' '9:41' 326 45 '김영희'))
        } elseif ($case -ceq 'C1') {
            # R6 지적 1: 화면 맨 위의 시각 없는 사진 조각을 본 뒤, 기준 글 뒤에 같은 모양의 새 사진 조각이 온다.
            $screens += ,@((F-ImagesT -150), (D-TalkH '사진 정리했습니다' '9:02' 100 45))
            $screens += ,@((F-Mine '사진 정리했습니다' -330 '9:02'), (F-ImagesT -291), (D-Folded '내가 이어서 길게 쓴 안내입니다' '9:03' -34))
        } elseif ($case -ceq 'C2') {
            # R6 지적 2: 알린 읽지 못한 글을 그 사람이 고쳐 이름에 수정됨이 붙는다.
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45))
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 145))
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-Message '홍길동, 회의 자료를 다시 정리했습니다 바뀐 곳, 수정됨, 오전 9:02' @((F-Body '회의 자료를 다시 정리했습니다 바뀐 곳...' 145 -Left 1060 -Width 243 -Height 66 -Edited), (New-Node 3 '전체보기' -Invoke)) 145 126))
        } elseif ($case -cin @('R7E1', 'R7E2')) {
            # R7 지적 1: 내 마지막 글을 고치거나 지우면, 그 아래에서 이미 알린 읽지 못한 글을 다시 세지 않는다.
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:00' 100 45), (D-TalkH '모임은 열 시에 시작합니다' '9:01' 145 45))
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:00' 100 45), (D-TalkH '모임은 열 시에 시작합니다' '9:01' 145 45), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 190))
            $changed = (D-Talk '모임은 열한 시에 시작합니다' '9:01' 145 -Edited)
            if ($case -ceq 'R7E2') { $changed = (D-Deleted 145) }
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:00' 100 45), $changed, (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 190))
        } elseif ($case -ceq 'R7G1') {
            # R7 지적 2: 놓침 읽기에서 알린 읽지 못한 글을, 사람이 확인하고 재개한 화면(읽을 글 없음)에서 다시 세지 않는다.
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:00' 100 45))
            $screens += ,@((D-TalkH '내일 준비물 안내입니다' '9:20' 100 45 '김영희'), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 145))
            $screens += ,@('RESUME', (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100))
            $screens += ,@((D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:21' 100))
        } elseif ($case -cin @('R8H6', 'R8H7', 'R8H8', 'R8C3')) {
            # R8 지적 1: 알린 읽지 못한 글(다른 사람의 동영상)이 지워지고 같은 분에 같은 모양의 다른 동영상이 오면 새 글로 센다.
            $A = { D-TalkH '오늘 일정 안내 드립니다' '9:00' 100 45 }
            $B = { D-TalkH '모임은 열 시에 시작합니다' '9:01' 145 45 }
            function D-Video { param($Top) D-Message "홍길동, 동영상, 오전 9:02" @(F-Group 'ChatLogContentVideo_QMLTYPE_1' @() $Top 150 1060) $Top 160 }
            $screens += ,@((& $A), (& $B))
            $screens += ,@((& $A), (& $B), (D-Video 190))
            if ($case -ceq 'R8H6') { $screens += ,@((& $A), (& $B), (D-Deleted 190), (D-Video 235)) }
            elseif ($case -ceq 'R8H7') { $screens += ,@((& $A), (D-Talk '모임은 열한 시에 시작합니다' '9:01' 145 -Edited), (D-Deleted 190), (D-Video 235)) }
            elseif ($case -ceq 'R8H8') { $screens += ,@((& $A), (D-Deleted 145), (D-Deleted 190), (D-Video 235)) }
            else { $screens += ,@((& $A), (& $B), (D-Video 190), (D-Video 355)) }
            $screens += ,$screens[-1]
        } else {
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45))
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 145))
            $screens += ,@((D-TalkH '오늘 일정 안내 드립니다' '9:01' 100 45), (D-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' 145))
            $third = @(); $third += F-Mine '오늘 일정 안내 드립니다' -200 '9:01'; $third += F-OtherFolded '홍길동' '회의 자료를 길게 정리했습니다 확인' '9:02' -161; $third += D-Folded '내가 길게 쓴 공지 앞부분입니다' '9:03' -40
            $screens += ,$third
        }
        $runs = @()
        foreach ($screen in $screens) {
            if ($screen[0] -ceq 'RESUME') {
                $global:ReviewScreen = New-Target @($screen[1..($screen.Count - 1)])
                $resumed = ConvertFrom-KakaoJson (& (Join-Path $scriptCopy 'resume-uia-gap.ps1') -WorkDir $work -Room $room -GapReviewed -ReviewNote '합성 확인')
                $runs += [pscustomobject]@{ resume = $true; notice = $resumed.notice }
                continue
            }
            $global:ReviewScreen = New-Target $screen
            $out = ConvertFrom-KakaoJson (& (Join-Path $scriptCopy 'intake.ps1') -WorkDir $work)
            $receipt = Read-KakaoJson (Join-Path $paths.State 'current-intake.json')
            $messages = @(Read-KakaoJsonLines $out.messages_path)
            $question = @($messages | Where-Object { $_.text -ceq '장소가 어디인가요?' })[0]
            $policy = 'not_collected'
            if ($null -ne $question) { $policy = (Get-KakaoReply $paths $question 'review-place' $clockNow).reason }
            $runs += [pscustomobject]@{ gap = $out.rooms[0].gap; new = $out.rooms[0].new; unreadable_count = $out.rooms[0].unreadable_count; unreadable_notice = $out.rooms[0].unreadable_notice; receipt_candidates = @($receipt.new_hashes).Count; policy_reason = $policy; reason = $out.rooms[0].reason; texts = @($messages | ForEach-Object { $_.text }) }
        }
        if ($case -cin @('E1','E2','E1c')) {
            Assert-Frag $runs[0].reason.Contains('아직 기준으로 삼을 글이 화면에 없습니다') $true '기준이 없을 때 사실대로 안내'
            Assert-Frag $runs[0].reason.Contains('마지막 글을 기준으로 삼았습니다') $false '없는 기준을 있다고 안내하지 않음'
            Assert-Frag $runs[1].receipt_candidates 0 '첫 정상 읽기의 후보 0'
            Assert-Frag ($runs[1].policy_reason -ceq 'eligible') $false '예전 질문은 규칙 적격 아님'
            Assert-Frag $runs[1].new 0 '첫 정상 읽기는 기준만'
            if ($case -ceq 'E1c') {
                Assert-Frag $runs[2].receipt_candidates 1 '기준 뒤 실제 새 질문의 후보 1'
                Assert-Frag $runs[2].policy_reason 'eligible' '기준 뒤 실제 새 질문의 규칙 적격'
            }
        } elseif ($case -ceq 'C1') {
            Assert-Frag (($runs | ForEach-Object { $_.unreadable_count }) -join ',') '0,1' 'R6 C1 통합 새 사진 조각은 읽지 못한 글 한 건'
            Assert-Frag $runs[1].unreadable_notice '읽지 못한 글 1건 — 카톡에서 직접 확인해 주세요' 'R6 C1 통합 직원 안내'
            Assert-Frag $runs[1].gap $false 'R6 C1 통합 연속성 유지'
            Assert-Frag ([string]$runs[1].reason).Contains('같은 글이거나 고쳐진 글일 수 있습니다') $false 'R6 C1 통합 새 글에 같은 글 안내를 붙이지 않음'
        } elseif ($case -ceq 'C2') {
            Assert-Frag (($runs | ForEach-Object { $_.unreadable_count }) -join ',') '0,1,0' 'R6 C2 통합 고쳐진 글은 건수를 늘리지 않음'
            Assert-Frag $runs[2].reason.Contains('앞서 알린 읽지 못한 글과 같은 글이거나 고쳐진 글일 수 있습니다. 카톡에서 한 번 더 확인해 주세요') $true 'R6 C2 통합 고쳐진 글일 수 있다는 안내'
        } elseif ($case -cin @('R7E1', 'R7E2')) {
            Assert-Frag (($runs | ForEach-Object { $_.unreadable_count }) -join ',') '0,1,0' "R7 $case 통합 기준 글이 바뀌어도 읽지 못한 글을 다시 세지 않음"
            Assert-Frag $runs[2].unreadable_notice $null "R7 $case 통합 셋째 회차에 읽지 못한 글 안내 없음"
            Assert-Frag $runs[2].gap $false "R7 $case 통합 연속성 유지"
        } elseif ($case -ceq 'R7G1') {
            Assert-Frag ([string]$runs[1].unreadable_count) '1' 'R7 G1 통합 놓침 읽기에서 읽지 못한 글을 알림'
            Assert-Frag $runs[2].notice.Contains('읽지 못한 글') $false 'R7 G1 통합 재개 안내에 이미 알린 읽지 못한 글을 다시 붙이지 않음'
            Assert-Frag ([string]$runs[3].unreadable_count) '0' 'R7 G1 통합 재개 뒤 다음 정리에서도 다시 세지 않음'
            # 바뀐 기대(12차): 읽을 글이 없는 화면은 자리를 확정할 수 없어 같은 글일 수 있다는 안내를 붙인다.
            Assert-Frag ([string]$runs[3].reason).Contains('앞서 알린 읽지 못한 글과 같은 글이거나 고쳐진 글일 수 있습니다') $true 'R7 G1 통합 다음 정리에 같은 글일 수 있다는 안내'
        } elseif ($case -cin @('R8H6', 'R8H7', 'R8H8', 'R8C3')) {
            Assert-Frag (($runs | ForEach-Object { $_.unreadable_count }) -join ',') '0,1,1,0' "R8 $case 통합 지워진 자리 아래 새 글은 한 건, 같은 화면을 다시 읽으면 0"
            Assert-Frag $runs[2].unreadable_notice '읽지 못한 글 1건 — 카톡에서 직접 확인해 주세요' "R8 $case 통합 셋째 회차 직원 안내"
            Assert-Frag $runs[2].gap $false "R8 $case 통합 연속성 유지"
            Assert-Frag $runs[2].receipt_candidates 0 "R8 $case 통합 발신 후보 없음"
            Assert-Frag ([string]$runs[2].reason).Contains('같은 글이거나 고쳐진 글일 수 있습니다') $false "R8 $case 통합 새 글에 같은 글 안내를 붙이지 않음"
            Assert-Frag @($runs[3].texts | Where-Object { $_ -ceq '삭제된 글' }).Count @($runs[2].texts | Where-Object { $_ -ceq '삭제된 글' }).Count "R8 $case 통합 같은 화면을 다시 읽어도 삭제된 글을 다시 넣지 않음"
        } else {
            Assert-Frag (($runs | ForEach-Object { $_.unreadable_count }) -join ',') '0,1,0,0' 'B1 통합 회차별 읽기 불가 수'
            Assert-Frag @($messages | Where-Object { $_.message_type -ceq 'unreadable' }).Count 1 'B1 결과 파일에 같은 읽기 불가 글 한 줄만'
            Assert-Frag $runs[3].reason.Contains('앞서 알린 읽지 못한 글과 같은 글이거나 고쳐진 글일 수 있습니다. 카톡에서 한 번 더 확인해 주세요') $true 'B1 통합 중복 가능성 안내'
        }
        $results += [pscustomobject]@{ case = ($case + '_integration'); runs = $runs }
    }
} finally {
    Remove-Variable ReviewScreen -Scope Global -ErrorAction SilentlyContinue
    if ([IO.Directory]::Exists($tempRoot)) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
}

"통과: $checks 개 확인. 화면 밖 조각 묶기, 읽지 못한 글 다시 세지 않기, 답장, 공지 등록, 투표, 시각 없는 행과 답장·수정 중 발신 멈춤을 합성 화면으로 확인했습니다."
