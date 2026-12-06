[CmdletBinding()]
param()
# 실측한 화면 구조를 지어낸 이름과 문장으로 재현한다. Windows UIA와 실제 카카오톡에는 연결하지 않는다.
$source = Join-Path (Split-Path $PSScriptRoot) 'scripts'
. (Join-Path $source 'common.ps1')
. (Join-Path $source 'uia-inbox.ps1')
. (Join-Path $source 'reply-policy.ps1')
. (Join-Path $source 'adapters/uia/compose.ps1')
$checks = 0
function Assert-Screen {
    param($Actual, $Expected, [string]$Label)
    $script:checks++
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대값 [$Expected], 결과 [$Actual]" }
}

Add-Type @'
namespace Windows.Automation {
    public static class ControlType { public static int Edit = 1; public static int Button = 2; public static int Text = 3; public static int Group = 4; }
    public static class TreeScope { public static int Descendants = 1; }
    public static class Condition { public static object TrueCondition = new object(); }
    public static class AutomationElement { public static int IsInvokePatternAvailableProperty = 1; }
    public static class TreeWalker { public static object RawViewWalker; }
}
'@
function New-Node {
    param([int]$Type, [string]$Name = '', [string]$Class = 'BaseText_QMLTYPE_1', [string]$Value = '', [object[]]$Children = @(), $Top = $null)
    $rect = [pscustomobject]@{ IsEmpty = ($null -eq $Top); X = 10.0; Y = $Top; Width = 360.0; Height = 40.0 }
    if ($null -eq $Top) { $rect.Y = [double]::PositiveInfinity }
    $node = [pscustomobject]@{
        Current = [pscustomobject]@{ ControlType = $Type; Name = $Name; ClassName = $Class; BoundingRectangle = $rect }
        Children = $Children; Next = $null
        Pattern = [pscustomobject]@{ Current = [pscustomobject]@{ Value = $Value; IsReadOnly = $true } }
    }
    $node | Add-Member ScriptMethod FindAll {
        param($Scope, $Condition)
        foreach ($child in $this.Children) { $child; $child.FindAll($Scope, $Condition) }
    }
    $node | Add-Member ScriptMethod GetCurrentPropertyValue { param($Property) return ($this.Current.Name -ceq '전체보기') }
    return $node
}
function New-Body { param([string]$Value, [switch]$Edited)
    $children = @()
    if ($Edited) { $children = @(New-Node 3 '수정됨') }
    New-Node 1 '' 'TalkObjectText_QMLTYPE_1' $Value $children
}
function New-Message {
    param([string]$Name, [object[]]$Children, $Top)
    # 묶음 간격 5가 되도록 실측한 분 첫 글 높이 45를 쓴다(합성 위치 간격은 50).
    $node = New-Node 3 $Name 'CommonChatItemDelegate' '' $Children $Top
    $node.Current.BoundingRectangle.Height = 45.0
    return $node
}
# 시각은 「7:34」처럼 오전으로 적는다. Sender가 비면 내 글이다.
function New-Talk {
    param([string]$Body, [string]$Time, $Top, [string]$Sender = '', [string[]]$Marks = @('읽지 않음 1'), [switch]$Edited, [switch]$NoChildMark, [switch]$NoNameMark)
    $parts = @()
    if ($Sender) { $parts += $Sender }
    $parts += $Body
    if ($Edited -and -not $NoNameMark) { $parts += '수정됨' }
    $parts += $Marks
    $parts += "오전 $Time"
    New-Message ($parts -join ', ') @((New-Body $Body -Edited:($Edited -and -not $NoChildMark)), (New-Node 3 "오전 $Time")) $Top
}
function New-DateLine { param($Top, [string]$Day = '2026년 12월 6일 일요일')
    New-Message "날짜 $Day" @(New-Node 4 '' 'Control_QMLTYPE_1' '' @(New-Node 3 $Day)) $Top
}
function New-Deleted { param($Top, [switch]$NoNotice)
    $children = @()
    if (-not $NoNotice) { $children = @(New-Node 4 '' 'Control_QMLTYPE_1' '' @(New-Node 3 '메시지가 삭제되었습니다.' 'SimpleText_QMLTYPE_1')) }
    New-Message '삭제된 메시지' $children $Top
}
function New-Link {
    param([string]$Body, [string[]]$Card, [string]$Name, $Top)
    $areas = @($Card | ForEach-Object { New-Node 1 '' 'TextArea_QMLTYPE_1' $_ })
    New-Message $Name @((New-Body $Body), (New-Node 4 '' 'UniversalScrapContainer' '' $areas)) $Top
}
function New-File {
    param([string]$File, [string]$Name, $Top, [switch]$NoGroup)
    $texts = @((New-Node 3 $File 'EmojiText_QMLTYPE_1'), (New-Node 3 '유효기간: ~2027.01.01.'), (New-Node 3 '용량: 12bytes'), (New-Node 2 '저장' 'LinkButton_QMLTYPE_1'))
    $class = 'ChatLogContentFile_QMLTYPE_1'
    if ($NoGroup) { $class = 'OtherContent_QMLTYPE_1' }
    New-Message $Name @((New-Node 4 '' $class '' $texts)) $Top
}
function New-Attachment { param([string]$Name, $Top)
    New-Message $Name @(New-Node 4 '' 'ChatLogContentImages_QMLTYPE_1') $Top
}
function New-Folded {
    param([string]$Prefix, [string]$Name, $Top, [switch]$NoButton, [string]$Value)
    if (-not $Value) { $Value = $Prefix + '...' }
    $children = @(New-Body $Value)
    if (-not $NoButton) { $children += New-Node 3 '전체보기' }
    New-Message $Name $children $Top
}
# 묶이지 않고 흩어진 다른 사람의 글: 프로필, 이름, 본문, 시각이 대화 영역 바로 아래에 있다.
function New-Scattered {
    param([string]$Body, [string]$Time, [double]$Top, [string]$Sender = '홍길동')
    New-Node 2 '프로필' 'TalkProfile_QMLTYPE_1' '' @() $Top
    New-Node 3 $Sender 'BaseText_QMLTYPE_1' '' @() $Top
    New-Node 1 '' 'TalkObjectText_QMLTYPE_1' $Body @() ($Top + 10)
    New-Node 3 "오전 $Time" 'BaseText_QMLTYPE_1' '' @() ($Top + 20)
}

$walker = [pscustomobject]@{}
$walker | Add-Member ScriptMethod GetFirstChild { param($Element) if ($Element.Children.Count -gt 0) { return $Element.Children[0] } }
$walker | Add-Member ScriptMethod GetNextSibling { param($Element) return $Element.Next }
[Windows.Automation.TreeWalker]::RawViewWalker = $walker
function Get-KakaoUiaValuePattern { param($Element) return $Element.Pattern }

$room = '○○센터 합성 시험방'
$now = [DateTimeOffset]::new(2026, 12, 6, 10, 0, 0, [TimeSpan]::Zero)
function New-Target {
    param([object[]]$Nodes)
    # 같은 요소를 두 번 넣으면 가짜 연결 목록이 끝나지 않는다.
    for ($i = 0; $i -lt $Nodes.Count; $i++) {
        for ($j = $i + 1; $j -lt $Nodes.Count; $j++) { if ([object]::ReferenceEquals($Nodes[$i], $Nodes[$j])) { throw '합성 화면에 같은 요소를 두 번 넣었습니다.' } }
    }
    foreach ($node in $Nodes) { $node.Next = $null }
    for ($i = 0; $i -lt $Nodes.Count - 1; $i++) { $Nodes[$i].Next = $Nodes[$i + 1] }
    [pscustomobject]@{ room = $room; members = 2; elements = @(New-Node 4 '' 'ChatViewContent_QMLTYPE_1' '' $Nodes) }
}
function Read-View {
    param([object[]]$Nodes, [switch]$NoFolded)
    $items = @(Get-KakaoUiaItems (New-Target $Nodes))
    ConvertFrom-KakaoUiaItems -Room $room -Items $items -Now $now -IncludeFoldedSelf:(-not $NoFolded)
}
function New-State {
    [pscustomobject]@{ started = $false; anchors = @(); pending = @(); latest = [DateTimeOffset]::MinValue.ToString('o'); floor = [DateTimeOffset]::MinValue.ToString('o'); gap = $false }
}
function Step-State {
    param($State, [object[]]$Nodes)
    Update-KakaoUiaRoom $State @(Read-View $Nodes)
}
# 기준선을 만든 뒤 다음 화면 하나를 읽는다.
function Get-Followed {
    param([object[]]$Before, [object[]]$After)
    $state = New-State
    Step-State $state $Before
    Step-State $state $After
    return $state
}

# 1. 화면 순서: 트리 순서와 위쪽 좌표가 다른 실측 모양
$nodes = @(
    (New-DateLine 384),
    (New-Talk '지울 예정인 연습 글' '7:36' 535),
    (New-Talk '처음 보낸 연습 글' '7:34' 424),
    (New-Talk '두 번째 연습 글입니다' '7:35' 484)
)
$rows = @(Read-View $nodes)
Assert-Screen (($rows | ForEach-Object { $_.text }) -join '|') '2026년 12월 6일 일요일|처음 보낸 연습 글|두 번째 연습 글입니다|지울 예정인 연습 글' '위쪽 좌표 순서로 읽음'
Assert-Screen $rows[0].order_source 'screen' '좌표 순서 표시'
$negative = @((New-Talk '아래 글입니다' '7:36' 100), (New-Talk '화면 위의 글입니다' '7:34' -9769))
Assert-Screen @(Read-View $negative)[0].text '화면 위의 글입니다' '화면 밖 음수 좌표도 순서에 사용'
$tie = @((New-Talk '같은 높이 첫 글' '7:34' 200), (New-Talk '같은 높이 둘째 글' '7:34' 200), (New-Talk '위의 글입니다' '7:30' 100))
Assert-Screen ((@(Read-View $tie) | ForEach-Object { $_.text }) -join '|') '위의 글입니다|같은 높이 첫 글|같은 높이 둘째 글' '같은 높이는 기존 순서'
foreach ($bad in @('empty', 'zero_width', 'nan', 'same', 'missing')) {
    $nodes = @((New-Talk '트리 첫 글입니다' '7:36' 500), (New-Talk '트리 둘째 글입니다' '7:34' 100))
    if ($bad -ceq 'empty') { $nodes[1].Current.BoundingRectangle.IsEmpty = $true }
    if ($bad -ceq 'zero_width') { $nodes[1].Current.BoundingRectangle.Width = 0 }
    if ($bad -ceq 'nan') { $nodes[1].Current.BoundingRectangle.Y = [double]::NaN }
    if ($bad -ceq 'same') { $nodes[1].Current.BoundingRectangle.Y = 500 }
    if ($bad -ceq 'missing') { $nodes[1].Current.PSObject.Properties.Remove('BoundingRectangle') }
    $rows = @(Read-View $nodes)
    Assert-Screen $rows[0].text '트리 첫 글입니다' "좌표 이상($bad)이면 트리 순서"
    Assert-Screen @($rows | Where-Object { $_.order_source -ceq 'tree' }).Count 2 "좌표 이상($bad)을 결과에 남김"
}
$a = New-Talk '회의실 안내를 확인해 주세요' '7:30' 100 '홍길동'
$b = New-Talk '다음 일정은 안내문에 있습니다' '7:31' 150 '홍길동'
$state = Get-Followed @($a) @($a, $b)
Assert-Screen (Get-KakaoField $state.pending[0] 'order_unverified' $false) $false '좌표를 확인한 읽기의 새 글'
$noRect = New-Talk '다음 일정은 안내문에 있습니다' '7:31' $null '홍길동'
$state = Get-Followed @($a) @($a, $noRect)
Assert-Screen $state.gap $true '좌표를 못 읽은 새 글까지 연결할 수 없어 놓침'
Assert-Screen $state.pending.Count 0 '좌표가 없는 새 글을 발신 후보로 수집하지 않음'
$c = New-Talk '좌표가 돌아온 뒤의 새 안내입니다' '7:32' 200 '홍길동'
Step-State $state @($a, $b, $c)
Assert-Screen $state.pending[-1].order_unverified $true '순서 기준이 바뀐 첫 읽기도 미확인'
$d = New-Talk '그 다음 좌표 읽기의 새 안내입니다' '7:33' 250 '홍길동'
Step-State $state @($a, $b, $c, $d)
Assert-Screen (Get-KakaoField $state.pending[-1] 'order_unverified' $false) $false '연속 좌표 읽기부터 정상'

# 2. 날짜 구분선
$rows = @(Read-View @((New-Talk '전날 늦게 남긴 안내입니다' '6:00' 100 '홍길동'), (New-DateLine 150), (New-Talk '당일 안내입니다' '7:00' 200 '홍길동')))
Assert-Screen $rows[1].screen_kind 'date' '「날짜 」 앞머리 구분선'
Assert-Screen $rows[1].text '2026년 12월 6일 일요일' '앞머리 없는 기존 날짜 글'
Assert-Screen $rows[2].time.Substring(0, 10) '2026-12-06' '구분선 아래 날짜'
Assert-Screen $rows[2].time_source 'observed' '관찰한 날짜'
Assert-Screen $rows[0].time.Substring(0, 10) '2026-12-05' '구분선 위의 글은 그 전 날짜'
$plain = @(ConvertFrom-KakaoUiaItems $room @([pscustomobject]@{ name = '2026년 12월 2일 수요일'; value = $null; is_message = $false }) $now)
Assert-Screen $plain[0].screen_kind 'date' '앞머리 없는 구분선도 유지'
$prefixed = @(ConvertFrom-KakaoUiaItems $room @([pscustomobject]@{ name = '날짜 2026년 12월 2일 수요일'; value = $null; is_message = $false }) $now)
Assert-Screen $prefixed[0].screen_kind 'date' '글 요소가 아닌 앞머리 이름도 날짜'
Assert-Screen @(Read-View @(New-Message '날짜 2026년 99월 99일 일요일' @() 100))[0].screen_kind 'unreadable' '없는 날짜는 읽지 못한 글'
Assert-Screen @(Read-View @(New-Message '2026년 12월 6일 일요일' @() 100))[0].screen_kind 'unreadable' '앞머리 없는 글 요소는 읽지 못한 글'
Assert-Screen @(Read-View @(New-Message '날짜 2026년 12월 6일 일요일' @(New-Body '본문이 있는 글') 100))[0].screen_kind 'unreadable' '본문이 있으면 구분선이 아님'
$typed = New-Talk '날짜 2026년 12월 6일 일요일' '7:00' 100 '홍길동'
Assert-Screen @(Read-View @($typed))[0].message_type 'user' '사람이 쓴 날짜 문장은 일반 글'

# 3. 수정과 삭제
$date = New-DateLine 50
$base = New-Talk '교육 장소 안내를 확인해 주세요' '7:30' 100 '홍길동'
$old = New-Talk '모임은 두 시에 시작합니다' '7:34' 150 '홍길동'
$new = New-Talk '모임은 세 시에 시작합니다' '7:34' 150 '홍길동' -Edited
$after = New-Talk '추가 안내도 곧 드리겠습니다' '7:40' 200 '홍길동'
$state = Get-Followed @($date, $base, $old) @($date, $base, $new)
Assert-Screen $state.gap $false '마지막 글의 표시된 수정은 놓침 아님'
Assert-Screen $state.pending.Count 1 '수정본 한 건'
Assert-Screen $state.pending[0].edited $true '수정 표시 보존'
Assert-Screen $state.pending[0].text '모임은 세 시에 시작합니다' '수정본 본문'
Assert-Screen (Test-KakaoDraftOnly $state.pending[0]) $true '수정본은 초안만'
Assert-Screen $state.changed $true '앞선 후보 무효화 표시'
Step-State $state @($date, $base, $new)
Assert-Screen $state.pending.Count 1 '같은 수정본을 다시 세지 않음'
Step-State $state @($date, $base, $new, $after)
Assert-Screen $state.gap $false '수정 뒤 이어 읽기'
Assert-Screen $state.pending.Count 2 '수정 뒤 새 글'
Assert-Screen (Test-KakaoDraftOnly $state.pending[1]) $false '이어진 새 글은 일반 후보'
$state = Get-Followed @($date, $base, $old) @($date, $base, $new, $after)
Assert-Screen $state.gap $false '수정과 새 글이 함께 온 화면'
Assert-Screen (($state.pending | ForEach-Object { $_.text }) -join '|') '모임은 세 시에 시작합니다|추가 안내도 곧 드리겠습니다' '수정본 뒤에 새 글'
$ack = New-Talk '네' '7:35' 200 '홍길동'
$state = Get-Followed @($date, $base, $old, $ack) @($date, $base, $new, $ack)
Assert-Screen $state.gap $false '앞뒤 기준이 그대로인 중간 수정'
Assert-Screen $state.pending.Count 1 '중간 수정본 한 건'
Assert-Screen $state.pending[0].edited $true '중간 수정본 표시'
# 반대 시험
foreach ($case in @(
    @{ label = '수정 표시 없이 본문만 바뀜'; node = (New-Talk '모임은 세 시에 시작합니다' '7:34' 150 '홍길동') },
    @{ label = '이름에만 수정 표시'; node = (New-Talk '모임은 세 시에 시작합니다' '7:34' 150 '홍길동' -Edited -NoChildMark) },
    @{ label = '글 안에만 수정 표시'; node = (New-Talk '모임은 세 시에 시작합니다' '7:34' 150 '홍길동' -Edited -NoNameMark) },
    @{ label = '다른 사람으로 바뀜'; node = (New-Talk '모임은 세 시에 시작합니다' '7:34' 150 '김가상' -Edited) },
    @{ label = '내 글로 바뀜'; node = (New-Talk '모임은 세 시에 시작합니다' '7:34' 150 -Edited) },
    @{ label = '다른 시각으로 바뀜'; node = (New-Talk '모임은 세 시에 시작합니다' '7:36' 150 '홍길동' -Edited) },
    @{ label = '삭제 안내가 없는 삭제 이름'; node = (New-Deleted 150 -NoNotice) }
)) {
    $state = Get-Followed @($date, $base, $old) @($date, $base, $case.node)
    Assert-Screen $state.gap $true "$($case.label)은 놓침"
    Assert-Screen @($state.pending | Where-Object { $_.screen_kind -ceq 'message' }).Count 0 "$($case.label)은 새 글로 확정하지 않음"
}
$weak = New-Talk '네' '7:30' 100 '홍길동'
$state = Get-Followed @($weak, $old) @($weak, $new)
Assert-Screen $state.gap $true '위의 기준이 짧은 맞장구뿐이면 놓침'
$state = Get-Followed @($old) @($new)
Assert-Screen $state.gap $true '위의 기준 글이 없으면 놓침'
$state = New-State
Step-State $state @($date, $base, $old)
$state.PSObject.Properties.Remove('places')
Step-State $state @($date, $base, $new)
Assert-Screen $state.gap $true '이전 버전 상태에는 자리 기록이 없어 놓침'
$later = New-Talk '뒤에 있는 긴 안내를 확인해 주세요' '7:38' 200 '홍길동'
$state = Get-Followed @($date, $base, $old, $later) @($date, $base, $new, $later, (New-Talk '추가 안내도 곧 드리겠습니다' '7:40' 250 '홍길동'))
Assert-Screen $state.gap $false '기준 위의 오래된 수정은 기존 규칙'
Assert-Screen $state.pending.Count 1 '오래된 수정본은 다시 넣지 않음'
Assert-Screen $state.pending[0].text '추가 안내도 곧 드리겠습니다' '오래된 수정 뒤의 새 글'
$state = Get-Followed @($date, $base, $old) @(1..23 | ForEach-Object { New-Talk "밀려난 뒤의 새 글 $_ 번입니다" '7:50' (100 + $_ * 10) '홍길동' })
Assert-Screen $state.gap $true '새 글 22건 넘게 와 기준이 사라지면 놓침'
$flood = @(1..22 | ForEach-Object { New-Talk "밀려난 뒤의 새 글 $_ 번입니다" '7:50' (200 + $_ * 10) '홍길동' })
$state = Get-Followed @($date, $base, $old) (@((New-Deleted 150)) + $flood)
Assert-Screen $state.gap $true '삭제 표시만으로 사라진 기준을 잇지 않음'
# 같은 화면 요소를 두 번 쓰면 연결 목록이 끊기므로 같은 내용의 글을 하나 더 만든다.
$again = New-Talk '교육 장소 안내를 확인해 주세요' '7:30' 200 '홍길동'
$state = Get-Followed @($base, $old) @($base, (New-Deleted 150), $again, (New-Deleted 250))
Assert-Screen $state.gap $true '설명할 자리가 둘이면 놓침'

$gone = New-Deleted 150
$state = Get-Followed @($date, $base, $old) @($date, $base, $gone)
Assert-Screen $state.gap $false '마지막 글의 삭제 표시는 놓침 아님'
Assert-Screen $state.pending.Count 1 '삭제 한 건'
Assert-Screen $state.pending[0].screen_kind 'deleted' '삭제 유형'
Assert-Screen $state.pending[0].text '삭제된 글' '원문 없는 삭제 기록'
Assert-Screen $state.pending[0].message_type 'system' '삭제 기록은 답장 대상이 아님'
Step-State $state @($date, $base, $gone)
Assert-Screen $state.pending.Count 1 '같은 삭제를 다시 세지 않음'
Step-State $state @($date, $base, $gone, $after)
Assert-Screen $state.gap $false '삭제 뒤 이어 읽기'
Assert-Screen $state.pending.Count 2 '삭제 표시 뒤 새 글'
Step-State $state @($date, $base, $gone, $after, (New-Deleted 250))
Assert-Screen @($state.pending | Where-Object { $_.screen_kind -ceq 'deleted' }).Count 2 '읽기 사이에 보내고 지운 글'
Step-State $state @($date, $base, $gone, $after, (New-Deleted 250))
Assert-Screen @($state.pending | Where-Object { $_.screen_kind -ceq 'deleted' }).Count 2 '뒤쪽 삭제 표시 중복 없음'
$state = Get-Followed @($date, $base, $old, $later) @($date, $base, $gone, $later)
Assert-Screen $state.gap $false '기준 위의 삭제'
Assert-Screen @($state.pending | Where-Object { $_.screen_kind -ceq 'deleted' }).Count 1 '위의 삭제도 한 건'
$state = Get-Followed @($date, $base) @($date, $base, $old)
Step-State $state @($date, $base, $gone)
Assert-Screen @($state.pending | Where-Object { $_.text -ceq '모임은 두 시에 시작합니다' }).Count 0 '아직 정리하지 않은 지운 글의 원문 제외'
Assert-Screen $state.pending.Count 1 '삭제 기록만 남김'
$state = Get-Followed @($date, $base) @($date, $base, $old)
Step-State $state @($date, $base, $new)
Assert-Screen (($state.pending | ForEach-Object { $_.text }) -join '|') '모임은 세 시에 시작합니다' '아직 정리하지 않은 옛 모양은 수정본으로 교체'
$state = Get-Followed @($date, $base) @($date, $base, $old, $later)
Step-State $state @($date, $base, $new, $later)
Assert-Screen $state.pending[0].changed_later $true '위의 대기 글은 뒤에 바뀐 표시'
Assert-Screen (Test-KakaoDraftOnly $state.pending[0]) $true '뒤에 바뀐 대기 글은 초안만'

# 4. 링크 글
$card = @('가상 안내', '지어낸 카드 설명입니다', 'www.example.com')
$linkBody = '신청 안내 https://www.example.com'
$link = New-Link $linkBody $card "홍길동, $linkBody $($card -join ' ') 링크, 읽지 않음 1, 오전 7:43" 100
$row = @(Read-View @($link))[0]
Assert-Screen $row.text $linkBody '링크 글 본문은 글 입력 요소 하나'
Assert-Screen $row.sender '홍길동' '링크 글의 보낸 사람'
Assert-Screen $row.link_card $true '링크 카드 표시'
$short = New-Link $linkBody $card "$linkBody 가상 안내 www.example.com 링크, 읽지 않음 1, 오전 7:43" 100
Assert-Screen @(Read-View @($short))[0].message_type 'self' '카드 설명이 빠진 이름의 내 링크 글'
$domain = New-Link 'www.example.com' $card "홍길동, www.example.com $($card -join ' ') 링크, 오전 7:43" 100
Assert-Screen @(Read-View @($domain))[0].sender '홍길동' '본문이 카드 주소와 같아도 보낸 사람 유지'
$lines = "첫 줄 안내`r`n둘째 줄 https://www.example.com"
$multi = New-Link $lines $card "홍길동, $lines $($card -join ' ') 링크, 수정됨, 오전 7:43" 100
Assert-Screen @(Read-View @($multi))[0].text ($lines.Replace("`r`n", "`n")) '여러 줄 링크 글'
$odd = New-Link $linkBody $card "홍길동, $linkBody 확인하지 않은 꼬리, 오전 7:43" 100
Assert-Screen @(Read-View @($odd))[0].screen_kind 'unreadable' '카드로 설명되지 않는 이름은 읽지 못한 글'
$two = New-Message '홍길동, 첫 본문, 오전 7:43' @((New-Body '첫 본문'), (New-Body '둘째 본문')) 100
Assert-Screen @(Read-View @($two))[0].unreadable_reason 'multiple_body_edits' '본문 입력 요소가 둘이면 읽지 못한 글'
$none = New-Message '홍길동, 가상 안내 링크, 오전 7:43' @(New-Node 4 '' 'UniversalScrapContainer' '' @(New-Node 1 '' 'TextArea_QMLTYPE_1' '가상 안내')) 100
Assert-Screen @(Read-View @($none))[0].screen_kind 'unreadable' '카드만 있고 본문 입력 요소가 없으면 읽지 못한 글'
$photoCard = New-Message '홍길동, 사진, 오전 7:43' @(New-Node 4 '' 'UniversalScrapContainer' '' @(New-Node 1 '' 'TextArea_QMLTYPE_1' '가상 안내')) 100
Assert-Screen @(Read-View @($photoCard))[0].screen_kind 'unreadable' '카드가 있는 빈 본문은 첨부로 보지 않음'
$blank = New-Message '홍길동, 사진, 오전 7:43' @(New-Body '') 100
Assert-Screen @(Read-View @($blank))[0].screen_kind 'unreadable' '빈 본문 입력 요소는 첨부로 보지 않음'

# 5. 첨부
$secret = 'practice, list.txt'
foreach ($case in @(
    @{ node = (New-Attachment '사진, 읽지 않음 1, 오전 7:42' 100); text = '사진'; sender = '[나]' },
    @{ node = (New-Attachment '사진, 묶어보내기 3장, 읽지 않음 1, 오전 7:42' 100); text = '사진 3장'; sender = '[나]' },
    @{ node = (New-Attachment '홍길동, 사진, 묶어보내기 12장, 리액션 1개, 오전 7:42' 100); text = '사진 12장'; sender = '홍길동' },
    @{ node = (New-Message '이모티콘, 읽지 않음 1, 오전 7:49' @() 100); text = '이모티콘'; sender = '[나]' },
    @{ node = (New-Message '홍길동, 이모티콘, 오전 7:49' @() 100); text = '이모티콘'; sender = '홍길동' },
    @{ node = (New-File 'practice.txt' 'practice.txt, 유효기간: ~2027.01.01., 용량: 12bytes, 읽지 않음 1, 오전 7:44' 100); text = '파일'; sender = '[나]' },
    @{ node = (New-File $secret "홍길동, $secret, 유효기간: ~2027.01.01., 용량: 12bytes, 오전 7:44" 100); text = '파일'; sender = '홍길동' }
)) {
    $row = @(Read-View @($case.node))[0]
    Assert-Screen $row.message_type 'attachment' "첨부 유형 $($case.text)"
    Assert-Screen $row.text $case.text "첨부 표시 $($case.text)"
    Assert-Screen $row.sender $case.sender "첨부 보낸 사람 $($case.text)"
    $json = ConvertTo-Json -InputObject $row -Compress
    Assert-Screen ($json -match 'practice|12bytes|2027') $false '파일 이름, 용량, 유효기간은 남기지 않음'
    Assert-Screen (Get-KakaoReply $null (ConvertTo-KakaoMessage $row $room 'uia') '합성 규칙' $now).reason 'human_review' '첨부는 자동 답장하지 않음'
}
foreach ($case in @(
    (New-File 'practice.txt' 'practice.txt, 유효기간: ~2027.01.01., 용량: 12bytes, 오전 7:44' 100 -NoGroup),
    (New-File 'other.txt' 'practice.txt, 유효기간: ~2027.01.01., 용량: 12bytes, 오전 7:44' 100),
    (New-File 'practice.txt' 'practice.txt, 용량: 12bytes, 오전 7:44' 100),
    (New-Message '홍길동, 동영상, 오전 7:44' @() 100),
    (New-Message '홍길동, 음성메시지, 오전 7:44' @() 100),
    (New-Message '홍길동, 연락처, 오전 7:44' @() 100),
    (New-Message '홍길동, 지도, 오전 7:44' @() 100),
    (New-Message '홍길동, 투표, 오전 7:44' @() 100),
    (New-Message '홍길동, 사진첩, 오전 7:44' @() 100),
    (New-Message '홍길동, 사진, 묶어보내기 0장, 오전 7:44' @() 100)
)) {
    Assert-Screen @(Read-View @($case))[0].screen_kind 'unreadable' "확인하지 않은 첨부 모양: $($case.Current.Name)"
}

# 6. 이름 속 덧붙은 표시
$markSets = @(
    @('읽지 않음 1'), @('수정됨'), @('리액션 1개'), @('수정됨', '읽지 않음 2'), @('리액션 3개', '읽지 않음 12'),
    @('수정됨', '리액션 1개'), @('수정됨', '읽지 않음 1', '리액션 2개'), @('수정됨', '리액션 2개', '읽지 않음 1')
)
foreach ($marks in $markSets) {
    foreach ($body in @('지어낸 일반 문장입니다', '홍길동', '수정됨', '읽지 않음 1', '리액션 1개', '쉼표, 있는 글, 수정됨')) {
        foreach ($sender in @('홍길동', '')) {
            $isEdited = $marks -ccontains '수정됨'
            $parts = @(); if ($sender) { $parts += $sender }
            $parts += $body; $parts += $marks; $parts += '오전 7:34'
            $node = New-Message ($parts -join ', ') @(New-Body $body -Edited:$isEdited) 100
            $row = @(Read-View @($node))[0]
            $expected = '[나]'; if ($sender) { $expected = $sender }
            Assert-Screen $row.sender $expected "표시 $($marks -join '+') / 본문 $body / 보낸 사람"
            Assert-Screen $row.text $body "표시 $($marks -join '+') / 본문 $body"
            Assert-Screen $row.edited $isEdited "수정 여부 $($marks -join '+') / $body"
        }
    }
    $row = @(Read-View @(New-Attachment (@('홍길동', '사진') + $marks + @('오전 7:34') -join ', ') 100))[0]
    Assert-Screen $row.sender '홍길동' "첨부의 덧붙은 표시 $($marks -join '+')"
}
$row = @(Read-View @(New-Talk '수정됨' '7:34' 100 '홍길동' -Marks @()))[0]
Assert-Screen $row.edited $false '본문이 「수정됨」인 것만으로 수정 표시하지 않음'
Assert-Screen $row.sender '홍길동' '본문 「수정됨」의 보낸 사람'
$unread2 = @(Read-View @(New-Message '홍길동, 동영상, 읽지 않음 2, 오전 7:44' @() 100))[0]
$unread1 = @(Read-View @(New-Message '홍길동, 동영상, 읽지 않음 1, 리액션 1개, 오전 7:44' @() 100))[0]
Assert-Screen $unread1.raw_id $unread2.raw_id '읽은 수가 바뀌어도 같은 읽지 못한 글'

# 7. 접힌 긴 글
$prefix = "연습용 긴 안내 첫 줄`n" + ('가' * 486) + ' 끝 앞 '
foreach ($marks in @('', ', 읽지 않음 1', ', 수정됨, 읽지 않음 1', ', 리액션 1개')) {
    $row = @(Read-View @(New-Folded $prefix "$prefix$marks, 오전 7:35" 100))[0]
    Assert-Screen $row.message_type 'self' "내 접힌 글 보존$marks"
    Assert-Screen $row.text $prefix "앞부분만 남김$marks"
    Assert-Screen $row.truncated $true "잘림 표시$marks"
}
$folded = New-Folded $prefix "$prefix, 읽지 않음 1, 오전 7:35" 100
Assert-Screen @(Read-View @($folded) -NoFolded)[0].screen_kind 'unreadable' '수집 밖의 일반 확인 경로는 그대로'
Assert-Screen (Test-KakaoUiaOwnText @(Read-View @($folded))[0] ($prefix + '뒤에 이어지는 말') -AllowPrefix -MinPrefix 400) $true '읽지 않음 표시가 있는 긴 공지의 앞부분 확인'
Assert-Screen (Test-KakaoUiaOwnText @(Read-View @($folded))[0] ('다른 ' + $prefix) -AllowPrefix) $false '다른 긴 글은 확인하지 않음'
foreach ($case in @(
    (New-Folded $prefix "홍길동, $prefix, 읽지 않음 1, 오전 7:35" 100),
    (New-Folded $prefix "$prefix, 오전 7:35" 100 -NoButton),
    (New-Folded $prefix "$prefix, 오전 7:35" 100 -Value '맞지 않는 본문...'),
    (New-Folded $prefix "$prefix, 확인하지 않은 표시, 오전 7:35" 100),
    (New-Folded $prefix "홍길동, $prefix, 오전 7:35" 100 -Value $prefix)
)) {
    Assert-Screen @(Read-View @($case))[0].screen_kind 'unreadable' '다른 사람이나 확인할 수 없는 접힌 글'
}
$long1 = New-Folded $prefix "$prefix, 오전 7:35" 100
# 접힌 긴 말풍선의 합성 높이도 화면처럼 크게 잡는다.
$long1.Current.BoundingRectangle.Height = 480.0
$state = Get-Followed @($long1) @($long1, (New-Talk '긴 글 뒤의 새 안내입니다' '7:40' 580 '홍길동'))
Assert-Screen $state.gap $false '긴 글 하나가 기준이어도 이어 읽음'
Assert-Screen $state.pending.Count 1 '긴 글 뒤의 새 글'
$long2 = New-Folded $prefix "$prefix, 오전 7:35" 400
$long3 = New-Folded $prefix "$prefix, 오전 7:35" 550
$state = Get-Followed @($long1, $long2) @($long3, (New-Talk '네' '7:40' 700 '홍길동'))
Assert-Screen $state.gap $true '같은 앞부분이 겹친 긴 글만으로는 연결하지 않음'

# 8. 흩어진 묶음 회귀
$s1 = New-Talk '첫 번째 지난 안내를 확인해 주세요' '7:10' 100 '홍길동'
$s2 = New-Talk '두 번째 지난 안내를 확인해 주세요' '7:11' 150 '홍길동'
$s3 = New-Talk '가장 최근 기준 안내입니다' '7:12' 200 '홍길동'
$n1 = New-Talk '그 뒤에 도착한 새 안내입니다' '7:13' 250 '홍길동'
$f1 = @(New-Scattered '첫 번째 지난 안내를 확인해 주세요' '7:10' -900)
$f2 = @(New-Scattered '두 번째 지난 안내를 확인해 주세요' '7:11' -500)
# 트리에서는 묶인 글이 흩어진 조각보다 먼저 나올 수 있다.
$view = @($s3) + $f2 + $f1 + @($n1)
$rows = @(Read-View $view)
# 0.7.2 3차: 프로필과 이름이 위에 있는 조각은 묶인 글과 같은 모양으로 다시 묶는다.
Assert-Screen (($rows | ForEach-Object { $_.screen_kind }) -join ',') 'message,message,message,message' '흩어진 조각도 좌표 순서로 묶음'
Assert-Screen $rows[0].text '첫 번째 지난 안내를 확인해 주세요' '조각의 본문'
Assert-Screen $rows[0].sender '홍길동' '조각의 보낸 사람은 이름 조각'
Assert-Screen $rows[0].raw_id @(Read-View @($s1))[0].raw_id '조각과 묶인 글의 지문이 같음'
$state = Get-Followed @($s1, $s2, $s3) $view
Assert-Screen $state.gap $false '앞 기준이 흩어져도 최신 기준이 있으면 놓침 아님'
Assert-Screen $state.pending.Count 1 '기준선 앞의 조각은 세지 않음'
Assert-Screen $state.pending[0].text '그 뒤에 도착한 새 안내입니다' '새 글 보존'
$state = Get-Followed @($s1, $s2, $ack) (@($f1) + @($s2, $ack, (New-Talk '짧은 답 뒤의 새 안내입니다' '7:36' 250 '홍길동')))
Assert-Screen $state.gap $false '마지막이 짧아도 바로 앞 기준이 남으면 연결'
$f3 = @(New-Scattered '가장 최근 기준 안내입니다' '7:12' -100)
$state = Get-Followed @($s1, $s2, $s3) ($f1 + $f2 + $f3 + @($n1))
# 4차: 마지막 조각과 첫 묶음 사이가 실측 간격보다 크면 중간 누락을 부정할 수 없다.
Assert-Screen $state.gap $true '마지막 조각과 첫 묶음 사이가 떨어져 있으면 놓침'
Assert-Screen $state.pending.Count 0 '떨어진 조각 뒤 글을 정상 새 글로 확정하지 않음'
# 반대: 조각의 좌표를 읽지 못하면 묶지 않는다. 기준을 잃으므로 놓침이다.
$f4 = @(New-Scattered '가장 최근 기준 안내입니다' '7:12' -100)
foreach ($node in $f4) { $node.Current.BoundingRectangle.IsEmpty = $true }
$state = Get-Followed @($s1, $s2, $s3) ($f1 + $f2 + $f4 + @($n1))
Assert-Screen $state.gap $true '좌표 없는 조각은 묶지 않아 놓침'

# 실제 읽기 스크립트, 수집기, 정리와 발신 후보를 합성 화면에 연결한다.
$global:SyntheticScreen = $null
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-uia-screen-' + [Guid]::NewGuid().ToString('N'))
try {
    $org = Join-Path (Join-Path $root '기관설정') '카톡'
    $null = [IO.Directory]::CreateDirectory($org)
    $scripts = Join-Path $root 'scripts'
    Copy-Item -LiteralPath $source -Destination $scripts -Recurse
    $uia = Join-Path $scripts 'adapters/uia'
    [IO.File]::AppendAllText((Join-Path $uia 'window.ps1'), @'

function Get-KakaoUiaRoom { param($Room) return $global:SyntheticScreen }
function Get-KakaoUiaValuePattern { param($Element) return $Element.Pattern }
'@, [Text.UTF8Encoding]::new($true))
    [IO.File]::WriteAllText((Join-Path $uia 'send.ps1'), "throw '발신 금지'", [Text.UTF8Encoding]::new($true))
    Write-KakaoAtomic (Join-Path $org '방목록.json') (ConvertTo-Json -InputObject @{ auto_reply_enabled = $false; rooms = @(@{ name = $room; members = 2; adapter = 'uia' }) } -Depth 5)
    $paths = Get-KakaoPaths $root
    $receiptPath = Join-Path $paths.State 'current-intake.json'
    function Set-Screen { param([object[]]$Nodes) $global:SyntheticScreen = New-Target $Nodes }
    function Invoke-ScreenIntake { ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $root) }
    $today = [datetime]::Today
    $line = New-DateLine 50 ($today.ToString('yyyy년 M월 d일 ') + @('일','월','화','수','목','금','토')[[int]$today.DayOfWeek] + '요일')
    # 오늘 날짜 구분선 아래의 시각은 실행 시각과 겹치지 않게 자정 직후로 적는다.
    $base = New-Talk '교육 장소 안내를 확인해 주세요' '12:00' 100 '홍길동'
    Set-Screen @($line, $base)
    $first = Invoke-ScreenIntake
    Assert-Screen $first.rooms[0].status 'ok' '실제 읽기 스크립트 연결'
    Assert-Screen $first.new_count 0 '첫 기준선'
    $question = New-Talk '교육 장소가 어디인가요' '12:02' 200 '홍길동'
    $mine = New-Folded $prefix "$prefix, 읽지 않음 1, 오전 12:03" 250
    $file = New-File $secret "$secret, 유효기간: ~2027.01.01., 용량: 12bytes, 읽지 않음 1, 오전 12:04" 300
    $anchor = New-Talk '오늘 마지막 안내를 확인해 주세요' '12:01' 150 '홍길동'
    Set-Screen @($line, $base, $anchor, $question, $mine, $file)
    $second = Invoke-ScreenIntake
    Assert-Screen $second.new_count 4 '질문, 긴 내 글, 파일까지 수집'
    Assert-Screen $second.rooms[0].screen_order 'screen' '좌표 순서 결과'
    Assert-Screen $second.rooms[0].order_notice $null '좌표 순서에는 안내 없음'
    $saved = @(Read-KakaoJsonLines $second.messages_path)
    Assert-Screen @($saved | Where-Object { (Get-KakaoField $_ 'truncated' $false) -eq $true }).Count 1 '수집 결과의 잘림 표시'
    Assert-Screen ([IO.File]::ReadAllText($second.messages_path, $script:KakaoUtf8).Contains('practice')) $false '수집 결과에 파일 이름 없음'
    $asked = @($saved | Where-Object { $_.text -ceq '교육 장소가 어디인가요' })[0]
    Assert-Screen @((Read-KakaoJson $receiptPath).new_hashes | Where-Object { $_ -ceq $asked.message_hash }).Count 1 '질문은 발신 후보'
    # 질문이 지워진 것을 수집기가 보면 앞선 회차의 후보를 무효로 한다.
    $removed = New-Deleted 200
    Set-Screen @($line, $base, $anchor, $removed, $mine, $file)
    & (Join-Path $scripts 'collector-run.ps1') -WorkDir $root
    $receipt = Read-KakaoJson $receiptPath
    Assert-Screen @($receipt.new_hashes | Where-Object { $_ -ceq $asked.message_hash }).Count 0 '지운 질문은 앞선 후보에서 제거'
    Assert-Screen (Test-KakaoCurrentBatch $paths $receipt.batch_id $receipt.day $asked.message_hash $room) $false '무효가 된 후보'
    $third = Invoke-ScreenIntake
    Assert-Screen $third.rooms[0].gap $false '삭제는 놓침이 아님'
    Assert-Screen $third.deleted_count 1 '삭제 건수'
    Assert-Screen $third.rooms[0].deleted_count 1 '방별 삭제 건수'
    Assert-Screen $third.rooms[0].deleted_notice '삭제된 글 1건' '삭제 안내'
    Assert-Screen $third.new_count 0 '삭제는 새 글 수에 넣지 않음'
    Assert-Screen (Read-KakaoJson $receiptPath).new_hashes.Count 0 '삭제 기록은 발신 후보가 아님'
    $again = Invoke-ScreenIntake
    Assert-Screen $again.deleted_count 0 '다음 정리에서 다시 세지 않음'
    $latestQuestion = New-Talk '준비물이 무엇인가요' '12:05' 350 '홍길동'
    Set-Screen @($line, $base, $anchor, $removed, $mine, $file, $latestQuestion)
    $fourth = Invoke-ScreenIntake
    Assert-Screen (Read-KakaoJson $receiptPath).new_hashes.Count 1 '새 질문 후보'
    # 4차: 본문이 같고 수정 표시만 생겨도 실제 수집기가 이전 회차 후보를 무효로 한다.
    $markedQuestion = New-Talk '준비물이 무엇인가요' '12:05' 350 '홍길동' -Edited
    Set-Screen @($line, $base, $anchor, $removed, $mine, $file, $markedQuestion)
    $null = & (Join-Path $scripts 'collector-run.ps1') -WorkDir $root
    Assert-Screen (Read-KakaoJson $receiptPath).new_hashes.Count 0 '본문 같은 새 수정 표시가 옛 발신 후보를 무효화'
    $markInbox = Read-KakaoJson (Join-Path $paths.State 'uia-inbox.json')
    Assert-Screen $markInbox.rooms[0].places[-1].edited $true '수정 표시가 이어 읽기 상태에 저장됨'

    $changed = New-Talk '교육 장소가 어디예요' '12:05' 350 '홍길동' -Edited
    # 파일 표시는 기준으로 약하므로 위의 긴 글이 기준이 된다.
    Set-Screen @($line, $base, $anchor, $removed, $mine, $file, $changed)
    $fifth = Invoke-ScreenIntake
    Assert-Screen $fifth.rooms[0].gap $false '표시된 수정은 놓침이 아님'
    Assert-Screen $fifth.new_count 1 '수정본 수집'
    Assert-Screen $fifth.rooms[0].edited_count 1 '방별 수정 건수'
    Assert-Screen (Read-KakaoJson $receiptPath).new_hashes.Count 0 '수정본은 자동 답장 후보가 아님'
    $edited = @(Read-KakaoJsonLines $fifth.messages_path | Where-Object { (Get-KakaoField $_ 'edited' $false) -eq $true })[0]
    Assert-Screen $edited.message_type 'user' '수정본의 유형'
    Assert-Screen (Get-KakaoReply $paths $edited '합성 규칙' $now).reason 'human_review' '수정본은 답장 기준을 평가하지 않음'
    # 중단된 정리를 복구해도 수정 표시와 후보 제외가 남는다.
    Write-KakaoAtomic (Join-Path $paths.State 'pending-intake.json') (ConvertTo-Json -InputObject @{ messages = @($edited); room_starts = @(); day = $fifth.day } -Depth 8)
    $recovered = Invoke-ScreenIntake
    Assert-Screen $recovered.recovered_count 1 '수정본 복구'
    Assert-Screen (Read-KakaoJson $receiptPath).new_hashes.Count 0 '복구한 수정본도 후보가 아님'
    $noRect = New-Talk '좌표 없이 읽힌 새 안내입니다' '12:06' $null '홍길동'
    Set-Screen @($line, $base, $anchor, $removed, $mine, $file, $changed, $noRect)
    $tree = Invoke-ScreenIntake
    Assert-Screen $tree.rooms[0].screen_order 'tree' '트리 순서 결과'
    Assert-Screen $tree.rooms[0].order_notice.Contains('화면 위치를 확인하지 못한') $true '좌표 이상 안내'
    Assert-Screen $tree.new_count 0 '좌표 없는 새 글은 후보로 수집하지 않음'
    Assert-Screen (Read-KakaoJson $receiptPath).new_hashes.Count 0 '순서를 확인하지 못한 글은 후보가 아님'
} finally {
    Remove-Variable -Name SyntheticScreen -Scope Global -ErrorAction SilentlyContinue
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
}
"통과: $checks 개 확인. 화면 순서, 날짜 구분선, 수정과 삭제, 링크, 첨부, 덧붙은 표시, 접힌 글과 흩어진 묶음을 합성 화면으로 확인했습니다."
