[CmdletBinding()]
param()
$source = Join-Path (Split-Path $PSScriptRoot) 'scripts'
. (Join-Path $source 'common.ps1')
. (Join-Path $source 'uia-inbox.ps1')
. (Join-Path $source 'reply-policy.ps1')
. (Join-Path $source 'adapters/uia/window.ps1')
. (Join-Path $source 'adapters/uia/versions.ps1')
$checks = 0
function Assert-F16 {
    param($Actual, $Expected, [string]$Label)
    $script:checks++
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대값 [$Expected], 결과 [$Actual]" }
}
function New-F16Item {
    param([string]$Name, [string]$Value = '', [bool]$Message = $true)
    [pscustomobject]@{ name = $Name; value = $Value; is_message = $Message }
}
function New-F16State {
    [pscustomobject]@{ started = $false; anchors = @(); pending = @(); latest = [DateTimeOffset]::MinValue.ToString('o'); floor = [DateTimeOffset]::MinValue.ToString('o'); gap = $false }
}
# 읽기 불가 내용 시험에도 실제 화면처럼 이웃 좌표를 준다. 위치 누락 자체는 별도 시험에서 다룬다.
function Read-F16View {
    param([string]$Room, [object[]]$Items, [DateTimeOffset]$Now)
    $placed = @(for ($n = 0; $n -lt $Items.Count; $n++) {
        $copy = $Items[$n].PSObject.Copy()
        $copy | Add-Member -NotePropertyName top -NotePropertyValue ($n * 40) -Force
        $copy | Add-Member -NotePropertyName bottom -NotePropertyValue (($n + 1) * 40) -Force
        $copy
    })
    ConvertFrom-KakaoUiaItems $Room $placed $Now
}
$room = '○○센터 합성 시험방'
$now = [DateTimeOffset]::new(2026, 12, 6, 10, 0, 0, [TimeSpan]::Zero)
$a = New-F16Item '홍길동, 회의실 안내를 확인해 주세요, 오전 9:00' '회의실 안내를 확인해 주세요'
$b = New-F16Item '홍길동, 다음 일정은 안내문에 있습니다, 오전 9:01' '다음 일정은 안내문에 있습니다'
$c = New-F16Item '홍길동, 다른 구간의 새로운 안내입니다, 오전 9:02' '다른 구간의 새로운 안내입니다'
$folded = New-F16Item '홍길동, 합성 긴 글 앞부분, 오전 9:00' '합성 긴 글 앞부분...'
$folded | Add-Member NoteProperty full_view $true
$cases = @(
    (New-F16Item '모양을 확인하지 못한 글' '합성 문장'),
    (New-F16Item '시각 없는 글' ''),
    (New-F16Item '2026년 99월 99일 일요일'),
    (New-F16Item '읽지 않음 4'),
    (New-F16Item '홍길동님이 나갔습니다.'),
    (New-F16Item '홍길동, 다른 표시, 오전 9:00' '맞지 않는 본문'),
    $folded,
    (New-F16Item '홍길동, 파일, 오전 9:00'),
    (New-F16Item '홍길동, 동영상, 오전 9:00'),
    (New-F16Item '홍길동, 음성메시지, 오전 9:00'),
    (New-F16Item '홍길동, 알 수 없음, 오전 0:99')
)
foreach ($case in $cases) {
    $rows = @(Read-F16View $room @($case) $now)
    Assert-F16 $rows.Count 1 '모르는 글은 한 행으로 보존'
    Assert-F16 $rows[0].screen_kind 'unreadable' '읽지 못한 화면 유형'
    Assert-F16 $rows[0].message_type 'unreadable' '자동 답장 대상 유형에서 제외'
    Assert-F16 $rows[0].text '읽지 못한 글' '본문 추측 없음'
    $message = ConvertTo-KakaoMessage $rows[0] $room 'uia'
    Assert-F16 $message.screen_kind 'unreadable' '수집 레코드에 유형 보존'
    Assert-F16 $message.text.Contains('합성') $false '원문을 알림 본문에 넣지 않음'
    Assert-F16 (Get-KakaoReply $null $message '합성 규칙' $now).reason 'human_review' '읽지 못한 글은 답장 규칙을 평가하지 않음'
    # 반대 시험: 모르는 글이 중간에 끼어도 정상 글의 문맥은 이어진다.
    $state = New-F16State
    Update-KakaoUiaRoom $state @(Read-F16View $room @($a, $case) $now)
    Update-KakaoUiaRoom $state @(Read-F16View $room @($a, $case, $b) $now)
    Assert-F16 $state.gap $false '읽지 못한 행 때문에 거짓 놓침 경보 없음'
    Assert-F16 $state.pending.Count 1 '기준선의 읽지 못한 글을 새 글로 세지 않음'
    Assert-F16 $state.pending[0].message_type 'user' '정상 새 글은 계속 수집'
    Assert-F16 @($state.anchors | Where-Object { $_ -ceq $rows[0].raw_id }).Count 0 '읽지 못한 글은 앵커에서 제외'
    # 반대 시험: 읽지 못한 글만 겹치면 정상 기준이 사라진 사실을 숨기지 않는다.
    $state = New-F16State
    Update-KakaoUiaRoom $state @(Read-F16View $room @($a, $case) $now)
    Update-KakaoUiaRoom $state @(Read-F16View $room @($case, $c) $now)
    Assert-F16 $state.gap $true '같은 읽지 못한 글이 진짜 놓침을 감추지 않음'
    Assert-F16 $state.pending.Count 0 '기준선의 모르는 글을 중복 기록하지 않음'
}
# 모르는 글만 보인 화면 다음에 정상 기준이 다시 보여도 같은 행을 다시 세지 않는다.
$state = New-F16State
Update-KakaoUiaRoom $state @(Read-F16View $room @($a) $now)
Update-KakaoUiaRoom $state @(Read-F16View $room @($cases[0]) $now)
Assert-F16 $state.gap $true '읽기 불가만 보이면 정상 기준을 확인할 수 없어 차단'
Assert-F16 $state.pending.Count 1 '읽기 불가만 보인 새 행을 보관'
Update-KakaoUiaRoom $state @(Read-F16View $room @($a, $cases[0], $b) $now)
Assert-F16 @($state.pending | Where-Object { $_.screen_kind -ceq 'unreadable' }).Count 1 '기준이 다시 보여도 읽기 불가 중복 없음'
Assert-F16 $state.gap $true '기준이 다시 보여도 사람 확인 전 차단 유지'
# 읽기 불가만 있으면 기준을 잡지 않고 알린다. 처음 보인 정상 글은 기준으로만 삼는다.
$state = New-F16State
Update-KakaoUiaRoom $state @(Read-F16View $room @($cases[0]) $now)
Update-KakaoUiaRoom $state @(Read-F16View $room @($cases[0], $b) $now)
Assert-F16 $state.gap $false '처음 읽은 화면의 읽기 불가는 놓침 아님'
Assert-F16 $state.pending.Count 1 '읽기 불가만 있던 기준선의 중복 없음'
Assert-F16 $state.pending[0].message_type 'unreadable' '기준 없는 첫 화면의 읽기 불가 안내만 보존'
Assert-F16 $state.started $true '첫 정상 글에서 기준 시작'
$photo = @(Read-F16View $room @((New-F16Item '홍길동, 사진, 오전 9:01')) $now)
Assert-F16 $photo[0].message_type 'attachment' '확인된 사진 표시만 첨부'
Assert-F16 $photo[0].text '사진' '확인된 사진 문구'
$self = @(Read-F16View $room @((New-F16Item '사진, 오전 9:01')) $now)
Assert-F16 $self[0].sender '[나]' '내 사진도 표시만 읽음'
Assert-F16 @(Read-F16View $room @((New-F16Item '아무 이름' '' $false)) $now).Count 0 '일반 이름 Text는 글로 세지 않음'
# 명확한 다른 사람 접힘은 Edit와 이름이 같아도 완전 본문으로 쓰지 않는다.
$folded.value = '합성 긴 글 앞부분'
Assert-F16 @(Read-F16View $room @($folded) $now)[0].screen_kind 'unreadable' '다른 사람 전체보기 본문도 추측 금지'

# RawView의 직계 자식 구조만 지어낸 값으로 재현한다. Windows UIA를 호출하지 않는다.
Add-Type @'
namespace Windows.Automation {
    public static class ControlType { public static int Edit = 1; public static int Button = 2; public static int Text = 3; }
    public static class TreeScope { public static int Descendants = 1; }
    public static class Condition { public static object TrueCondition = new object(); }
    public static class AutomationElement { public static int IsInvokePatternAvailableProperty = 1; }
    public static class TreeWalker { public static object RawViewWalker; }
}
'@
function New-F16Node {
    param([int]$Type, [string]$Name, [string]$Class, [string]$Value = '', [bool]$ReadOnly = $false, [object[]]$Children = @())
    $node = [pscustomobject]@{
        Current = [pscustomobject]@{ ControlType = $Type; Name = $Name; ClassName = $Class; IsOffscreen = $true }
        Children = $Children; Next = $null
        Pattern = [pscustomobject]@{ Current = [pscustomobject]@{ Value = $Value; IsReadOnly = $ReadOnly } }
    }
    $node | Add-Member ScriptMethod FindAll { param($Scope, $Condition) return $this.Children }
    $node | Add-Member ScriptMethod GetCurrentPropertyValue { param($Property) return $false }
    return $node
}
$walker = [pscustomobject]@{}
$walker | Add-Member ScriptMethod GetFirstChild { param($Element) if ($Element.Children.Count -gt 0) { return $Element.Children[0] } }
$walker | Add-Member ScriptMethod GetNextSibling { param($Element) return $Element.Next }
[Windows.Automation.TreeWalker]::RawViewWalker = $walker
function Get-KakaoUiaValuePattern { param($Element) return $Element.Pattern }
$nodes = @(
    (New-F16Node 2 '프로필' 'TalkProfile_QMLTYPE_1'),
    (New-F16Node 3 '홍길동' 'BaseText_QMLTYPE_1'),
    (New-F16Node 1 '' 'TalkObjectText_QMLTYPE_1' '지어낸 분리 본문' $true),
    (New-F16Node 3 '오전 9:00' 'BaseText_QMLTYPE_1'),
    (New-F16Node 3 $b.name 'CommonChatItemDelegate' '' $false @((New-F16Node 1 '' 'TalkObjectText_QMLTYPE_1' $b.value $true)))
)
for ($i = 0; $i -lt $nodes.Count - 1; $i++) { $nodes[$i].Next = $nodes[$i + 1] }
$content = New-F16Node 3 '' 'ChatViewContent_QMLTYPE_1' '' $false $nodes
$target = [pscustomobject]@{ room = $room; elements = @($content) }
$ungrouped = @(Get-KakaoUiaRows $target)
Assert-F16 $ungrouped.Count 2 '분리된 프로필과 이름과 Edit와 시각은 읽지 못한 글 한 건'
Assert-F16 $ungrouped[0].screen_kind 'unreadable' 'D2 분리 글을 버리지 않음'
Assert-F16 $ungrouped[0].text '읽지 못한 글' 'D2에서 본문을 재조립하지 않음'
Assert-F16 $ungrouped[1].text $b.value '같은 화면의 정상 글 보존'
$nodes[2].Pattern.Current.IsReadOnly = $false
Assert-F16 @(Get-KakaoUiaRows $target).Count 1 '편집 가능한 입력칸은 수집하지 않음'
$nodes[2].Pattern.Current.IsReadOnly = $true
$nodes[4].Current.Name = '지원하지 않는 표시'
Assert-F16 @(Get-KakaoUiaRows $target).Count 2 '모든 본문이 읽기 불가여도 읽기 실패로 버리지 않음'

# 실측한 두 실행 파일, 다른 버전, 버전 확인 불가를 따로 확인한다.
$known = @([pscustomobject]@{ executable = 'KakaoTalkUI.exe'; version = '26.10.0.492' }, [pscustomobject]@{ executable = 'KakaoTalk.exe'; version = '26.10.0.5364' })
$other = @([pscustomobject]@{ executable = 'KakaoTalkUI.exe'; version = '27.1.0.999' })
Assert-F16 (Get-KakaoUiaVersionNotice $known) $null '확인한 버전은 경고 없음'
Assert-F16 (Get-KakaoUiaVersionNotice @()) $null '버전 확인 불가는 수집을 막지 않음'
Assert-F16 (Get-KakaoUiaVersionNotice $other '교육 운영팀').Contains('교육 운영팀에게') $true '다른 버전의 기관 문의처'
Assert-F16 (Get-KakaoUiaVersionNotice $other).Contains('키트 담당자에게') $true '다른 버전의 기본 문의처'
$global:F16VersionFailure = $false
function Get-Process {
    param($Id, $Name, $ErrorAction)
    if ($PSBoundParameters.ContainsKey('Id')) { return [pscustomobject]@{ SessionId = 7 } }
    if ($global:F16VersionFailure) { throw '합성 조회 실패' }
    if ($Name -ceq 'KakaoTalkUI') { return [pscustomobject]@{ SessionId = 7; MainModule = [pscustomobject]@{ FileVersionInfo = [pscustomobject]@{ FileVersion = '26.10.0.492' } } } }
    return [pscustomobject]@{ SessionId = 8; MainModule = [pscustomobject]@{ FileVersionInfo = [pscustomobject]@{ FileVersion = '27.1.0.999' } } }
}
Assert-F16 @(Get-KakaoUiaVersions).Count 1 '현재 세션의 실행 파일 버전만 기록'
Assert-F16 @(Get-KakaoUiaVersions)[0].version '26.10.0.492' '실행 파일 FileVersion 읽기'
$global:F16VersionFailure = $true
Assert-F16 @(Get-KakaoUiaVersions).Count 0 '버전 접근 오류는 무시'
Remove-Item Function:Get-Process

$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-f16-' + [Guid]::NewGuid().ToString('N'))
try {
    $org = Join-Path $root '기관설정'
    $null = [IO.Directory]::CreateDirectory((Join-Path $org '카톡'))
    $scripts = Join-Path $root 'scripts'
    Copy-Item -LiteralPath $source -Destination $scripts -Recurse
    $adapter = Join-Path $scripts 'adapters/uia'
    $stub = @'
param($Room, $ExpectMembers, $Since, $Out)
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'fixture.jsonl') -Destination $Out
$meta = Join-Path $PSScriptRoot 'fixture.meta.json'
if ([IO.File]::Exists($meta)) { Copy-Item -LiteralPath $meta -Destination ($Out + '.meta.json') }
if ([IO.File]::Exists((Join-Path $PSScriptRoot 'fail'))) { throw '합성 화면 조회 실패' }
'@
    [IO.File]::WriteAllText((Join-Path $adapter 'read.ps1'), $stub, [Text.UTF8Encoding]::new($true))
    [IO.File]::WriteAllText((Join-Path $adapter 'send.ps1'), "throw '발신 금지'", [Text.UTF8Encoding]::new($true))
    Write-KakaoAtomic (Join-Path $org '카톡/방목록.json') (ConvertTo-Json -InputObject @{ auto_reply_enabled = $false; rooms = @(@{ name = $room; members = 2; adapter = 'uia' }) } -Depth 5)
    $paths = Get-KakaoPaths $root
    Assert-F16 (Get-KakaoContact $paths) '키트 담당자' '기관 설정 없는 문의처'
    foreach ($value in @('', "줄`n바꿈", 17)) {
        Write-KakaoAtomic (Join-Path $org '기관.json') (ConvertTo-Json -InputObject @{ contact = $value })
        Assert-F16 (Get-KakaoContact $paths) '키트 담당자' '빈 문의처나 잘못된 문의처는 기본값'
    }
    Write-KakaoAtomic (Join-Path $org '기관.json') '{ invalid'
    Assert-F16 (Get-KakaoContact $paths) '키트 담당자' '기관 JSON 오류도 수집을 막지 않음'
    Write-KakaoAtomic (Join-Path $org '기관.json') '{"contact":"교육 운영팀"}'
    Assert-F16 (Get-KakaoContact $paths) '교육 운영팀' '기존 contact 사용'
    function Write-F16View {
        param([object[]]$View)
        # 실제 화면처럼 글마다 위쪽 좌표를 준다.
        $placed = @(for ($n = 0; $n -lt $View.Count; $n++) { $copy = $View[$n].PSObject.Copy(); $copy | Add-Member -NotePropertyName top -NotePropertyValue ($n * 40) -Force; $copy })
        $rows = @(Read-F16View $room $placed $now | ForEach-Object { ConvertTo-Json -InputObject $_ -Compress })
        [IO.File]::WriteAllLines((Join-Path $adapter 'fixture.jsonl'), [string[]]$rows, $script:KakaoUtf8)
    }
    function Invoke-F16Intake { ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $root) }
    function Write-F16Versions { param($Versions, $Scale = $null) Write-KakaoAtomic (Join-Path $adapter 'fixture.meta.json') (ConvertTo-Json -InputObject @{ kakao_versions = $Versions; screen_scale = $Scale } -Depth 5) }
    Write-F16View @($a, $cases[0])
    Write-F16Versions $known
    $first = Invoke-F16Intake
    Assert-F16 $first.new_count 0 '기준선의 읽지 못한 글은 새 글 수에서 제외'
    Assert-F16 $first.unreadable_count 0 '기준선 읽기 불가 건수 제외'
    Assert-F16 $first.rooms[0].kakao_versions.Count 2 '글이 없어도 두 실행 파일 버전 기록'
    Assert-F16 $first.rooms[0].version_notice $null '정상 버전으로 시작'
    Assert-F16 $first.rooms[0].screen_scale $null '배율 모름도 수집 계속'
    Assert-F16 $first.rooms[0].screen_scale_effective 1.0 '배율 모름의 실효 배율을 결과에 기록'
    Assert-F16 $first.rooms[0].scale_notice '확인하지 않은 화면 배율 모름 — 긴 글 뒤 놓친 구간 안내가 더 자주 날 수 있습니다. 잦으면 교육 운영팀에게 알려 주세요' '모르는 배율과 문의처 안내'
    Write-F16Versions $known 1.25
    Write-F16View @($a, $cases[0], $cases[1], $cases[1])
    & (Join-Path $scripts 'collector-run.ps1') -WorkDir $root
    & (Join-Path $scripts 'collector-run.ps1') -WorkDir $root
    $second = Invoke-F16Intake
    Assert-F16 $second.rooms[0].screen_scale 1.25 '배율 메타데이터 전달'
    Assert-F16 $second.rooms[0].screen_scale_effective 1.0 '창 배율과 무관하게 실효 배율은 100%로 기록'
    Assert-F16 $second.rooms[0].scale_notice '확인하지 않은 화면 배율 125% — 긴 글 뒤 놓친 구간 안내가 더 자주 날 수 있습니다. 잦으면 교육 운영팀에게 알려 주세요' '배율 안내 전달'
    Assert-F16 $second.unreadable_count 2 '같은 내용의 모르는 글 두 건 보존'
    Assert-F16 $second.rooms[0].unreadable_count 2 '수집기가 남긴 읽기 불가 건수'
    Assert-F16 $second.rooms[0].unreadable_notice '읽지 못한 글 2건 — 카톡에서 직접 확인해 주세요' '직원 안내'
    Assert-F16 (Read-KakaoJson (Join-Path $paths.State 'current-intake.json')).new_hashes.Count 0 '모르는 글은 발신 후보 해시에서 제외'
    Assert-F16 (Invoke-F16Intake).unreadable_count 0 '반복 정리에서 읽기 불가 중복 없음'
    Write-F16View @($a, $cases[0], $cases[1], $cases[1], $b)
    $normal = Invoke-F16Intake
    Assert-F16 $normal.new_count 1 '모르는 글 다음 정상 글 보존'
    Assert-F16 $normal.rooms[0].gap $false '읽지 못한 글을 건너 정상 문맥 연결'
    Assert-F16 (Read-KakaoJson (Join-Path $paths.State 'current-intake.json')).new_hashes.Count 1 '정상 새 글만 발신 후보'
    Write-F16Versions $other 1.0
    Write-F16View @($cases[0], $c, $cases[2])
    $gap = Invoke-F16Intake
    Assert-F16 $gap.rooms[0].gap $true '기준 정상 글이 사라지면 실제 놓침 경보'
    Assert-F16 $gap.unreadable_count 1 '놓친 구간에서도 새 읽기 불가 행을 알림'
    Assert-F16 $gap.rooms[0].reason.Contains('이 구간은 카톡에서 직접 확인해 주세요') $true '고장 대신 직접 확인 안내'
    Assert-F16 $gap.rooms[0].reason.Contains('문의: 교육 운영팀') $true '놓침 안내의 기관 문의처'
    Assert-F16 $gap.rooms[0].reason.Contains('다시 시작해 줘') $true '놓침 안내의 재개 방법'
    Assert-F16 $gap.rooms[0].version_notice.Contains('27.1.0.999') $true '새 버전을 차단 없이 알림'
    Assert-F16 $gap.rooms[0].scale_notice $null '100% 배율 안내 없음'
    Assert-F16 $gap.rooms[0].status 'ok' '새 버전 때문에 수집을 막지 않음'
    Assert-F16 (Read-KakaoJson (Join-Path $paths.State 'current-intake.json')).new_hashes.Count 0 '놓침 뒤 발신 차단 유지'
    Assert-F16 (Invoke-F16Intake).unreadable_count 0 '놓친 구간의 읽기 불가도 중복 없음'
    Write-F16View @()
    $empty = Invoke-F16Intake
    Assert-F16 $empty.rooms[0].kakao_versions.Count 1 '빈 화면에도 버전 메타데이터 기록'
    Write-KakaoAtomic (Join-Path $adapter 'fail') '합성 실패'
    $failure = Invoke-F16Intake
    Assert-F16 $failure.rooms[0].status 'read_error' '화면 오류는 숨기지 않음'
    Assert-F16 $failure.rooms[0].kakao_versions.Count 1 '화면 오류에도 확인한 버전 기록'
    [IO.File]::Delete((Join-Path $adapter 'fail'))
    [IO.File]::Delete((Join-Path $adapter 'fixture.meta.json'))
    $noVersion = Invoke-F16Intake
    Assert-F16 $noVersion.rooms[0].status 'ok' '버전 못 읽어도 수집 성공'
    Assert-F16 $noVersion.rooms[0].kakao_versions.Count 0 '버전 확인 불가를 빈 목록으로 기록'
    Assert-F16 @(Get-ChildItem -LiteralPath $paths.State -Filter '*.meta.json').Count 0 '임시 버전 파일 회수'
    $saved = @(Read-KakaoJsonLines $second.messages_path | Where-Object { $_.message_type -ceq 'unreadable' })
    Assert-F16 $saved.Count 3 '읽기 불가 수집 레코드 수'
    Assert-F16 @($saved | Where-Object { $_.text -cne '읽지 못한 글' }).Count 0 '수집 결과에 읽지 못한 본문을 넣지 않음'
    Assert-F16 @($saved | Where-Object { $_.screen_kind -cne 'unreadable' }).Count 0 '레코드에 화면 종류 보존'
    Write-KakaoAtomic (Join-Path $paths.State 'pending-intake.json') (ConvertTo-Json -InputObject @{ messages = @($saved[0]); room_starts = @(); day = $second.day } -Depth 8)
    $recovered = Invoke-F16Intake
    Assert-F16 $recovered.recovered_count 1 '중단된 읽기 불가 수집을 복구'
    Assert-F16 $recovered.rooms[0].unreadable_count 1 '복구한 읽기 불가도 방별 건수에 포함'
    Assert-F16 $recovered.rooms[0].unreadable_notice.Contains('1건') $true '복구한 읽기 불가 안내도 보존'
    Assert-F16 (Read-KakaoJson (Join-Path $paths.State 'current-intake.json')).new_hashes.Count 0 '복구한 읽기 불가도 발신 후보에서 제외'
} finally {
    Remove-Variable -Name F16VersionFailure -Scope Global -ErrorAction SilentlyContinue
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
}
"통과: $checks 개 확인. 읽지 못한 글, 분리된 화면 구조, 사진 표시, 정상 연결과 실제 놓침, 문의처와 실행 파일 버전을 합성 자료로 확인했습니다."
