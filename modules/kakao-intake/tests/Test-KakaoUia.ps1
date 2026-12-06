[CmdletBinding()]
param()

$source = Join-Path (Split-Path $PSScriptRoot) 'scripts'
. (Join-Path $source 'common.ps1')
. (Join-Path (Join-Path (Join-Path $source 'adapters') 'uia') 'parser.ps1')

$checks = 0
function Assert-Uia {
    param($Actual, $Expected, [string]$Label)
    $script:checks++
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대값 [$Expected], 결과 [$Actual]" }
}

function New-ItemFixture {
    param([string]$Name, [string]$Value, [switch]$Message)
    [pscustomobject]@{ name = $Name; value = $Value; is_message = [bool]$Message }
}

$room = '○○센터 화면 읽기 시험방'
$body = "첫 줄, 쉼표`r`n둘째 줄 🙂 https://example.com"
$items = @(
    (New-ItemFixture '2026년 12월 2일 수요일'),
    (New-ItemFixture '홍길동님이 ○○님을 초대했습니다.'),
    (New-ItemFixture "홍길동, $body, 리액션 2, 오후 8:01" $body -Message),
    (New-ItemFixture '내가 쓴 글, 오후 8:02' '내가 쓴 글' -Message),
    (New-ItemFixture '홍길동, 사진, 오후 8:03' -Message),
    (New-ItemFixture '읽지 않음 4')
)
$rows = @(ConvertFrom-KakaoUiaItems $room $items)
Assert-Uia $rows.Count 6 'UIA 표시 개수'
Assert-Uia (($rows | ForEach-Object { $_.message_type }) -join ',') 'system,system,user,self,attachment,system' '유형 구분'
Assert-Uia $rows[2].text ($body.Replace("`r`n", "`n")) 'Edit Value의 원문 보존'
Assert-Uia $rows[2].sender '홍길동' '보낸 사람 구분'
Assert-Uia $rows[3].sender '[나]' '보낸 사람 표시가 없는 내 글 구분'
Assert-Uia $rows[4].text '사진' '사진은 표시만 기록'
$folded = (New-ItemFixture '내 긴 글, 전체보기, 오후 8:04' '내 긴 글' -Message)
$folded | Add-Member NoteProperty full_view $true
$foldedRows = @(ConvertFrom-KakaoUiaItems $room @($folded, (New-ItemFixture '내 짧은 글, 오후 8:05' '내 짧은 글' -Message)))
Assert-Uia $foldedRows[0].message_type 'self' '접힌 글도 내 글로 구분'
Assert-Uia $foldedRows[0].full_view $true '해당 글의 전체보기 표식'
Assert-Uia $foldedRows[1].full_view $false '다른 글에 전체보기 표식을 넘기지 않음'
$prefix = "긴 글 첫 줄`n" + ('가' * 492)
$folded = New-ItemFixture "$prefix, 오후 8:06" "${prefix}..." -Message
$folded | Add-Member NoteProperty full_view $true
$normal = @(ConvertFrom-KakaoUiaItems $room @($folded))
Assert-Uia $normal[0].screen_kind 'unreadable' '접힌 불완전 본문은 읽지 못한 글로 남김'
$foldedRows = @(ConvertFrom-KakaoUiaItems $room @($folded) -IncludeFoldedSelf)
Assert-Uia $foldedRows.Count 1 '공지 확인에서만 접근성 이름 사용'
Assert-Uia $foldedRows[0].message_type 'self' '내 글 접힘'
Assert-Uia $foldedRows[0].text $prefix '접힌 글 접근성 이름의 정확한 본문'
Assert-Uia $foldedRows[0].full_view $true '접힌 글의 해당 전체보기'
$folded.name = "홍길동, $prefix, 오후 8:06"
Assert-Uia @(ConvertFrom-KakaoUiaItems $room @($folded) -IncludeFoldedSelf)[0].screen_kind 'unreadable' '다른 사람의 접힌 글은 읽지 못한 글'
$folded.name = "$prefix, 오후 8:06"
$folded.full_view = $false
Assert-Uia @(ConvertFrom-KakaoUiaItems $room @($folded) -IncludeFoldedSelf)[0].screen_kind 'unreadable' '해당 전체보기 없으면 읽지 못한 글'
Assert-Uia $rows[0].time.Substring(0, 10) '2026-12-02' '날짜 구분선 반영'
Assert-Uia $rows[-1].time_source 'previous_context' '시각 없는 읽지 않음 표시'
$midnight = @(ConvertFrom-KakaoUiaItems $room @(
    (New-ItemFixture '홍길동, 어제 글, 오후 11:59' '어제 글' -Message),
    (New-ItemFixture '홍길동, 오늘 글, 오전 12:01' '오늘 글' -Message)
) ([DateTimeOffset]::new(2026, 12, 3, 0, 10, 0, [TimeSpan]::Zero)))
Assert-Uia $midnight[0].time.Substring(0, 16) '2026-12-02T23:59' '날짜 줄 없이 자정 전 글 시각'
Assert-Uia $midnight[1].time.Substring(0, 16) '2026-12-03T00:01' '날짜 줄 없이 자정 뒤 글 시각'

$root = Join-Path ([IO.Path]::GetTempPath()) "staff-uia-$([Guid]::NewGuid().ToString('N'))"
try {
    $org = Join-Path (Join-Path $root '기관설정') '카톡'
    $null = [IO.Directory]::CreateDirectory($org)
    $scripts = Join-Path $root 'scripts'
    Copy-Item -LiteralPath $source -Destination $scripts -Recurse
    $adapter = Join-Path (Join-Path $scripts 'adapters') 'uia'
    # 시험 복사본은 합성 UIA 출력만 읽는다. 데스크톱과 실제 전송 경로에는 연결하지 않는다.
    $stub = @'
param($Room, $ExpectMembers, $Since, $Out)
if ($ExpectMembers -ne 2) { throw '참여자 수 불일치' }
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'fixture.jsonl') -Destination $Out
'@
    [IO.File]::WriteAllText((Join-Path $adapter 'read.ps1'), $stub, [Text.UTF8Encoding]::new($true))
    [IO.File]::WriteAllText((Join-Path $adapter 'send.ps1'), "throw '발신해서는 안 됩니다.'")
    $settings = @{ auto_reply_enabled = $false; rooms = @(@{ name = $room; members = 2; adapter = 'uia' }) }
    [IO.File]::WriteAllText((Join-Path $org '방목록.json'), (ConvertTo-Json -InputObject $settings -Depth 4))
    $day = ([datetime]::Today).ToString('yyyy년 M월 d일')
    $date = New-ItemFixture ($day + ' ' + @('일','월','화','수','목','금','토')[[int][datetime]::Today.DayOfWeek] + '요일')
    $a = New-ItemFixture '홍길동, 시작 글, 오전 9:00' '시작 글' -Message
    $b = New-ItemFixture '홍길동, 같은 글, 오전 9:01' '같은 글' -Message
    $c = New-ItemFixture '홍길동, 보이지 않았던 글, 오전 9:10' '보이지 않았던 글' -Message
    $d = New-ItemFixture '홍길동, 연결 후 새 글, 오전 9:11' '연결 후 새 글' -Message
    $e = New-ItemFixture '홍길동, 다음 새 글, 오전 9:12' '다음 새 글' -Message

    function Write-View {
        param([object[]]$View)
        # 실제 화면처럼 글마다 위쪽 좌표를 준다.
        $placed = @(for ($n = 0; $n -lt $View.Count; $n++) {
            $copy = $View[$n].PSObject.Copy()
            $copy | Add-Member -NotePropertyName top -NotePropertyValue ($n * 40) -Force
            $copy | Add-Member -NotePropertyName bottom -NotePropertyValue (($n + 1) * 40) -Force
            $copy
        })
        $output = @(ConvertFrom-KakaoUiaItems -Room $room -Items $placed |
            ForEach-Object { ConvertTo-Json -InputObject $_ -Compress })
        [IO.File]::WriteAllLines((Join-Path $adapter 'fixture.jsonl'), [string[]]$output)
    }
    function Invoke-UiaIntake {
        ConvertFrom-KakaoJson (& (Join-Path $scripts 'intake.ps1') -WorkDir $root)
    }
    function Invoke-UiaCollector { & (Join-Path $scripts 'collector-run.ps1') -WorkDir $root }

    Write-View @($date, $a, $b)
    Invoke-UiaCollector
    $paths = Get-KakaoPaths $root
    $receiptPath = Join-Path $paths.State 'current-intake.json'
    Assert-Uia ([IO.File]::Exists($receiptPath)) $false '읽기 수집기는 발신용 회차를 쓰지 않음'
    Assert-Uia ([IO.File]::Exists((Join-Path $paths.State 'sent.jsonl'))) $false '읽기 수집기는 발신 기록을 열지 않음'
    $first = Invoke-UiaIntake
    Assert-Uia $first.new_count 0 '처음 읽을 때 보이던 글 제외'
    Assert-Uia $first.rooms[0].gap $false '기준 시작은 누락 아님'

    # 같은 분과 문구여도 앞의 문맥으로 지난 위치를 찾고 새 글 한 건만 건넨다.
    Write-View @($date, $a, $b, $b)
    $previousReceipt = [IO.File]::ReadAllText($receiptPath)
    Invoke-UiaCollector
    Invoke-UiaCollector
    Assert-Uia ([IO.File]::ReadAllText($receiptPath)) $previousReceipt '수집기가 정리 회차를 덮지 않음'
    $second = Invoke-UiaIntake
    Assert-Uia $second.new_count 1 '수집기에서 읽은 같은 분의 두 번째 같은 글 한 건'
    Assert-Uia $second.rooms[0].members_verified $true '인원 수 확인'
    Assert-Uia (Invoke-UiaIntake).new_count 0 '반복 검사에서 중복 없음'

    # 스케줄러가 화면을 먼저 읽고 나서 Claude가 읽어도 누락 표시를 전달한다.
    Write-View @($date, $c)
    Invoke-UiaCollector
    Write-View @($date, $c, $d)
    $gap = Invoke-UiaIntake
    Assert-Uia $gap.rooms[0].gap $true '아래로 잘려 지난 마지막 글 없음'
    Assert-Uia $gap.rooms[0].reason.Contains('이 구간은 카톡에서 직접 확인해 주세요') $true '누락 안내'
    Assert-Uia $gap.new_count 1 '다시 이어진 구간의 글은 초안으로 수집'
    Assert-Uia (Read-KakaoJson $receiptPath).new_hashes.Count 0 '누락 회차의 새 글은 발신 후보에서 제외'
    $gapRows = @(Read-KakaoJsonLines $gap.messages_path)
    Assert-Uia @($gapRows | Where-Object { $_.text -ceq '보이지 않았던 글' }).Count 0 '연결이 끊긴 화면을 새 기준으로만 삼음'

    Write-View @($date, $c, $d, $e)
    $next = Invoke-UiaIntake
    Assert-Uia $next.rooms[0].gap $true '이전 누락 안내를 전달한 뒤에도 사람 확인 전 차단 유지'
    Assert-Uia $next.new_count 1 '이어서 새 글 하나 수집'
    Assert-Uia (Read-KakaoJson $receiptPath).new_hashes.Count 0 '사람 확인 전에는 이어진 새 글도 초안으로만 전달'
    $resumed = ConvertFrom-KakaoJson (& (Join-Path $scripts 'resume-uia-gap.ps1') -WorkDir $root -Room $room -GapReviewed -ReviewNote '합성 누락 구간 확인')
    Assert-Uia $resumed.result 'gap_recovery_completed' '사람 확인 뒤 점검 기록과 함께 재개'
    $f = New-ItemFixture '홍길동, 확인 뒤 새 글, 오전 9:13' '확인 뒤 새 글' -Message
    Write-View @($date, $c, $d, $e, $f)
    $safe = Invoke-UiaIntake
    Assert-Uia $safe.rooms[0].gap $false '확인 뒤 새 화면 추적'
    Assert-Uia (Read-KakaoJson $receiptPath).new_hashes.Count 1 '확인 뒤 새 글만 발신 후보'

    # 검수 재현: 파서의 본문 지문만으로 반복 인사를 고유한 글처럼 연결하면 안 된다.
    . (Join-Path $source 'uia-inbox.ps1')
    function New-AnchorState {
        [pscustomobject]@{ started = $false; anchors = @(); pending = @(); latest = [DateTimeOffset]::MinValue.ToString('o'); floor = [DateTimeOffset]::MinValue.ToString('o'); gap = $false }
    }
    $fixedNow = [DateTimeOffset]::new(2026, 12, 2, 9, 3, 0, [TimeSpan]::Zero)
    foreach ($repeat in @('네', '감사합니다', '확인했습니다', '감사합니다^^', '좋습니다')) {
        $notice = New-ItemFixture '홍길동, 안내 글, 오전 9:00' '안내 글' -Message
        $ack = New-ItemFixture "홍길동, $repeat, 오전 9:01" $repeat -Message
        $question = New-ItemFixture '홍길동, 새 질문, 오전 9:02' '새 질문' -Message
        $before = @(ConvertFrom-KakaoUiaItems $room @($notice, $ack, $ack) $fixedNow)
        $after = @(ConvertFrom-KakaoUiaItems $room @($ack, $ack, $question) $fixedNow)
        $state = New-AnchorState
        Update-KakaoUiaRoom $state $before
        Update-KakaoUiaRoom $state $after
        Assert-Uia $state.gap $true "반복 $repeat 만 겹치는 이동 화면은 누락 가능성"
        Assert-Uia $state.pending.Count 0 "반복 $repeat 연결로 새 글 확정하지 않음"
    }
    $single = New-ItemFixture '홍길동, 네, 오전 9:01' '네' -Message
    $before = @(ConvertFrom-KakaoUiaItems $room @($single) $fixedNow)
    $state = New-AnchorState
    Update-KakaoUiaRoom $state $before
    Update-KakaoUiaRoom $state @(ConvertFrom-KakaoUiaItems $room @($single) $fixedNow)
    Assert-Uia $state.gap $false '바뀌지 않은 반복 화면은 그대로 보관'
    $long = New-ItemFixture '홍길동, 행사 장소 안내를 확인해 주세요, 오전 9:01' '행사 장소 안내를 확인해 주세요' -Message
    $state = New-AnchorState
    Update-KakaoUiaRoom $state @(ConvertFrom-KakaoUiaItems $room @($long) $fixedNow)
    Update-KakaoUiaRoom $state @(ConvertFrom-KakaoUiaItems $room @($long, $question) $fixedNow.AddDays(1))
    Assert-Uia $state.gap $true '날짜 없는 같은 시각과 본문도 다른 날짜면 누락 가능성'
} finally {
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
}
"통과: $checks 개 확인. 화면 요소의 글 유형, 첫 기준, 화면 누락 감지와 수집기 인계를 합성 자료로 확인했습니다."
