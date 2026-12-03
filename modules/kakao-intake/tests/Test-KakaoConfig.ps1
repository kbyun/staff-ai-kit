[CmdletBinding()]
param([string]$ConfigDir)

$moduleRoot = Split-Path $PSScriptRoot
$scriptRoot = Join-Path $moduleRoot 'scripts'
. (Join-Path $scriptRoot 'common.ps1')
. (Join-Path $scriptRoot 'reply-policy.ps1')
if ([string]::IsNullOrWhiteSpace($ConfigDir)) {
    $repoRoot = Split-Path (Split-Path $moduleRoot)
    $ConfigDir = Join-Path (Join-Path $repoRoot 'org-template') '카톡'
}
$root = Join-Path ([IO.Path]::GetTempPath()) ("staff-kakao-config-$([Guid]::NewGuid().ToString('N'))")
$checks = 0
function Confirm-Config {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
    $script:checks++
}
try {
    $org = Join-Path (Join-Path $root '기관설정') '카톡'
    $inbox = Join-Path (Join-Path (Join-Path $root '내설정') '카톡') '내보낸대화'
    $null = [IO.Directory]::CreateDirectory($org)
    $null = [IO.Directory]::CreateDirectory($inbox)
    foreach ($name in @('방목록.json', '자동답장_기준.md')) {
        Copy-Item -LiteralPath (Join-Path $ConfigDir $name) -Destination (Join-Path $org $name)
    }
    $paths = Get-KakaoPaths $root
    $settings = Read-KakaoSettings $paths
    Confirm-Config (-not (Get-KakaoFlag $settings 'auto_reply_enabled' $true)) '초안 설정의 전체 자동 답장은 꺼져 있어야 합니다.'
    Confirm-Config (-not (Get-KakaoFlag $settings 'notice_send_enabled' $false)) '초안 설정의 전체 공지 보내기는 꺼져 있어야 합니다.'
    $policyText = [IO.File]::ReadAllText($paths.Rules, $script:KakaoUtf8)
    $blocks = [regex]::Matches($policyText, '(?ms)^\x60{3}kakao-auto-reply-json[ \t]*\r?\n(?<json>.*?)^\x60{3}[ \t]*\r?$')
    Confirm-Config ($blocks.Count -eq 1) '적용 규칙 상자는 하나여야 합니다.'
    $policy = ConvertFrom-KakaoJson $blocks[0].Groups['json'].Value
    Confirm-Config ($policy.rules -is [array] -and $policy.rules.Count -eq 0) '초안 설정의 적용 규칙은 비워 두어야 합니다.'
    $testNow = ConvertTo-KakaoTime '2099-03-15T08:00:00+09:00'
    $message = [pscustomobject]@{ room = '○○센터 봄 캠프 시험방'; message_type = 'user'; text = '장소가 어디인가요?'; time = $testNow.ToString('o') }
    Confirm-Config ((Get-KakaoReply $paths $message 'spring-place' $testNow).reason -ceq 'no_matching_rule') '빈 적용 기준을 실제 답장 검증기가 읽지 못했습니다.'

    $intakeRooms = @($settings.rooms | Where-Object { Get-KakaoFlag $_ 'intake' $true })
    foreach ($room in $settings.rooms) {
        Confirm-Config (-not (Get-KakaoFlag $room 'auto_reply' $true)) '초안의 방별 자동 답장도 꺼져 있어야 합니다.'
        Confirm-Config (-not (Get-KakaoFlag $room 'notice' $false)) '초안의 방별 공지 보내기도 꺼져 있어야 합니다.'
        if (-not (Get-KakaoFlag $room 'intake' $true)) { continue }
        Confirm-Config ((Get-KakaoAdapterId $room) -ceq 'export-file') '예시의 읽기 방식이 다릅니다.'
        # 원본 설정을 고치지 않고 설정에 적힌 위치에 합성 내보내기만 만든다.
        $file = Join-Path $root ($room.input_file.Replace('\', '/'))
        $null = [IO.Directory]::CreateDirectory((Split-Path $file))
        $sample = "$($room.name) 님과 카카오톡 대화`n저장한 날짜 : 합성 시험`n`n--------------- 2099년 3월 15일 ---------------`n[홍길동] [7:55] 장소가 어디인가요?`n"
        [IO.File]::WriteAllText($file, $sample, $script:KakaoUtf8)
    }
    $result = ConvertFrom-KakaoJson (& (Join-Path $scriptRoot 'intake.ps1') -WorkDir $root -Since '2099-03-15T00:00:00+09:00')
    Confirm-Config ($result.rooms.Count -eq $intakeRooms.Count) '수집기가 설정의 방 개수를 다르게 읽었습니다.'
    Confirm-Config (@($result.rooms | Where-Object { $_.status -cne 'ok' }).Count -eq 0) '기관 설정으로 합성 파일을 수집하지 못했습니다.'
    Confirm-Config ($result.new_count -eq $intakeRooms.Count) '합성 글 수가 다릅니다.'

    # 안내용 일반 JSON 예시는 실제 적용 상자와 분리해 임시 복사본에서만 검증한다.
    $examples = [regex]::Matches($policyText, '(?ms)^\x60{3}json[ \t]*\r?\n(?<json>.*?)^\x60{3}[ \t]*\r?$')
    Confirm-Config ($examples.Count -eq 1) '유형별 규칙 예시 상자가 필요합니다.'
    $examplePolicy = ConvertFrom-KakaoJson $examples[0].Groups['json'].Value
    Confirm-Config ($examplePolicy.rules.Count -eq 3) '장소·시작 시간·준비물 예시가 필요합니다.'
    $notice = [regex]::Match($policyText, '(?ms)^\x60{4}markdown\r?\n(?<source>.*?)^\x60{4}[ \t]*\r?$').Groups['source'].Value
    Confirm-Config (-not [string]::IsNullOrWhiteSpace($notice)) '공지 정보 상자가 있는 예시가 필요합니다.'
    foreach ($rule in $examplePolicy.rules) {
        $file = Join-Path $root $rule.notice_file
        $null = [IO.Directory]::CreateDirectory((Split-Path $file))
        [IO.File]::WriteAllText($file, $notice, $script:KakaoUtf8)
    }
    $fence = [string][char]96 * 3
    [IO.File]::WriteAllText($paths.Rules, "$($fence)kakao-auto-reply-json`n$($examples[0].Groups['json'].Value)`n$fence`n", $script:KakaoUtf8)
    foreach ($rule in $examplePolicy.rules) {
        $message.room = $rule.room
        $message.text = $rule.questions[0]
        $reply = Get-KakaoReply $paths $message $rule.id $testNow
        Confirm-Config ($reply.reason -ceq 'eligible') '규칙 예시의 공지 메타데이터·줄 번호·답 구조가 일치하지 않습니다.'
        Confirm-Config ($reply.text -ceq $rule.notice_line) '규칙 예시의 답이 공지 원문과 다릅니다.'
    }
    Write-Output "통과: 설정 $checks 개 확인. 원본을 고치지 않고 수집기·답장 검증기와 세 유형 예시를 실행했습니다."
} finally {
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
