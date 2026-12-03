[CmdletBinding()]
param()

# 공개 검사기는 이 시험을 -NoProfile 새 프로세스에서 실행한다.
# 부모가 common.ps1을 아직 읽지 않은 경우와 읽은 경우를 모두 시험한다.
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$source = Join-Path (Split-Path $PSScriptRoot) 'scripts'
$root = Join-Path ([IO.Path]::GetTempPath()) "staff-adapter-scope-$([Guid]::NewGuid().ToString('N'))"
$utf8 = [Text.UTF8Encoding]::new($false)
$bom = [Text.UTF8Encoding]::new($true)
$room = '○○센터 합성 방'
$body = "합성 공지 🙂`n둘째 줄"
$checks = 0

function Assert-Scope {
    param($Actual, $Expected, [string]$Label)
    $script:checks++
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대값 [$Expected], 결과 [$Actual]" }
}

function Test-Precheck {
    param([string]$Label)
    $result = & (Join-Path $uia 'precheck.ps1') -Room $room -ExpectMembers 2 -Text $body | ConvertFrom-Json
    Assert-Scope $result.success $true "$Label 화면 읽기 성공"
    Assert-Scope $result.input_empty $true "$Label 빈 입력칸"
    Assert-Scope $result.same_text_visible $true "$Label 해시를 계산하는 실제 화면 파서"
    Assert-Scope $result.send_ready $true "$Label 전송 버튼 확인"
    Assert-Scope $result.send_enabled $false "$Label 빈 입력칸의 비활성은 기록만 함"
    Assert-Scope $result.members 2 "$Label 방 인원"
}

try {
    [void][IO.Directory]::CreateDirectory($root)
    $scripts = Join-Path $root 'scripts'
    Copy-Item -LiteralPath $source -Destination $scripts -Recurse
    $uia = Join-Path $scripts 'adapters/uia'
    $fake = Join-Path $scripts 'adapters/fake'
    # 실제 파서와 공통 해시 함수는 그대로 둔다. 화면에서 가져오는 값만 합성 자료로 교체한다.
    $windowPath = Join-Path $uia 'window.ps1'
    [IO.File]::AppendAllText($windowPath, @'

function Get-KakaoUiaRoom {
    param([string]$Room)
    [pscustomobject]@{ room = $Room; members = 2 }
}
function Get-KakaoUiaItems {
    param($Target)
    [pscustomobject]@{ name = '2026년 12월 2일 수요일'; value = $null; is_message = $false }
    [pscustomobject]@{ name = "합성 공지 🙂`n둘째 줄, 오후 8:02"; value = "합성 공지 🙂`n둘째 줄"; is_message = $true }
}
'@, $bom)
    # 입력칸·버튼은 읽기만 가능하며 실제 데스크톱에 접근하지 않는다.
    $composePath = Join-Path $uia 'compose.ps1'
    [IO.File]::AppendAllText($composePath, @'

function Get-KakaoUiaInput {
    param($Target)
    $value = [pscustomobject]@{ Current = [pscustomobject]@{ Value = '' } }
    $value | Add-Member ScriptMethod SetValue { throw '합성 시험에서 입력칸을 수정하면 안 됩니다.' }
    $value
}
function Get-KakaoUiaSendButton { param($Target) return [pscustomobject]@{ Current = [pscustomobject]@{ IsEnabled = $false } } }
function Get-KakaoUiaSendPattern {
    param($Button)
    $value = [pscustomobject]@{}
    $value | Add-Member ScriptMethod Invoke { throw '합성 시험에서 발신하면 안 됩니다.' }
    $value
}
'@, $bom)
    Assert-Scope ($null -eq (Get-Command Get-KakaoHash -ErrorAction SilentlyContinue)) $true '부모 공통 함수 없음'
    Test-Precheck '공통 파일을 읽지 않은 부모'
    $inspect = & (Join-Path $uia 'inspect.ps1') -Room $room | ConvertFrom-Json
    Assert-Scope $inspect.success $true '독립 UIA 방 확인'
    Assert-Scope $inspect.members 2 '독립 UIA 방 인원 확인'
    $out = Join-Path $root 'uia-rows.jsonl'
    & (Join-Path $uia 'read.ps1') -Room $room -ExpectMembers 2 -Since ([DateTimeOffset]::MinValue) -Out $out
    $rows = @(Get-Content -LiteralPath $out -Encoding UTF8 | ForEach-Object { ConvertFrom-Json $_ })
    Assert-Scope $rows.Count 2 '독립 UIA 읽기'
    Assert-Scope $rows[1].text $body '독립 UIA 읽기의 원문'
    Assert-Scope ($rows[1].raw_id -cmatch '^[a-f0-9]{64}$') $true '독립 UIA 읽기의 해시'
    $fixture = Join-Path $root 'fake.json'
    $message = @{ room = $room; text = $body; time = '2026-12-02T20:02:00+09:00'; sender = '[나]' }
    $data = @{ observed = @(@{ room = $room; members = 2 }); messages = @($message); own_texts = @($body) }
    [IO.File]::WriteAllText($fixture, (ConvertTo-Json $data -Depth 5), $utf8)
    $view = & (Join-Path $fake 'precheck.ps1') -Room $room -ExpectMembers 2 -Text $body -InputPath $fixture | ConvertFrom-Json
    Assert-Scope $view.success $true '독립 모의 화면 점검'
    Assert-Scope $view.same_text_visible $true '독립 모의 화면 중복 확인'
    $inspect = & (Join-Path $fake 'inspect.ps1') -Room $room -InputPath $fixture | ConvertFrom-Json
    Assert-Scope $inspect.success $true '독립 모의 방 확인'
    $fakeOut = Join-Path $root 'fake-rows.jsonl'
    & (Join-Path $fake 'read.ps1') -Room $room -Since ([DateTimeOffset]::MinValue) -Out $fakeOut -InputPath $fixture
    $row = ConvertFrom-Json ([IO.File]::ReadAllText($fakeOut, $utf8))
    Assert-Scope $row.text $body '독립 모의 읽기의 원문'
    $before = [IO.File]::ReadAllText($fixture, $utf8)
    $blocked = & (Join-Path $fake 'send.ps1') -Room $room -ExpectMembers 2 -Text $body -InputPath $fixture | ConvertFrom-Json
    Assert-Scope $blocked.evidence 'send_reservation_rejected' '독립 모의 발신은 승인 없으면 차단'
    Assert-Scope ([IO.File]::ReadAllText($fixture, $utf8)) $before '합성 자료 변경 없음'
    $blocked = & (Join-Path $uia 'send.ps1') -Room $room -ExpectMembers 2 -Text $body | ConvertFrom-Json
    Assert-Scope $blocked.evidence 'send_reservation_rejected' '독립 UIA 발신은 승인 없으면 차단'
    Assert-Scope ($null -eq (Get-Command Get-KakaoHash -ErrorAction SilentlyContinue)) $true '자식 함수가 부모로 새지 않음'
    # 원래 장애처럼 부모에서만 읽은 공통 변수가 있어도 자식은 다시 초기화해야 한다.
    . (Join-Path $scripts 'common.ps1')
    Test-Precheck '공통 파일을 읽은 부모'
    Write-Output "카톡 어댑터 독립 실행 시험 $checks 건 통과."
} finally {
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
}
