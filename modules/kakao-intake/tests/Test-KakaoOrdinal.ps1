[CmdletBinding()]
param()

$source = Join-Path (Split-Path -Parent $PSScriptRoot) 'scripts'
$uia = Join-Path $source 'adapters/uia'
. (Join-Path $source 'common.ps1')
. (Join-Path $source 'notice-common.ps1')
. (Join-Path $uia 'compose.ps1')

function Assert-Ordinal {
    param([bool]$Passed, [string]$Label)
    if (-not $Passed) { throw "$Label 실패" }
}

# 발신 함수만 불러와 합성 입력칸과 버튼을 쓴다. 실제 어댑터 진입부는 실행하지 않는다.
$tokens = $null
$errors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $uia 'send.ps1'), [ref]$tokens, [ref]$errors)
$sender = $ast.Find({
    param($node)
    $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Send-KakaoUiaMessage'
}, $false)
Assert-Ordinal ($errors.Count -eq 0 -and $null -ne $sender) '발신 함수 읽기'
. ([scriptblock]::Create($sender.Extent.Text))

function Start-Sleep { param([int]$Milliseconds) }
function Get-KakaoUiaRoom {
    param([string]$Room)
    [pscustomobject]@{ room = $Room; members = 2; handle = 1 }
}
function Test-KakaoPermitActive { param($Permit) $true }
# 기관 규칙과 검토 근거의 검사는 Test-KakaoNotice의 관문 연결 시험에서 실행한다.
function Get-KakaoNoticePreinvokeBlock { param($Permit) }
function Get-KakaoUiaInput { param($Target) $script:fixture.Edit }
function Get-KakaoUiaRows {
    param($Target, [switch]$IncludeFoldedSelf)
    if ($script:fixture.Invokes -eq 1) {
        [pscustomobject]@{ message_type = 'self'; text = $script:fixture.Sent; raw_id = ('a' * 64); full_view = $false }
    }
}
# 답장·수정 띠 검사는 Test-KakaoUiaCompose에서 실제 함수로 확인한다. 여기서는 띠가 없는 입력칸이다.
function Get-KakaoUiaComposeMode { param($Target) }
function Get-KakaoUiaSendButton {
    param($Target)
    [pscustomobject]@{ Current = [pscustomobject]@{ IsEnabled = $true } }
}
function Get-KakaoUiaSendPattern {
    param($Button)
    # 첫 입력 대조가 끝난 뒤 마지막 대조 직전에만 값을 바꾼다.
    if ($null -ne $script:fixture.LateText) { $script:fixture.Edit.Current.Value = $script:fixture.LateText }
    $pattern = [pscustomobject]@{}
    $pattern | Add-Member ScriptMethod Invoke {
        $script:fixture.Invokes++
        $script:fixture.Sent = $script:fixture.Edit.Current.Value
        $script:fixture.Edit.Current.Value = ''
    }
    return $pattern
}
function Invoke-SyntheticSend {
    param([string]$Kind, [string]$Text, $LateText, $Existing = '')
    $script:fixture = @{ Invokes = 0; Sent = $null; LateText = $LateText }
    $script:fixture.Edit = [pscustomobject]@{ Current = [pscustomobject]@{ Value = $Existing } }
    $script:fixture.Edit | Add-Member ScriptMethod SetValue { param($Value) $this.Current.Value = $Value }
    $Room = '○○ 합성 시험방'
    $ExpectMembers = 2
    $permit = @{ kind = $Kind }
    return Send-KakaoUiaMessage
}

$zwsp = [string][char]0x200B
$zwj = [string][char]0x200D
$acute = [string][char]0x0301
$fullwidthA = [string][char]0xFF21
$cases = @(
    @{ Name = '폭 없는 공백'; Expected = 'Ab'; Changed = "A${zwsp}b" }
    @{ Name = '결합용 문자 위치'; Expected = "A${zwj}bc"; Changed = "Ab${zwj}c" }
    @{ Name = '한글과 결합 악센트'; Expected = '가A'; Changed = "가${acute}A" }
    @{ Name = '전각과 반각'; Expected = 'Ab'; Changed = "${fullwidthA}b" }
    @{ Name = '대소문자'; Expected = 'Ab'; Changed = 'ab' }
)

foreach ($case in $cases) {
    $expectedRoom = '○○ ' + $case.Expected
    $otherRoom = '○○ ' + $case.Changed
    $receipt = [pscustomobject]@{ success = $true; room = $otherRoom; members = 2 }
    Assert-Ordinal ($null -eq (Get-KakaoExactRoomMembers $receipt $expectedRoom)) "$($case.Name) 방 이름 결속"
    $receipt.room = $expectedRoom
    Assert-Ordinal ((Get-KakaoExactRoomMembers $receipt $expectedRoom) -eq 2) '같은 방 이름은 인원 확인'
    $otherRow = [pscustomobject]@{ message_type = 'self'; text = $case.Changed; full_view = $false }
    Assert-Ordinal (-not (Test-KakaoUiaOwnText $otherRow $case.Expected)) "$($case.Name) 화면 글 대조"
    $otherRow.full_view = $true
    Assert-Ordinal (-not (Test-KakaoUiaOwnText $otherRow ($case.Expected + ' 뒤 글') -AllowPrefix)) "$($case.Name) 앞부분 대조"
    Assert-Ordinal (-not (Test-KakaoUiaOwnText $otherRow $case.Expected -AllowPrefix)) "$($case.Name) 중복 대조"

    $otherRow.text = $case.Expected
    Assert-Ordinal (Test-KakaoUiaOwnText $otherRow ($case.Expected + ' 뒤 글') -AllowPrefix) '같은 앞부분 확인'
    Assert-Ordinal (Test-KakaoUiaOwnText $otherRow $case.Expected -AllowPrefix) '같은 글 중복 확인'

    foreach ($kind in @('notice', 'auto_reply')) {
        $result = Invoke-SyntheticSend $kind $case.Expected $case.Changed
        Assert-Ordinal ($script:fixture.Invokes -eq 0 -and $result.not_sent -and
            $result.evidence -eq 'input_value_mismatch') "$kind $($case.Name) 마지막 입력 대조"
        Assert-Ordinal (-not $result.input_cleared -and [string]::Equals(
            $script:fixture.Edit.Current.Value, $case.Changed, [StringComparison]::Ordinal)) "$kind 바뀐 입력 보호"
    }
}
foreach ($kind in @('notice', 'auto_reply')) {
    foreach ($existing in @($zwsp, $zwj, $null)) {
        $result = Invoke-SyntheticSend $kind 'Ab' $null $existing
        Assert-Ordinal ($script:fixture.Invokes -eq 0 -and $result.evidence -eq 'input_not_empty') "$kind 입력칸이 비었는지 대조"
    }
    $result = Invoke-SyntheticSend $kind "첫 줄`r`n둘째 줄" $null
    Assert-Ordinal ($script:fixture.Invokes -eq 1 -and $result.success) "$kind 동일 글과 줄바꿈 확인"
}
$known = [pscustomobject]@{ raw_id = 'a' * 64 }
$new = [pscustomobject]@{ raw_id = 'b' * 64 }
$similarId = [pscustomobject]@{ raw_id = ('a' * 32) + $zwsp + ('a' * 32) }
Assert-Ordinal (-not (Test-KakaoUiaOneNewOwnRow @($known) @($similarId, $new))) '화면 글 식별자 대조'
Assert-Ordinal (Test-KakaoUiaOneNewOwnRow @($known) @($known, $new)) '정확한 화면 글 식별자'
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-ordinal-' + [Guid]::NewGuid().ToString('N'))
try {
    $null = [IO.Directory]::CreateDirectory($root)
    $paths = @{ State = $root; Results = $root }
    $day = [datetime]::Today.ToString('yyyy-MM-dd')
    $batch = [ordered]@{ batch_id = 'a' * 32; day = $day; created_at = [DateTimeOffset]::UtcNow.ToString('o')
        new_hashes = @('b' * 64); invalidated_rooms = @(, @('Ab', '다른 방')) }
    $path = Join-Path $root 'current-intake.json'
    Write-KakaoAtomic $path (ConvertTo-Json -InputObject $batch -Depth 8 -Compress)
    Assert-Ordinal (-not (Test-KakaoCurrentBatch $paths $batch.batch_id $day $batch.new_hashes[0] 'Ab')) '이전 기록의 중첩된 방도 발신 후보에서 제외'
    Assert-Ordinal (Test-KakaoCurrentBatch $paths $batch.batch_id $day $batch.new_hashes[0] 'ab') '대소문자가 다른 방의 발신 후보는 유지'
    Invalidate-KakaoRoomCandidates $paths 'ab'
    Invalidate-KakaoRoomCandidates $paths 'aB'
    Invalidate-KakaoRoomCandidates $paths 'ab'
    $saved = Read-KakaoJson $path
    Assert-Ordinal ($saved.invalidated_rooms.Count -eq 4 -and
        [Array]::IndexOf($saved.invalidated_rooms, 'Ab') -ge 0 -and
        [Array]::IndexOf($saved.invalidated_rooms, 'ab') -ge 0 -and
        [Array]::IndexOf($saved.invalidated_rooms, 'aB') -ge 0) '이전 이름과 새 이름을 평평한 목록에 한 번씩만 기록'
} finally {
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
Write-Output '서수 비교 합성 시험 통과'
