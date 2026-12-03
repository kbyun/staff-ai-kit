$ErrorActionPreference = 'Stop'
$modules = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$draftScript = Join-Path $modules 'notice/skills/staff-notice-send/notice.ps1'
$sendScript = Join-Path $modules 'kakao-intake/scripts/notice-send.ps1'
if (-not [IO.File]::Exists($sendScript)) {
    throw '공지 연결 시험 대기 — 카카오톡 발신 관문이 아직 없습니다.'
}
$utf8 = [Text.UTF8Encoding]::new($false)
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-notice-flow-' + [Guid]::NewGuid().ToString('N'))
$checks = 0

function Assert-Flow {
    param($Actual, $Expected, [string]$Label)
    if ($Actual -cne $Expected) { throw "$Label 검증 실패. 기대 [$Expected], 실제 [$Actual]" }
    $script:checks++
}

function Invoke-Flow {
    param([string]$Script, [hashtable]$Parameters, [int]$ExpectedCode = 0)
    $json = @(& $Script -WorkDir $root @Parameters)
    $exitCode = $LASTEXITCODE
    Assert-Flow $json.Count 1 '명령 출력 JSON 1개'
    $body = ConvertFrom-Json -InputObject $json[0]
    Assert-Flow $exitCode $ExpectedCode "종료 코드 ($($body.error) $($body.result) $($body.reason) $($body.items.reason))"
    return $body
}

function Write-FlowFile {
    param([string]$Relative, [string]$Text)
    $path = Join-Path $root $Relative
    $null = [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path, $Text, $utf8)
}

function Write-FlowJson {
    param([string]$Relative, $Data)
    Write-FlowFile $Relative (ConvertTo-Json -InputObject $Data -Depth 16)
}

try {
    $text = "○○캠프 알림 😀`n`n`t 반갑습니다 ❤️ 👨‍👩‍👧 🇰🇷"
    Write-FlowFile '지식/받은자료/공지.txt' ("`r`n" + $text.Replace("`n", "`r`n") + "  `r`n")
    $source = Invoke-Flow $draftScript @{ Action = 'save-source'; From = '지식/받은자료/공지.txt'; Bundle = '연결_시험' }
    $stamp = [datetimeoffset]::Now.ToString('o')
    Write-FlowJson '지식/공지/템플릿/연결_시험/묶음.json' @{
        format = 'staff-notice-bundle/1'; id = '연결_시험'; name = '○○ 합성 공지'; work = '○○캠프'
        source = $source.path.Substring('지식/공지/'.Length); source_sha256 = $source.sha256
        source_values = @{}; blanks = @(); created = $stamp
        messages = @(
            @{ no = 4; title = '합성 여러 줄'; target = '조장방'; lines = @(1,$source.lines); fills = @() }
            @{ no = 2; title = '합성 한 줄'; target = '강사방'; lines = @(2,2); fills = @() }
        )
    }
    $null = Invoke-Flow $draftScript @{ Action = 'build'; Bundle = '연결_시험' }
    $null = Invoke-Flow $draftScript @{ Action = 'new-session'; Session = '연결_회차'; Work = '○○캠프' }

    $rooms = @(foreach ($index in 1..2) {
        $target = @('조장방','강사방')[$index - 1]
        $room = "○○센터 연결 시험방 $index"
        $fixture = "내설정/카톡/내보낸대화/$index.json"
        Write-FlowJson $fixture @{ observed = @(@{ room = $room; members = 5 }); messages = @() }
        @{
            name = $room; members = 5; notice = $true; notice_name = $target
            adapter = 'fake'; input_file = $fixture; intake = $false
        }
    })
    Write-FlowJson '기관설정/카톡/방목록.json' @{
        rooms = $rooms; notice_send_enabled = $true; notice_hours = '00:00-23:59'
    }

    $draft = Invoke-Flow $draftScript @{ Action = 'draft'; Bundle = '연결_시험'; Session = '연결_회차' }
    $checked = Invoke-Flow $draftScript @{ Action = 'check'; Dir = $draft.dir }
    Assert-Flow ($checked.items.no -join ',') '2,4' '초안 번호'
    Assert-Flow $checked.items[1].first_line '○○캠프 알림 😀' '이모지 첫 줄'
    Assert-Flow $checked.items[1].chars $text.Length '이모지 포함 글자 수'

    # 직원이 초안을 점검한 뒤, 다른 편집기가 붙인 BOM과 줄바꿈도 양쪽이 같은 본문으로 읽는다.
    Write-FlowFile "$($draft.dir)/$($checked.items[1].file)" (([string][char]0xFEFF) + "`r`n `t`r`n" + $text.Replace("`n", "`r`n") + "`t `r`n")
    $list = Invoke-Flow $draftScript @{ Action = 'make-list'; Dir = $draft.dir; Items = '4·2' }
    $send = @{ ListPath = $list.list_path; ListSha256 = $list.list_sha256; Mode = 'Check' }
    $ready = Invoke-Flow $sendScript $send
    Assert-Flow $ready.result 'ready' '보내기 전 점검'
    Assert-Flow ($ready.items.no -join ',') '4,2' '목록을 고른 차례'
    Assert-Flow $ready.items[0].room $rooms[0].name '정확한 방 이름'
    Assert-Flow $ready.items[0].members_seen 5 '화면의 합성 인원'
    Assert-Flow $ready.items[0].display.first_line $list.items[0].display.first_line '요약 첫 줄'

    $send.Mode = 'Send'
    $sent = Invoke-Flow $sendScript $send
    Assert-Flow $sent.result 'all_sent' '모의 보내기 완료'
    Assert-Flow ($sent.items.status -join ',') 'simulated,simulated' '두 방 모두 모의 전송'
    $resultFile = $sent.result_file
    if (-not [IO.Path]::IsPathRooted($resultFile)) { $resultFile = Join-Path $root $resultFile }
    Assert-Flow $resultFile (Join-Path $root "$($draft.dir)/보낸결과_$($list.list_id).json") '목록 옆에 결과 저장'
    $saved = Get-Content -LiteralPath $resultFile -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Flow $saved.format 'staff-notice-result/1' '저장한 결과 형식'
    Assert-Flow $saved.list_id $list.list_id '같은 목록 id'
    Assert-Flow ($saved.items.status -join ',') 'simulated,simulated' '저장한 결과 두 건'
    $retry = Invoke-Flow $sendScript $send 2
    Assert-Flow $retry.reason 'list_already_used' '목록을 두 번 쓰지 않음'
    Write-Output "공지 두 모듈 연결 시험 ${checks}개 확인 통과"
} finally {
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
