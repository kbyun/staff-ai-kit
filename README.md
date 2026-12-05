# 직원 AI 업무 도우미

Claude 앱의 「Code」 화면에서 쓰는 업무 도우미 모음입니다.

회차 공지, 회의 정리, 명단 대조, 행사 준비처럼 자주 하는 일에 쓸 수 있습니다.

윈도우에서 필요한 도우미를 골라 설치하고 내 업무 폴더에서 사용합니다.

> **처음이면 [설치 안내서](guides/설치_안내서.md)부터 보세요.** Claude 앱 준비와 Aside 브라우저 설치를 먼저 하고 업무 도우미를 설치합니다. 처음 설정은 담당자와 같이 앉아서(또는 화면 공유로) 합니다.

## 업무 도우미 설치 상자

[설치 안내서](guides/설치_안내서.md)의 2단계에서 쓰는 상자와 같은 것입니다. 안내서를 따라 하는 중이면 안내서에서 보내면 됩니다. 이미 준비를 마쳤으면 아래 상자를 통째로 복사해 Claude 앱의 「Code」 화면에 붙여 넣고 보내세요.

```text
직원 AI 업무 도우미를 설치하고 싶어. 아래 PowerShell 내용은 네가 윈도우에서 실행해 줘.
키트가 있으면 그 사본을 써. 내려받은 뒤에는 kit 폴더의 install/설치_도우미.md를 읽고 따라 줘.
나는 컴퓨터를 자주 쓰지 않아. 질문은 한 번에 한두 개씩 쉽게 해 줘.

$base = Join-Path $env:USERPROFILE '.staff-ai-kit'
$kit = Join-Path $base 'kit'
if (!(Test-Path -LiteralPath (Join-Path $kit 'install\staffkit.ps1') -PathType Leaf)) {
    if (Test-Path -LiteralPath (Join-Path $base 'journal.json')) {
        $recovery = Join-Path $base 'recovery.ps1'
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File $recovery -Action status
        if ($LASTEXITCODE -ne 0) { throw '중단된 작업을 되돌리지 못했습니다. 복구가 끝난 뒤 설치를 다시 진행해 주세요.' }
    }
}
if (!(Test-Path -LiteralPath (Join-Path $kit 'install\staffkit.ps1') -PathType Leaf)) {
    if (Test-Path -LiteralPath $kit) { throw '기존 키트 폴더의 내용부터 확인해 주세요.' }
    $temp = Join-Path $base ('다운로드-' + [Guid]::NewGuid().ToString('N'))
    $protocol = [Net.ServicePointManager]::SecurityProtocol
    try {
        [void][IO.Directory]::CreateDirectory($temp)
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $zip = Join-Path $temp 'kit.zip'
        Invoke-WebRequest -UseBasicParsing -ErrorAction Stop -Uri 'https://github.com/kbyun/staff-ai-kit/archive/refs/heads/main.zip' -OutFile $zip
        Expand-Archive -LiteralPath $zip -DestinationPath $temp -ErrorAction Stop
        $source = Join-Path $temp 'staff-ai-kit-main'
        if (!(Test-Path -LiteralPath (Join-Path $source 'install\staffkit.ps1') -PathType Leaf)) {
            throw '내려받은 키트에 설치 파일이 없습니다.'
        }
        [IO.Directory]::Move($source, $kit)
    } finally {
        [Net.ServicePointManager]::SecurityProtocol = $protocol
        if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
    }
}
```

## 고를 수 있는 업무 도우미

| 도우미 | 하는 일 |
|---|---|
| 업무 폴더와 지침 | 업무 지식과 결과를 한곳에 정리하고 하루 일을 살펴봅니다. |
| 공지·보고·쉬운 설명 | 안내 문안과 보고 초안을 만들고 어려운 글을 쉽게 풉니다. |
| Aside 브라우저 | 업무 사이트나 구글 시트를 읽는 브라우저를 준비합니다. |
| 예약 작업 | 아침 정리처럼 반복할 일을 정해진 시간에 실행하도록 돕습니다. |
| 회의 녹음 정리 | 받아쓰기 글을 회의록과 할 일로 정리합니다. |
| 명단 대조 | 명단에서 바뀐 사람과 함께 고쳐야 할 자료를 찾습니다. 최종 명단으로 조 배정 초안을 만들고 기준을 못 지킨 곳을 보여 줍니다. 확정한 조 배정과 지난 틀로 자리배치표를 만들고 조의 끝자리도 고정할 수 있습니다. |
| 반복 행사 운영 | 캠프와 연수의 준비 목록과 진행 일정을 만들고, 끝난 뒤 설문·소감문·진행팀 피드백을 정리해 개선 항목, 부서 전달 초안, 매뉴얼 고칠 곳 제안을 만듭니다. 보내기와 시트 고치기는 사람이 합니다. |
| 카카오톡 새 글 정리 | 새 글을 분류하고 자주 받는 질문의 답장 초안을 만듭니다. |
| 공지 보내기 | 지금 쓰는 공지 글을 한 번 등록해 두면, 회차마다 날짜와 장소만 말해 방별 공지 초안과 점검표를 만듭니다. 전체 초안을 읽고 그대로 보내거나 원하는 부분을 고칠 수 있습니다. 관리자가 방·인원을 등록하고 시험 방에서 수신을 확인해 기능을 켜면, 최종 1번 승인으로 Claude가 확인한 단체방에 보냅니다. |

캠프와 연수를 운영하는 분은 “교육 운영” 묶음으로 이 도우미들을 한 번에 고를 수 있습니다.

## 기관 설정 만들기

기관 관리자는 [기관 설정 틀](org-template/)을 기관 내부 공유폴더에 복사한 뒤 팀 공통 업무 지침과 개인정보 규칙을 넣어 주세요. 직원에게는 완성한 폴더의 위치를 알려 주세요. 실제 기관 자료는 기관 내부에 보관합니다.

## 관리와 점검

[변경 기록](CHANGELOG.md)에서 버전마다 달라진 점을 볼 수 있습니다. [업데이트와 되돌리기 안내](install/업데이트.md)와 [제거 안내](install/제거.md)를 Claude에 읽혀 진행할 수 있습니다. 만드는 사람은 공개하기 전에 아래 명령으로 모듈 형식과 개인정보 흔적을 점검합니다. PowerShell 7이 있으면 Windows PowerShell 5.1에서 쓸 수 없는 문법을 점검하고, 설치부터 되돌리기, 제거까지의 흐름과 모든 모듈 시험을 실행합니다.

```sh
python3 tests/check_kit.py
```
