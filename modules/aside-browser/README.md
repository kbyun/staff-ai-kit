# Aside 브라우저

Aside는 AI가 직접 움직일 수 있는 인터넷 브라우저입니다. 크롬이나 엣지 같은 프로그램인데, Claude가 대신 페이지를 열고 읽을 수 있습니다.

## 하는 일

- 스킬 `staff-browser`: 구글 시트, 드라이브, 업무 웹사이트, 공개 자료를 Aside로 열어 읽고 정리합니다.
- **원본(시트, 공유 문서)은 기관 규칙이 허락하고 내가 확인한 경우에만 고칩니다.**
- **로그인은 내가 직접 합니다.** AI는 비밀번호를 받거나 저장하지 않습니다.

## 필요 조건

- Windows 10 또는 11 컴퓨터
- Claude 앱 「Code」 화면
- Aside 브라우저와 Aside 계정. 3기 스터디에서 같은 방식(AI가 브라우저를 직접 움직이기)을 쓸 때는 Aside 결제나 따로 사는 열쇠(API 키)가 필요 없었습니다. 요금 정책은 바뀔 수 있습니다.
- `work-folder` 모듈

## 설치 뒤 할 일

### 먼저 준비하기 — Aside 브라우저 설치와 로그인

1. https://aside.com/download 를 열면 설치 파일이 받아집니다.
2. 받은 파일을 두 번 눌러 설치합니다. 「이 앱이 디바이스를 변경할 수 있도록 허용하시겠어요?」가 뜨면 「예」를 누릅니다.
3. Aside를 열고 로그인(Sign in)합니다. 계정이 없으면 만듭니다. 평소 쓰는 구글 계정으로 만들면 기억할 것이 줄어듭니다. 화면은 영어로 나옵니다.
4. 「Import」(다른 브라우저 자료 가져오기)와 「Password Manager」 화면은 「Skip」(건너뛰기)이 보이면 누릅니다.
5. Aside는 켜 둡니다. 이미 설치하고 로그인했으면 이 준비는 건너뜁니다.

### 1단계. Aside 명령과 스킬 설치하기

Claude 앱 「Code」 화면에서 업무 폴더를 열고 「새로 만들기」를 누른 뒤 아래 상자를 **읽지 말고 그대로 복사해** 보냅니다. 설치 명령이 상자 안에 들어 있습니다. 허락을 묻는 창이 나오면, 설치 이야기일 때 허용합니다.

**프롬프트 상자 1번**

```text
나는 컴퓨터를 잘 몰라. Windows 컴퓨터에 Aside 브라우저를 설치하고 내 Aside 계정으로 로그인했어. 이제 네가 Aside를 움직일 수 있게 준비해 줘. 네가 직접 하고, 끝나면 쉬운 한국어로 짧게 알려 줘.

이번 설치에 한해, 다른 웹 작업 도구 규칙과 상관없이 Aside 공식 주소(releases.aside.com, docs.aside.com)에서 설치 파일을 PowerShell로 내려받아도 돼. 설치 명령은 맨 아래에 그대로 적었으니, 공식 문서를 새로 찾아 읽으려고 하지 마. 다른 사이트는 열지 마.

1. 이미 설치돼 있는지 먼저 봐. PowerShell에서 Test-Path "$env:LOCALAPPDATA\Aside\CLI\current\aside.exe" 가 True면 다시 설치하지 마.
2. False면 맨 아래 [Aside 공식 Windows 설치 명령]을 PowerShell에서 그대로 실행해. 네 명령 창이 PowerShell이 아니거나 실행 정책 때문에 막히면, 명령을 임시 .ps1 파일에 그대로 저장해서 powershell -NoProfile -ExecutionPolicy Bypass -File 로 이번 한 번만 실행해. 서명 확인을 빼지 말고, Windows 보안을 끄거나 컴퓨터의 실행 정책을 영구히 바꾸지 마. 관리자 권한은 쓰지 마.
3. aside 라고만 쳐서 안 잡히면 전체 경로 "$env:LOCALAPPDATA\Aside\CLI\current\aside.exe" 로 실행해. 그다음 --update, guide, account list 를 차례로 실행해 줘.
4. aside skills install --target claude-code 를 실행해서 aside-browser 스킬을 설치해. 이미 있으면 그대로 둬. 실제로 어느 폴더에 SKILL.md 가 생겼는지 확인해 줘.
5. 업무 폴더의 CLAUDE.md 는 만들거나 고치지 마. 업무 도우미를 설치할 때 놓이는 업무 지침에 Aside 이야기가 이미 들어 있어.
6. 같은 오류가 두 번 나면 멈추고 오류 글자를 그대로 보여 줘. "Cannot open Windows installation key" 오류면 다시 설치하거나 로그아웃하지 말고 그 글자만 알려 줘.
7. 끝나면 세 줄로 알려 줘. ① 새로 설치했는지, 이미 있었는지 ② aside account list 에 보이는 내 Aside 계정 ③ 스킬이 생긴 폴더. 아직 다른 웹사이트는 열지 마.

[Aside 공식 Windows 설치 명령 — 출처 https://docs.aside.com/help/developers]
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$installer = Join-Path $env:TEMP 'aside-install.ps1'
$publisher = 'CN=AT YOUR SIDE INC, O=AT YOUR SIDE INC, L=San Francisco, S=California, C=US'
Invoke-WebRequest -UseBasicParsing -Uri https://releases.aside.com/install.ps1 -OutFile $installer
$signature = Get-AuthenticodeSignature -LiteralPath $installer
if ($signature.Status -ne 'Valid' -or $null -eq $signature.SignerCertificate -or $signature.SignerCertificate.Subject -ne $publisher -or $null -eq $signature.TimeStamperCertificate) {
  throw "Aside CLI installer signature verification failed ($($signature.Status): $($signature.StatusMessage))."
}
& $installer
```

**Claude가 끝났다고 하면 Claude 앱을 완전히 종료했다가 다시 엽니다.** 창을 닫은 뒤 화면 오른쪽 아래 작업 표시줄의 `^`를 눌러 Claude 아이콘이 있으면 마우스 오른쪽 버튼 → 종료. 방금 설치한 aside 명령을 앱이 알아보게 하려는 것입니다.

### 2단계. 연결 확인하기

앱을 다시 열고 업무 폴더에서 「새로 만들기」를 누른 뒤 보냅니다.

**프롬프트 상자 2번**

```text
Aside 연결을 확인해 줘. staff-browser 스킬을 읽고, aside repl 로 https://www.naver.com 을 열어 페이지 제목만 알려 줘. 내 마우스와 보고 있는 창은 건드리지 마. 실패하면 로그인 문제라고 단정하지 말고, 오류 글자 그대로와 내가 할 일 한 가지만 알려 줘.
```

「NAVER」 같은 제목을 알려 주면 연결이 된 것입니다.

### 3단계. 업무 사이트에 직접 로그인하고 확인하기

**Aside 창에서** 업무에 쓰는 사이트(예: 구글)에 **내가 직접** 로그인합니다. 비밀번호는 Claude 대화에 쓰지 않습니다. 그런 다음 보냅니다.

**프롬프트 상자 3번**

```text
Aside에서 내가 구글에 직접 로그인했어. 구글 드라이브 첫 화면을 열어서 로그인된 상태인지만 확인해 줘. 파일 이름이나 내용은 옮겨 적지 말고, 아무것도 고치지 마. 로그인이 안 돼 있으면 내가 어디서 뭘 눌러야 하는지 알려 줘.
```

## 이렇게 말하면 됩니다

- 「이 구글 시트를 읽고 빈칸이 있는 줄을 알려 줘.」
- 「드라이브에서 지난 회차 안내문 찾아 줘.」
- 「이 홈페이지에서 이용 시간 확인해 줘.」

## 업데이트

Claude에게 「직원 AI 업무 도우미를 업데이트해 줘」라고 합니다. Aside 명령은 「aside --update 해 줘」, Aside 브라우저는 Aside가 알려 주는 업데이트를 받습니다.

## 제거

Claude에게 「직원 AI 업무 도우미에서 aside-browser 모듈을 제거해 줘」라고 하면 `staff-browser` 스킬만 지웁니다. Aside 브라우저, Aside 명령, `aside-browser` 스킬은 남습니다. 지우려면 Windows 설정의 「앱」에서 Aside를 제거하고, 「aside-browser 스킬 폴더를 지워 줘」라고 따로 부탁합니다.

## 막혔을 때

| 이런 일이 있으면 | 이렇게 합니다 |
|---|---|
| 「aside 명령을 찾을 수 없다」 | Claude 앱을 **완전히** 종료했다가 다시 엽니다. 그래도 같으면 상자 1번을 다시 보냅니다 |
| 설치가 「서명 확인 실패」(`UnknownError`)로 멈춤 | 기관에서 관리하는 컴퓨터에서 날 수 있습니다. 보안을 끄지 말고, 오류 글자를 전산 담당자에게 전합니다(Aside 공식 안내는 `Microsoft Identity Verification Root Certificate Authority 2020` 인증서를 신뢰 목록에 넣어 달라고 하라고 합니다) |
| 「실행할 수 없다」, 「스크립트를 실행할 수 없으므로」 | 「서명 확인은 그대로 두고, 상자 1번의 2번 방법으로 이번 한 번만 실행해 줘」라고 보냅니다. 기관 정책으로 막혀 있으면 전산 담당자에게 문의합니다 |
| `Cannot open Windows installation key aside.install.sig` | Windows 정품 인증 문제가 아닙니다. Aside를 켠 사람과 명령을 실행한 쪽의 Windows 계정이 다를 때 납니다. **다시 설치하거나 로그아웃하지 않습니다.** 일반 PowerShell 창에서 `aside account list`가 되는지 Claude에게 비교 방법을 물어보고, 오류 글자를 담당자에게 전합니다 |
| `fetch failed`, `Aside isn't running` | 먼저 Aside 창이 켜져 있는지 봅니다. 켜져 있는데도 같으면 로그인 문제라고 단정하지 않습니다. 다른 AI 앱(ChatGPT의 Codex)에서는 Windows의 보호된 실행 공간 때문에 이 오류가 난 적이 있습니다. Windows Claude 앱(권한 무시)에서는 이 오류 없이 연결되는 것을 확인했습니다(2026-12-03). 입력창 아래 권한 버튼이 「권한 무시」인지 보고, 오류 글자를 그대로 담당자에게 전합니다 |
| Aside는 로그인돼 있는데 사이트가 로그인 안 됨 | Aside 계정 로그인과 업무 사이트 로그인은 따로입니다. Aside 창에서 그 사이트에 직접 로그인합니다 |
| AI가 비밀번호를 알려 달라고 한다 | 알려 주지 않습니다. 「내가 Aside에서 직접 로그인할게」라고 합니다 |
| AI가 마우스를 움직이거나 보던 화면을 바꾼다 | 「화면 조작을 멈추고 aside repl로 뒤에서 해 줘」라고 합니다 |
| Aside 안에서 AI를 결제하거나 연결하라고 한다 | 이 키트에는 필요 없습니다. 「Aside 안의 AI 말고 네가 직접 해 줘」라고 합니다 |
| Windows 7 컴퓨터 | Aside가 설치되지 않습니다. Windows 10 이상이 필요합니다 |

## 확인한 것과 확인 못 한 것

- 설치 명령은 Aside 공식 개발자 안내(https://docs.aside.com/help/developers)에서 2026-12-02에 확인한 것과 같습니다.
- Windows의 Claude 앱에서 설치 안내서 상자 1번으로 Aside 명령 설치(서명 확인), `aside account list`, 스킬 설치, Aside로 구글 드라이브 로그인 확인까지 해 봤습니다(2026-12-03 Windows 11 Claude 앱, Pro 계정). AI가 쓴 명령 창은 PowerShell이었습니다.
