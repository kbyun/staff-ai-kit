# STATE — staff-ai-kit

> 공개 저장소의 상태 기록이다. 작업 배정·계정·시각 같은 운영 기록은 저장소 밖 총괄 기록(맥미니 `~/.local/state/staffkit-prompts/STATE_private.md`)에 둔다.

## 결정
- 저장소 `kbyun/staff-ai-kit`(공개). push 전 `python3 tests/check_kit.py --release` 통과가 조건이다.
- 직원 PC에 Git·Python 가정 없음 → GitHub zip + Windows PowerShell 5.1 스크립트(`install/staffkit.ps1`). `.ps1` 은 UTF-8 BOM.
- 형식 약속은 `docs/모듈_규격.md`. 모듈 8개(work-folder, writing, aside-browser, scheduled-tasks, meeting-notes, roster-check, event-run, kakao-intake), 추천 묶음은 `edu-ops`(교육 운영) 하나.
- 기관 설정은 기관 안에만 둔다. 이 저장소에는 빈 틀(`org-template/`)만 있다.
- 직원에게 보이는 이름: 「직원 AI 업무 도우미」(줄여 「업무 도우미」).

## 지금 상태 (2026-12-02)
- 0.1.0 공개(GitHub `kbyun/staff-ai-kit`). 독립 검수 2회(스크립트·글)와 재검수에서 치명·높음 미해결 0건(그림 내용은 사람 승인 목록으로 닫음).
- Windows PowerShell 5.1 실기(Windows 11): 실제 GitHub 내려받기 → 교육 운영 묶음 설치 → 내려받기 업데이트 → 상태 → 제거 통과, 모듈 시험 전부 통과.
- 0.2.0(카톡): 화면 요소(UIA) 어댑터. 시험 방에서 읽기·보내기가 실측됨(카카오톡 26.10, 창 최소화·원격 끊김에서도). 최근 약 22건만 읽혀 선택형 2분 수집기와 놓친 글 표시를 둔다. 자동 답장은 기본 꺼짐.

## 남은 것
- 윈도우 Claude 앱 안에서의 실제 사용(셸 종류, Pro 계정의 「이 컴퓨터」 예약, 한글 파일 이름 `@` 불러 읽기)은 첫 직원 설정 때 확인.
- 카톡: 실제 업무 방 자동 답장은 기관의 방 목록·자동 답장 기준이 정해진 뒤. 화면 잠금 중 동작, 2분 수집기 실제 등록, 재부팅 사이 시계 변경 감지 한계(설계서 7절).
- 화면 그림(안내서) 없음 — 넣을 때는 `tests/approved_images.json` 승인 필요.
