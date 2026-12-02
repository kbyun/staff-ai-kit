# STATE — staff-ai-kit

> 공개 저장소의 상태 기록이다. 작업 배정·계정·시각 같은 운영 기록은 저장소 밖 총괄 기록(맥미니 `~/.local/state/staffkit-prompts/STATE_private.md`)에 둔다.

## 결정
- 저장소 `kbyun/staff-ai-kit`(공개). push 전 `python3 tests/check_kit.py --release` 통과가 조건이다.
- 직원 PC에 Git·Python 가정 없음 → GitHub zip + Windows PowerShell 5.1 스크립트(`install/staffkit.ps1`). `.ps1` 은 UTF-8 BOM.
- 형식 약속은 `docs/모듈_규격.md`. 모듈 8개(work-folder, writing, aside-browser, scheduled-tasks, meeting-notes, roster-check, event-run, kakao-intake), 추천 묶음은 `edu-ops`(교육 운영) 하나.
- 기관 설정은 기관 안에만 둔다. 이 저장소에는 빈 틀(`org-template/`)만 있다.
- 직원에게 보이는 이름: 「직원 AI 업무 도우미」(줄여 「업무 도우미」).

## 지금 상태 (2026-12-02)
- 첫 버전 구현 완료, 독립 검수 1회(스크립트·글) → 1차 고침 반영, 2차 고침 진행 중.
- 카카오톡: 「내보낸 대화 파일 읽기」가 기본. 화면 읽기·보내기 방식은 윈도우 실측(시험 계정 로그인 후) 전이라 가설 상태로 꺼져 있다.

## 확인 안 된 것
- 윈도우 Claude 앱 Code 화면이 어떤 셸을 쓰는지, Pro 계정에서 「이 컴퓨터」 예약이 되는지, 절전 중 예약, 한글 파일 이름의 `@` 불러 읽기.
