# progress.md

## 작업 규칙
- 머지: 작업이 끝나면 PR을 만들고 바로 머지한다. 사용자에게 머지 여부를 묻지 않는다.
  - 순서: 테스트 통과 → push → PR 생성 → ready로 바꾸고 머지 → PR 구독과 예약 점검 정리
  - 머지하면 GitHub Pages(계장님 기본 링크 포함)에 1~2분 뒤 반영된다.
  - 테스트가 실패하거나 충돌이 나면 머지하지 않고 사용자에게 알린다.

---

## 2026-12-12 · 작업 스킬 shipment-mailer-work 추가 (PR #85)

### 1. 완료한 일
- `.claude/skills/shipment-mailer-work/` 추가: 이 도구를 고칠 때 Claude가 먼저 읽는 업무 지식·작업 절차.
  - `references/domain.md`: 업무 용어(F1/F2/F5, 화요일·금요일 에어, 연호 매칭 순서 등), 화면별 파일 지도, 메일 문구 규칙
  - `references/report-style.md`: 보고서형(한국은행 양식)·리스트형 엑셀 양식
  - `scripts/smoke.js`: 모든 화면 오류 점검 + 계장님 메뉴 4개 확인. 지금 main 기준 모두 통과
- 화면·엑셀·메일 기능 변경 없음.

## 2026-12-12 · 배포 검증 스킬 deploy-gate 추가 (PR #84, 머지됨)

### 1. 완료한 일
- `.claude/skills/deploy-gate/SKILL.md` 추가. 이 저장소를 Claude Code로 열면 `/deploy-gate`로 배포 전 점검을 한다.
- 화면·엑셀·메일 기능 변경 없음. `.claude` 폴더는 Pages에 올라가지 않는다.

## 2026-12-11 · 수주 등록 확인에 메일 확인 추가 (PR #81, 머지됨)

### 1. 완료한 일
- 수주 등록 확인(check.html)에 수주현황을 넣으면 Outlook 받은 편지함도 자동으로 확인한다.
  - 하위 폴더까지 포함해 최근 N일(기본 7일) 받은 메일의 엑셀 첨부를 연다.
  - 그중 주문서 형식(Order No·Seq·Qty 머리글)인 것만 고른다.
- **메일로 받았는데 수주현황에 없는 주문(안 올린 PO)** 은 맨 위 빨간 상자에 나온다.
  - 주문번호, 받은 때, 보낸 사람, 메일 제목, 첨부 이름을 같이 보여 준다.
  - "확인할 곳 엑셀로 받기"를 누르면 "메일에만 있는 주문" 시트로도 들어간다.
- 원본 파일을 끌어다 놓지 않은 주문도 메일 첨부로 줄마다 비교한다.
  - 같은 주문번호가 여러 메일에 있으면 가장 최근 메일 것을 쓴다.
  - 끌어다 놓은 원본이 있으면 원본을 먼저 쓴다.
- "📧 메일 확인" 버튼을 넣었다. 기간(일)은 1~60일로 정할 수 있고, 이 PC가 기억한다(localStorage `ck_mail_days_v1`).
- 메일은 읽기만 하고 아무것도 바꾸지 않는다.
- PR #81은 사용자가 "머지해줘"라고 해서 머지했다. PR 구독과 예약 점검은 정리했다.

### 2. 변경한 파일
- `outlook_bridge.py`: `find_order_mails(days)`를 추가했다.
  - 받은 편지함과 하위 폴더(4단계까지)에서 받은 날짜 최근 순으로 메일을 본다.
  - .xls/.xlsx/.xlsm 첨부만 꺼내 base64로 돌려준다. 파일 하나는 8MB까지, 전체는 300개까지만 받는다.
- `web_app.py`: `GET /api/order_mails?days=N` 엔드포인트를 추가했다.
- `js/check.js`: 아래를 추가했다.
  - 프로그램 찾기: `ckFindBridge`(8765~8769번 포트, ui.js의 findBridge와 같은 방식)
  - 메일 읽기와 합치기: `ckCheckMail`, `ckMailOrders`
  - 화면: `ckMailHtml`, `ckBindMail`
  - 결과 상자와 엑셀 시트
  - `ckReadFile`이 ArrayBuffer도 받게 바꿈
- `check.html`: 메일 확인 줄(`#mailRow`)과 사용법 8번 항목을 추가하고, `check.js?v=6`으로 올렸다.

### 3. 실행한 명령과 결과
- `python3 -c "import ast; ..."`: outlook_bridge.py와 web_app.py 문법 확인 → ok
- `node -e "new vm.Script(...)"`: check.js 문법 확인 → ok
- 실제 Outlook 대신 가짜 연결 프로그램으로 Playwright 화면 테스트 → 통과
  - 준비: mock.py(127.0.0.1:8765), 로컬 서버(`python3 -m http.server 8080`), 가짜 메일 2통, 수주현황 1개
  - 수주현황에 없는 메일 주문 F1DTP2612002 1건 → 빨간 상자에 표시됨
  - 원본을 넣지 않은 F1DTP2612001 → 메일 첨부로 비교되어 "수량 다름"(60 → 50) 1건을 잡음
  - 주문서가 아닌 엑셀 첨부 → 제외됨
  - 페이지 오류 없음
- `git push -u origin claude/pensive-thompson-d2sppi` → 성공 (커밋 b6c9913)
- `gh api .../pulls`로 draft PR #81 생성 → `gh api .../ready_for_review`, `gh api -X PUT .../merge` → "Pull Request successfully merged"

### 4. 남은 TODO
- 사용자 PC 쪽 반영
  - 메일 작성기 폴더의 `web_app.py`, `outlook_bridge.py`를 새 파일로 바꾼다.
  - MailMakerOutlook을 다시 켠다. 클래식 Outlook도 켜져 있어야 한다.
- 실제 Outlook에서 메일 확인이 되는지 사용자에게 확인받는다.
- 아직 못 하는 것: 주문서가 메일 본문 표나 PDF로 오면 찾지 못한다. 지금은 엑셀 첨부만 본다.
- 오탐 주의: 수주현황이 하루치뿐이면, 다른 날 이미 올린 주문도 "수주현황에 없음"으로 나온다. 메일 기간과 같은 기간으로 수주현황을 뽑아야 정확하다.
  - 필요하면 이렇게 고칠 수 있다: 수주현황의 날짜 범위로 메일 기간을 자동으로 맞추기, 또는 보낸 사람(태국 공장)으로 메일 거르기.
- `v1206/` 스냅샷은 손대지 않았다.

### 5. 실패했거나 실행하지 못한 테스트
- 실패한 테스트는 없다.
- 실행하지 못한 테스트:
  - 실제 Windows + 클래식 Outlook + pywin32 환경에서 `find_order_mails` 실행 (이 컨테이너는 Linux라 Outlook이 없다)
  - GitHub Pages(https) 화면에서 127.0.0.1로 연결할 때 브라우저가 묻는 "로컬 네트워크 접근" 허용 흐름
  - 연결 프로그램이 꺼져 있을 때 나오는 오류 문구 (화면 테스트는 프로그램이 켜진 경우만 함)
  - 실제 태국 주문서 원본과 실제 ERP 수주현황 파일
  - 메일이 많을 때(수백 통) 걸리는 시간
- hawkscan 보안 스캔은 HAWK_API_KEY가 없어서 돌리지 않았다.

### 6. 다음 세션에서 바로 시작할 작업
1. 사용자에게 PC 파일 교체와 MailMakerOutlook 재시작 후 실제 메일 확인 결과를 받는다. 오류 문구나 스크린샷을 받으면 좋다.
2. 오탐이 많다는 답이 오면 위 TODO의 고칠 방법 중 하나를 구현한다.
3. 새 작업은 main 최신에서 지정 브랜치로 시작 → 테스트 → PR 만들기 → 바로 머지 (사용자 확인을 기다리지 않음).
