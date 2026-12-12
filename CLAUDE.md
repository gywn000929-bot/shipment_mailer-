# 대아홀딩스 메일 작성기 (shipment_mailer-)

GitHub Pages에서 바로 쓰는 브라우저 엑셀·메일 도구. 남효주와 김민지 계장님이 매일 쓴다.
main에 머지되면 1~2분 뒤 Pages(계장님이 쓰는 기본 링크 포함)에 바로 반영된다.

## 소통
- 응답, 커밋 메시지, PR 설명은 한국어로 쓴다.
- 사용자는 비개발자다. 결과 위주로 짧게: 무엇을 바꿨는지, 화면에서 확인할 것.

## PR·머지
- 작업이 끝나면 PR을 만들고 바로 머지한다. 머지 여부를 묻지 않는다.
- 순서: 테스트 통과 → push → PR 생성 → ready로 바꾸고 머지 → PR 구독과 예약 점검 정리
- 테스트가 실패하거나 충돌이 나면 머지하지 않고 사용자에게 알린다.

## 구조
- 브라우저 버전: `index.html` 등 HTML + `js/*.js` + `css/base.css`. 빌드 없음.
- 설정 엑셀 `config.xlsx`(남효주), `config_kim.xlsx`(계장님)는 `make_config.py`에서 만든다.
  엑셀을 직접 고치지 말고 `make_config.py`를 고친 뒤 `python make_config.py --force`로 다시 만든다.
- Python 버전(`make_drafts.py`, `make_po_mails.py`, `web_app.py` 등)은 Windows + 클래식 Outlook COM용이다. 브라우저 버전과 로직을 맞춰 둔다.
- `v1206/`은 2026-12-06 고정 스냅샷이다. 요청이 없으면 고치지 않는다.

## 테스트
- Playwright(headless Chromium, node 스크립트)로 `python -m http.server`에 띄워 확인한다.
- 한글 파일명 다운로드를 확인할 때는 `LC_ALL=C.UTF-8`로 실행한다.

## 화면 규칙
- 기본 링크(`index.html`)는 계장님이 쓰므로 디자인을 요청 없이 바꾸지 않는다.
- 계장님 메뉴에는 메일 작성기, 주간 리스트, 입고 파일, 발주 점검이 꼭 있어야 한다.
- 메일은 자동으로 보내지 않는다. 초안(.eml, Outlook 임시 보관함)까지만 만든다.

## 메일 문구
- 남효주 이름으로 쓰는 메일은 "안녕하세요"로 시작하고, 직함 호칭은 쓰지 않는다.
- 계장님 메일 양식은 `config_kim.xlsx` 설정 시트를 따른다.

## 진행 기록
- 작업을 마치면 `progress.md` 맨 위에 날짜, PR 번호, 한 일을 적는다.
