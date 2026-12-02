# CLAUDE.md — 다음 작업자(Claude)를 위한 메모

기념일(크리스마스, 발렌타인 등)마다 쿠키를 예약 판매하는 사이트. 사장님은 제과점 운영자이자 웹 개발 초보.
- 설명은 한국어로 쉽게, 사장님이 할 일은 단계별로, 명령어는 복사해서 쓸 수 있게.
- 외부 계정 연결·실제 배포·비용이 드는 작업은 먼저 설명하고 승인받기.
- 실제로 테스트하지 않은 기능을 "된다"고 말하지 않기. 요청하지 않은 기능을 늘리지 않기.
- 작업을 시작하면 `PROGRESS.md` 부터 읽기.

## 구조
- `site/` — 빌드 없는 정적 사이트 (HTML/CSS/바닐라 JS). 이 폴더만 배포함.
  - `config.js`: 사장님이 고치는 설정 (SCRIPT_URL, 테마, 문구, 개인정보 안내, 사업자 정보)
  - `style.css`: 테마는 `[data-theme]` + CSS 변수 (christmas / valentine / basic)
  - `app.js`: 화면 흐름 pick → checkout → done, `#track` 은 배송 조회
- `apps-script/Code.gs` — 구글 시트에 붙여넣는 서버 (사장님이 통째로 복사·붙여넣기 하므로 한 파일 유지)
  - `doGet?action=shop`, `doPost` action = `order` | `track` | `deposit`(key 필요)
  - 시트: 설정 / 상품 / 주문접수 / 입금확인 / 입금문자기록. 열 순서는 `OC`/`PC`/`PRC` 상수가 약속 — 새 열은 맨 오른쪽에만
  - `onEdit` 단순 트리거: [주문접수] 상태 변경 → [입금확인] 시트·재고 동기화
- `docs/` — 사장님용 인수인계 가이드 `handover-guide.pdf` (원본 `handover.html`, 그림 `docs/assets/`). 사이트·설정이 바뀌면 가이드도 맞춰 고치고 PDF 다시 만들기
- `dev/` — 테스트·미리보기 (운영과 무관)
  - `gas-mock.js`: SpreadsheetApp 등 모의 (숫자·날짜·수식 자동 변환 흉내 포함)
  - `server.js`: 사이트 :8787 + 가짜 Apps Script :8788 (302 리다이렉트, OPTIONS 거절 — 실제 구글과 같게)
  - `backend.test.js`(서버 로직), `e2e.test.js`(Playwright 브라우저 흐름)

## 꼭 지킬 것
- 브라우저 → Apps Script 요청에 `Content-Type` 을 넣지 않기 (사전 확인 요청이 생기면 구글에서 실패). 본문은 JSON 문자열.
- 손님 입력을 시트에 쓸 땐 `safeText_()` 사용 (수식 주입·숫자 변환 방지).
- 편집기에서 [실행]하는 함수(setup 등)에서는 `getUi().alert()` 를 쓰지 않기 — 시트 화면에서 [확인]을 누를 때까지 멈춰 6분 뒤 시간 초과로 실패함(실제로 겪음). 실행 로그·`toast` 사용, 확인 창은 메뉴용 함수에서만.
- Code.gs 를 고치면 사장님이 [배포 관리 → 수정 → 새 버전]으로 다시 배포해야 반영됨 (안내 필수).
- `site/` 를 고치면 다시 배포해야 반영됨. 상품·가격·재고·계좌·마감은 시트라서 배포 불필요.

## 명령어
- 전체 테스트: `node --test dev/*.test.js`
- 화면 캡처 다시 만들기: `SCREENSHOTS=1 node --test dev/e2e.test.js` → `screenshots/`
- 로컬 미리보기: `node dev/server.js`
- 인수인계 가이드 PDF 다시 만들기: `node dev/make-handover-pdf.js` (구글 웹폰트 사용, 인터넷 필요)
- Playwright 는 이 환경에 미리 설치돼 있음 (npm 설치 불필요, 의존성 없음)
