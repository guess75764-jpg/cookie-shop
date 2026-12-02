'use strict';
// 실제 브라우저(크로미움)로 손님 화면 전체 흐름 테스트 — 실행: node --test dev/*.test.js
// 화면 캡처를 남기려면: SCREENSHOTS=1 node --test dev/e2e.test.js
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');
const { start } = require('./server');

const SHOT_DIR = path.join(__dirname, '..', 'screenshots');
const SHOTS = process.env.SCREENSHOTS === '1';

let server;
let browser;
const consoleErrors = [];

test.before(async () => {
  server = await start({ sitePort: 8777, apiPort: 8778 });
  browser = await chromium.launch();
  if (SHOTS) fs.mkdirSync(SHOT_DIR, { recursive: true });
});

test.after(async () => {
  if (browser) await browser.close();
  if (server) await server.close();
});

async function openPage({ scale = 1 } = {}) {
  const context = await browser.newContext({ viewport: { width: 390, height: 844 }, deviceScaleFactor: SHOTS ? 2 : scale, locale: 'ko-KR' });
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: server.siteUrl });
  const page = await context.newPage();
  page.on('console', (m) => {
    if (m.type() === 'error' && !/Failed to load resource|net::ERR_FAILED/.test(m.text())) consoleErrors.push(m.text());
  });
  page.on('pageerror', (e) => consoleErrors.push('pageerror: ' + e.message));
  // 테스트 환경에선 카카오 주소검색 서버에 접속할 수 없어 실패 상황으로 흉내 내요
  await page.route(/postcode\.v2\.js/, (route) => route.abort());
  await page.goto(server.siteUrl);
  return page;
}

async function shot(page, name, fullPage = true) {
  if (!SHOTS) return;
  // 알림이 사라지고 맨 위로 올린 뒤 찍어야 고정된 메뉴가 중간에 끼지 않아요
  await page.waitForFunction(() => !document.querySelector('#toast').classList.contains('show'), null, { timeout: 5000 });
  await page.evaluate(() => window.scrollTo(0, 0));
  await page.waitForTimeout(300);
  await page.screenshot({ path: path.join(SHOT_DIR, name), fullPage });
}

const card = (code) => `.card[data-code="${code}"]`;
const plus = (code) => `${card(code)} button[aria-label$="더하기"]`;
const minus = (code) => `${card(code)} button[aria-label$="빼기"]`;
const orders = () => server.env.sheet('주문접수').rowsAsObjects();
const paid = () => server.env.sheet('입금확인').rowsAsObjects();
const stock = (code) => server.env.sheet('상품').rowsAsObjects().find((p) => p['상품코드'] === code)['재고'];

/** 아이폰 단축어처럼 입금 문자를 서버로 보냄 (302 넘겨받기까지 따라감) */
async function sendDepositSms(text) {
  const url = server.apiUrl + '?action=deposit&key=' + encodeURIComponent(server.env.depositKey());
  const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ text }) });
  return res.json();
}

async function fillOrderForm(page, { name, phone, addr1, addr2, request }) {
  await page.fill('#f-name', name);
  await page.locator('#f-phone').pressSequentially(phone.replace(/\D/g, ''));
  await page.fill('#f-addr1', addr1);
  if (addr2) await page.fill('#f-addr2', addr2);
  if (request) await page.fill('#f-request', request);
  await page.check('#f-agree');
}

test('① 쿠키 고르기 → ② 총 금액 확인 → ③ 주문서 → ④ 입금 안내', async () => {
  const page = await openPage();
  await page.waitForSelector(`${card('C1')}`);
  assert.equal(await page.locator('.card').count(), 4);
  assert.match(await page.innerText('#notice-list'), /주문 후 1시간 안에 입금해 주세요/);
  assert.equal(await page.isVisible('#cartbar'), false, '아무것도 안 고르면 장바구니 막대 없음');
  assert.equal(await page.isDisabled(minus('C1')), true);

  await page.click(plus('C1'));
  await page.click(plus('C1'));
  await page.click(plus('C4'));
  await page.click(plus('C3'));
  await page.click(minus('C3'));
  assert.equal(await page.textContent(`${card('C1')} .qty`), '2');
  assert.equal(await page.isVisible('#cartbar'), true);
  assert.equal(await page.textContent('#cart-count'), '쿠키 3개 담음');
  assert.equal(await page.textContent('#cart-total'), '25,000원', '고르는 화면에서는 쿠키 금액만 (배송비 제외)');
  await shot(page, '1-쿠키고르기.png', false);

  await page.click('#to-checkout');
  await page.waitForSelector('#step-checkout:not([hidden])');
  assert.equal(await page.isVisible('#cartbar'), false);
  const summary = await page.innerText('#summary');
  assert.match(summary, /트리 슈가쿠키 × 2\s+7,000원/);
  assert.match(summary, /크리스마스 선물세트 \(6개입\) × 1\s+18,000원/);
  assert.match(summary, /배송비\s+3,500원\s+\(10만원 이상 무료 배송\)/);
  assert.equal(await page.textContent('#sum-total'), '28,500원');
  assert.equal(await page.textContent('#submit-btn'), '28,500원 주문하기');
  assert.match(await page.innerText('#bank-box'), /카카오뱅크[\s\S]*3333-12-3456789[\s\S]*예금주 김사장/);
  const active = await page.$$eval('.steps li.active', (lis) => lis.map((l) => l.dataset.step));
  assert.deepEqual(active, ['price', 'form']);

  // 빈 주문서로 제출하면 칸마다 안내, 서버로는 안 보냄
  await page.click('#submit-btn');
  assert.ok((await page.textContent('#err-name')).includes('성함'));
  assert.ok((await page.textContent('#err-phone')).includes('전화번호'));
  assert.ok((await page.textContent('#err-addr')).includes('주소'));
  assert.ok((await page.textContent('#err-agree')).includes('동의'));
  assert.equal(orders().length, 0);

  // 주소 검색이 안 열리면 직접 적도록 안내
  await page.click('#addr-search');
  await page.waitForFunction(() => document.querySelector('#toast').textContent.includes('주소를 직접'));

  await fillOrderForm(page, {
    name: '김민지', phone: '01012345678', addr1: '서울시 마포구 쿠키로 12', addr2: '101동 202호', request: '선물 포장 부탁드려요',
  });
  assert.equal(await page.inputValue('#f-phone'), '010-1234-5678', '전화번호 자동 하이픈');
  await shot(page, '2-금액확인-주문서.png');

  await page.click('#submit-btn');
  await page.waitForSelector('#step-done:not([hidden])');
  const done = await page.innerText('#done');
  assert.match(done, /주문이 접수됐어요!/);
  assert.match(done, /주문번호 1번/);
  assert.match(done, /입금하실 금액\s+28,500원/);
  assert.match(done, /카카오뱅크 3333-12-3456789/);
  assert.match(done, /입금자명\s+김민지/);
  assert.deepEqual(await page.$$eval('.steps li.active', (lis) => lis.map((l) => l.dataset.step)), ['pay']);
  await shot(page, '3-주문완료-입금안내.png');

  await page.click('#done button.btn-line');
  await page.waitForFunction(() => document.querySelector('#toast').textContent.includes('계좌번호'));
  assert.equal(await page.evaluate(() => navigator.clipboard.readText()), '3333-12-3456789');

  const rows = orders();
  assert.equal(rows.length, 1);
  assert.equal(rows[0]['상태'], '입금대기');
  assert.equal(rows[0]['입금자명'], '김민지');
  assert.equal(rows[0]['전화번호'], '010-1234-5678');
  assert.equal(rows[0]['주소'], '서울시 마포구 쿠키로 12 101동 202호');
  assert.equal(rows[0]['요청사항'], '선물 포장 부탁드려요');
  assert.equal(rows[0]['총금액'], 28500);
  assert.equal(stock('C1'), 48);
  assert.equal(stock('C4'), 29);
  assert.deepEqual(server.preflights, [], '브라우저가 사전 확인 요청(OPTIONS)을 보내면 실제 구글에선 실패해요');

  // 아이폰 단축어가 입금 문자를 보냄 → 입금확인 시트에 자동 기록
  const dep = await sendDepositSms('[카카오뱅크] 김민지(1234) 12/02 15:01 입금 28,500원 잔액 152,000원');
  assert.deepEqual(dep, { ok: true, result: 'matched', orderNo: 1 });
  assert.equal(paid().length, 1);
  assert.equal(paid()[0]['입금자명'], '김민지');
  assert.equal(paid()[0]['주소'], '서울시 마포구 쿠키로 12 101동 202호');

  // 사장님이 운송장번호 입력 → 손님이 배송 조회
  server.env.sheet('입금확인').getRange(2, 10).setValue('6012345678901');
  await page.click('#done .done-actions .btn-primary');
  await page.waitForSelector('#view-track:not([hidden])');
  assert.equal(await page.inputValue('#t-name'), '김민지', '방금 주문한 이름이 미리 채워짐');
  assert.equal(await page.inputValue('#t-phone'), '010-1234-5678');
  await page.click('#track-btn');
  await page.waitForSelector('.track-card');
  const track = await page.innerText('#track-result');
  assert.match(track, /주문번호 1번/);
  assert.match(track, /발송 완료/);
  assert.match(track, /로젠택배 운송장번호/);
  assert.match(track, /6012345678901/);
  assert.equal(await page.getAttribute('.track-site a', 'href'), 'https://www.ilogen.com/web/personal/tkSearch');
  assert.equal(await page.getAttribute('.track-site a', 'target'), '_blank');
  await shot(page, '4-배송조회.png');
  await page.context().close();
});

test('배송 조회: 입금 전 안내, 정보가 틀리면 없음', async () => {
  const page = await openPage();
  await page.waitForSelector(card('C2'));
  await page.click(plus('C2'));
  await page.click('#to-checkout');
  await fillOrderForm(page, { name: '이서준', phone: '010-2222-3333', addr1: '부산시 해운대구 바다로 7' });
  await page.click('#submit-btn');
  await page.waitForSelector('#step-done:not([hidden])');
  assert.match(await page.innerText('#done'), /주문번호 2번/);

  await page.click('#tab-track');
  await page.fill('#t-name', '이서준');
  await page.fill('#t-phone', '010-2222-3333');
  await page.click('#track-btn');
  await page.waitForSelector('.track-card');
  const t = await page.innerText('#track-result');
  assert.match(t, /입금 확인 전/);
  assert.match(t, /카카오뱅크 3333-12-3456789/);
  assert.match(t, /6,500원/);

  await page.fill('#t-phone', '010-9999-9999');
  await page.click('#track-btn');
  await page.waitForFunction(() => document.querySelector('#track-result').textContent.includes('일치하는 주문이 없어요'));
  await page.context().close();
});

test('주문서를 보내는 중 인터넷이 끊겨도 주문은 한 번만 들어감', async () => {
  const page = await openPage();
  await page.waitForSelector(card('C3'));
  await page.click(plus('C3'));
  await page.click('#to-checkout');
  await fillOrderForm(page, { name: '박지훈', phone: '010-6666-7777', addr1: '대구시 중구 빵길 3' });

  // 첫 번째 주문 요청: 서버는 처리했지만 응답이 손님에게 못 돌아온 상황
  let dropped = false;
  await page.route(/127\.0\.0\.1:8778\/exec/, async (route) => {
    if (!dropped && route.request().method() === 'POST') {
      dropped = true;
      await route.fetch();
      return route.abort('failed');
    }
    return route.continue();
  });
  const before = orders().length;
  await page.click('#submit-btn');
  await page.waitForSelector('#step-done:not([hidden])', { timeout: 15000 });
  assert.equal(dropped, true);
  assert.equal(orders().length, before + 1, '다시 보내도 주문은 하나');
  assert.match(await page.innerText('#done'), new RegExp('주문번호 ' + (before + 1) + '번'));
  await page.context().close();
});

test('고르는 사이 가격이 바뀌면 바뀐 금액을 보여주고 다시 주문', async () => {
  const page = await openPage();
  await page.waitForSelector(card('C2'));
  await page.click(plus('C2'));
  await page.click('#to-checkout');
  assert.equal(await page.textContent('#sum-total'), '6,500원');
  server.env.sheet('상품').getRange(3, 5).setValue(3500); // 진저브레드맨 3,000 → 3,500원
  await fillOrderForm(page, { name: '최영희', phone: '010-1111-2222', addr1: '광주시 북구 별길 9' });
  const before = orders().length;
  await page.click('#submit-btn');
  await page.waitForFunction(() => document.querySelector('#form-error').textContent.includes('바뀌었어요'));
  assert.equal(await page.textContent('#sum-total'), '7,000원');
  assert.equal(orders().length, before);
  await page.click('#submit-btn');
  await page.waitForSelector('#step-done:not([hidden])');
  assert.match(await page.innerText('#done'), /7,000원/);
  server.env.sheet('상품').getRange(3, 5).setValue(3000);
  await page.context().close();
});

test('10만원 이상이면 금액 확인에서 배송비 무료 (고르는 화면은 쿠키 금액만)', async () => {
  const page = await openPage();
  try {
    await page.waitForSelector(card('C4'));
    for (let i = 0; i < 5; i++) await page.click(plus('C4')); // 90,000원
    assert.equal(await page.textContent('#cart-total'), '90,000원');
    await page.click('#to-checkout');
    assert.match(await page.innerText('#summary'), /배송비\s+3,500원/);
    assert.equal(await page.textContent('#sum-total'), '93,500원');
    await page.click('#back-to-pick');
    await page.click(plus('C4')); // 108,000원
    assert.equal(await page.textContent('#cart-total'), '108,000원');
    await page.click('#to-checkout');
    assert.match(await page.innerText('#summary'), /배송비\s+무료\s+\(10만원 이상 무료 배송\)/);
    assert.equal(await page.textContent('#sum-total'), '108,000원');
    await fillOrderForm(page, { name: '정하늘', phone: '010-3333-4444', addr1: '인천시 연수구 별빛로 5' });
    await page.click('#submit-btn');
    await page.waitForSelector('#step-done:not([hidden])');
    assert.match(await page.innerText('#done'), /108,000원/);
    assert.equal(orders().at(-1)['배송비'], 0);
  } finally {
    await page.context().close();
  }
});

test('제주도 주소를 넣으면 배송비 4,500원으로 바뀌고, 10만원 이상이면 제주도도 무료', async () => {
  const page = await openPage();
  try {
    await page.waitForSelector(card('C1'));
    await page.click(plus('C1')); // 3,500원
    await page.click('#to-checkout');
    assert.equal(await page.textContent('#sum-total'), '7,000원');
    await fillOrderForm(page, { name: '고제주', phone: '010-5555-6666', addr1: '제주특별자치도 제주시 첨단로 242' });
    await page.fill('#f-zip', '63309');
    assert.match(await page.innerText('#summary'), /배송비 \(제주도\)\s+4,500원/);
    assert.equal(await page.textContent('#sum-total'), '8,000원');
    assert.equal(await page.textContent('#submit-btn'), '8,000원 주문하기');
    await shot(page, '6-제주배송비.png', false);
    await page.click('#submit-btn');
    await page.waitForSelector('#step-done:not([hidden])');
    assert.match(await page.innerText('#done'), /8,000원/);
    const last = orders().at(-1);
    assert.equal(last['배송비'], 4500);
    assert.equal(last['주소'], '(63309) 제주특별자치도 제주시 첨단로 242');
  } finally {
    await page.context().close();
  }
});

test('남은 수량까지만 담기고, 품절은 표시', async () => {
  server.env.sheet('상품').getRange(5, 6).setValue(2); // 선물세트 2개 남음
  server.env.sheet('상품').getRange(3, 6).setValue(0); // 진저브레드맨 품절
  const page = await openPage();
  await page.waitForSelector(card('C4'));
  assert.match(await page.innerText(card('C4')), /2개 남음/);
  assert.match(await page.innerText(card('C2')), /품절/);
  assert.equal(await page.isDisabled(plus('C2')), true);
  await page.click(plus('C4'));
  await page.click(plus('C4'));
  assert.equal(await page.isDisabled(plus('C4')), true);
  assert.equal(await page.textContent(`${card('C4')} .qty`), '2');
  server.env.sheet('상품').getRange(5, 6).setValue(30);
  server.env.sheet('상품').getRange(3, 6).setValue(50);
  await page.context().close();
});

test('주문 마감이면 마감 안내, 담기 버튼 잠김 (배송 조회는 가능)', async () => {
  server.env.setSetting('주문받기', '아니오');
  const page = await openPage();
  try {
    await page.waitForSelector(card('C1'));
    assert.match(await page.innerText('#banner'), /주문은 마감됐어요/);
    assert.equal(await page.isDisabled(plus('C1')), true);
    assert.equal(await page.isVisible('#cartbar'), false);
    await shot(page, '5-주문마감.png', false);
    await page.click('#tab-track');
    await page.waitForSelector('#view-track:not([hidden])');
    assert.equal(await page.isVisible('#track-form'), true);
  } finally {
    server.env.setSetting('주문받기', '예');
    await page.context().close();
  }
});

test('마감일시를 넣으면 공지 맨 위에 마감 시각 표시', async () => {
  server.env.setSetting('주문마감일시', '2099-12-20 23:59');
  const page = await openPage();
  try {
    await page.waitForSelector('.notice .deadline');
    assert.match(await page.innerText('.notice .deadline'), /12월 20일 23:59에 주문이 마감돼요/);
  } finally {
    server.env.setSetting('주문마감일시', '');
    await page.context().close();
  }
});

test('서버 주소를 아직 안 넣었으면 설정 안내', async () => {
  const page = await openPage();
  const unset = fs.readFileSync(path.join(__dirname, '..', 'site', 'config.js'), 'utf8')
    .replace(/SCRIPT_URL:\s*'[^']*'/, "SCRIPT_URL: 'https://script.google.com/macros/s/여기에_웹앱_주소를_붙여넣으세요/exec'");
  await page.route(/\/config\.js$/, (route) => route.fulfill({ body: unset, contentType: 'text/javascript' }));
  await page.reload();
  await page.waitForFunction(() => document.querySelector('#banner').textContent.includes('SCRIPT_URL'));
  await page.context().close();
});

test('브라우저 콘솔 오류 없음', () => {
  assert.deepEqual(consoleErrors, []);
});
