/** @OnlyCurrentDoc */
/**
 * ================================================================
 *  🍪 기념일 쿠키 주문 서버 (Google Apps Script)
 * ================================================================
 *  이 파일 "전체"를 구글 시트의 [확장 프로그램] → [Apps Script]
 *  편집기에 붙여넣고 저장하세요. 자세한 순서는 README.md 1단계를 보세요.
 *
 *  시트 구성 (setup 을 실행하면 자동으로 만들어져요)
 *   - 설정         : 주문받기, 마감일시, 계좌, 배송비, 제주배송비, 무료배송기준, 택배사, 입금확인키
 *   - 상품         : 사이트에 보이는 쿠키 목록 (여기를 고치면 사이트에 바로 반영)
 *   - 주문접수     : 들어온 모든 주문 (상태: 입금대기 / 입금확인 / 취소)
 *   - 입금확인     : 입금이 확인된 주문만, 주문번호 순서대로 (엑셀로 내려받는 시트)
 *   - 입금문자기록 : 아이폰에서 받은 입금 문자와 자동 처리 결과
 * ================================================================
 */

const VERSION = '2026-12-02d';

const SHEETS = {
  settings: '설정',
  products: '상품',
  orders: '주문접수',
  paid: '입금확인',
  sms: '입금문자기록',
};

const STATUS = { waiting: '입금대기', paid: '입금확인', canceled: '취소' };

const TZ = 'Asia/Seoul';
const MAX_QTY = 99;           // 쿠키 한 종류당 최대 주문 수량
const LOCK_WAIT_MS = 25000;   // 주문이 몰릴 때 순서를 기다리는 최대 시간
const MATCHED_MARK = '✅';

// ── 시트 열 구성 (열 순서를 바꾸면 안 돼요. 맨 오른쪽에 열을 더 붙이는 건 괜찮아요) ──
const ORDER_HEADERS = ['주문번호', '주문일시', '상태', '입금자명', '전화번호', '주소', '주문내역',
  '상품금액', '배송비', '총금액', '요청사항', '입금확인일시', '시스템용(수정 금지)'];
const OC = { no: 1, date: 2, status: 3, name: 4, phone: 5, address: 6, items: 7,
  subtotal: 8, shipping: 9, total: 10, request: 11, paidAt: 12, meta: 13 };

const PAID_HEADERS = ['주문번호', '주문일시', '입금확인일시', '입금자명', '전화번호', '주소',
  '주문내역', '총금액', '요청사항', '운송장번호'];
const PC = { no: 1, date: 2, paidAt: 3, total: 8, tracking: 10 };

const PRODUCT_HEADERS = ['상품코드', '판매', '상품명', '설명', '가격', '재고', '이미지'];
const PRC = { code: 1, onSale: 2, name: 3, desc: 4, price: 5, stock: 6, image: 7 };

const SMS_HEADERS = ['받은시각', '문자내용', '처리결과', '주문번호'];

const SETTING_ROWS = [
  ['주문받기', '예', "'예'면 주문을 받고, '아니오'로 바꾸면 사이트 주문이 바로 마감돼요."],
  ['주문마감일시', '', '예) 2026-12-20 23:59 — 이 시각이 지나면 자동으로 마감돼요. 비워두면 사용 안 함.'],
  ['은행', '카카오뱅크', '손님에게 보여줄 입금 은행'],
  ['계좌번호', '3333-00-0000000', '⚠️ 실제 가게 계좌번호로 꼭 바꿔주세요'],
  ['예금주', '홍길동', '⚠️ 실제 예금주 이름으로 꼭 바꿔주세요'],
  ['배송비', '3500', '숫자만 적어주세요. 0이면 무료배송'],
  ['제주배송비', '4500', '제주도 주소일 때 배송비. 비워두면 일반 배송비와 같아요'],
  ['무료배송기준', '100000', '상품 금액이 이 금액 이상이면 배송비 0원 (제주도 포함). 비워두면 사용 안 함'],
  ['택배사', '로젠택배', '배송 조회 화면에 운송장번호와 함께 보여요'],
  ['입금확인키', '', '자동으로 만들어져요. 아이폰 단축어에 넣는 비밀번호라 다른 사람에게 알려주면 안 돼요.'],
];

const SAMPLE_PRODUCTS = [
  ['C1', '예', '트리 슈가쿠키', '버터 향 가득한 트리 모양 아이싱 쿠키', 3500, 50, 'tree.svg'],
  ['C2', '예', '진저브레드맨', '시나몬·생강 향이 은은한 촉촉한 쿠키', 3000, 50, 'gingerbread.svg'],
  ['C3', '예', '눈꽃 아이싱쿠키', '하얀 눈꽃을 한 땀 한 땀 그린 쿠키', 3000, '', 'snowflake.svg'],
  ['C4', '예', '크리스마스 선물세트 (6개입)', '트리·진저브레드·눈꽃 쿠키 6개 + 선물 포장', 18000, 30, 'giftbox.svg'],
];


/* =================================================================
 *  1. 처음 설정하기 — 편집기 위쪽에서 setup 을 고르고 [실행]을 누르세요.
 *     몇 초 안에 끝나고, 결과는 아래 '실행 로그'에 보여요.
 *     여러 번 실행해도 이미 있는 시트와 값은 건드리지 않아요.
 * ================================================================= */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);

  // 설정 시트
  let settings = ss.getSheetByName(SHEETS.settings);
  if (!settings) {
    settings = ss.insertSheet(SHEETS.settings);
    settings.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]);
    styleHeader_(settings, 3);
    settings.setColumnWidth(1, 120);
    settings.setColumnWidth(2, 240);
    settings.setColumnWidth(3, 560);
  }
  let map = readSettingMap_(settings);
  SETTING_ROWS.forEach(function (r) {
    if (map[r[0]]) return;                       // 이미 있는 항목은 그대로
    const row = settings.getLastRow() + 1;
    settings.getRange(row, 2).setNumberFormat('@'); // 값 칸은 적은 그대로 글자로 보관
    settings.getRange(row, 1, 1, 3).setValues([[r[0], r[1], r[2]]]);
  });
  map = readSettingMap_(settings);
  let key = str_(map['입금확인키'].value);
  if (!key) {
    key = newKey_();
    settings.getRange(map['입금확인키'].row, 2).setValue(key);
  }
  settings.getRange(2, 2, settings.getLastRow() - 1, 1).setDataValidation(null);
  settings.getRange(map['주문받기'].row, 2).setDataValidation(listRule_(['예', '아니오']));

  // 상품 시트 (처음 한 번만 예시 쿠키를 넣어요)
  if (!ss.getSheetByName(SHEETS.products)) {
    const p = ss.insertSheet(SHEETS.products);
    p.getRange(1, 1, 1, PRODUCT_HEADERS.length).setValues([PRODUCT_HEADERS]);
    p.getRange(2, 1, SAMPLE_PRODUCTS.length, PRODUCT_HEADERS.length).setValues(SAMPLE_PRODUCTS);
    styleHeader_(p, PRODUCT_HEADERS.length);
    p.getRange(2, PRC.onSale, 200, 1).setDataValidation(listRule_(['예', '아니오']));
    p.getRange(2, PRC.price, 200, 2).setNumberFormat('#,##0');
    [90, 70, 220, 320, 90, 70, 200].forEach(function (w, i) { p.setColumnWidth(i + 1, w); });
  }

  ensureOrderSheets_(ss);

  // 새 시트를 만들 때 생기는 빈 기본 시트 정리
  ss.getSheets().forEach(function (sh) {
    const n = sh.getName();
    if ((n === '시트1' || n === 'Sheet1') && sh.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(sh);
    }
  });

  const msg = '처음 설정이 끝났어요! 🎄\n\n' +
    '1) [설정] 시트: 계좌번호·예금주·배송비를 실제 값으로 바꿔주세요.\n' +
    '2) [상품] 시트: 쿠키 이름·가격·재고를 고쳐주세요.\n' +
    '3) 이어서 README 의 "웹 앱으로 배포" 단계를 진행하세요.\n\n' +
    '입금확인키: ' + key + '\n(아이폰 단축어에 넣는 값이에요. [설정] 시트에도 적혀 있어요.)';
  // 편집기에서 실행할 때 확인 창(alert)을 띄우면 시트 화면에서 [확인]을 누를 때까지 멈춰서,
  // 여기서는 실행 로그와 시트 오른쪽 아래 짧은 알림(toast)으로만 알려요.
  console.log(msg);
  try { ss.toast('처음 설정이 끝났어요! [설정] 시트를 확인하세요.', '🍪 쿠키가게', 10); } catch (err) { /* 무시 */ }
  return msg;
}

/** 시트 메뉴의 [처음 설정하기] — 시트 화면에서 누르므로 확인 창으로 결과를 보여줘요 */
function menuSetup() {
  SpreadsheetApp.getUi().alert(setup());
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🍪 쿠키가게')
    .addItem('처음 설정하기', 'menuSetup')
    .addItem('입금 문자 직접 넣기 (자동 확인이 안 될 때·테스트)', 'menuManualDeposit')
    .addSeparator()
    .addItem('새 기념일 시작하기 (주문 기록 보관)', 'startNewSeason')
    .addToUi();
}

function ensureOrderSheets_(ss) {
  if (!ss.getSheetByName(SHEETS.orders)) {
    const sh = ss.insertSheet(SHEETS.orders);
    sh.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]);
    styleHeader_(sh, ORDER_HEADERS.length);
    const n = sh.getMaxRows() - 1;
    sh.getRange(2, OC.status, n, 1).setDataValidation(listRule_([STATUS.waiting, STATUS.paid, STATUS.canceled]));
    sh.getRange(2, OC.date, n, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(2, OC.paidAt, n, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(2, OC.subtotal, n, 3).setNumberFormat('#,##0');
    [70, 130, 80, 90, 120, 320, 260, 80, 70, 90, 220, 130, 80].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    sh.hideColumns(OC.meta);
  }
  if (!ss.getSheetByName(SHEETS.paid)) {
    const sh = ss.insertSheet(SHEETS.paid);
    sh.getRange(1, 1, 1, PAID_HEADERS.length).setValues([PAID_HEADERS]);
    styleHeader_(sh, PAID_HEADERS.length);
    const n = sh.getMaxRows() - 1;
    sh.getRange(2, PC.date, n, 2).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(2, PC.total, n, 1).setNumberFormat('#,##0');
    sh.getRange(2, PC.tracking, n, 1).setNumberFormat('@'); // 운송장번호가 숫자로 바뀌지 않게
    [70, 130, 130, 90, 120, 320, 260, 90, 220, 150].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  }
  if (!ss.getSheetByName(SHEETS.sms)) {
    const sh = ss.insertSheet(SHEETS.sms);
    sh.getRange(1, 1, 1, SMS_HEADERS.length).setValues([SMS_HEADERS]);
    styleHeader_(sh, SMS_HEADERS.length);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    [150, 420, 300, 90].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  }
}


/* =================================================================
 *  2. 웹 주소로 들어오는 요청 (사이트·아이폰 단축어)
 * ================================================================= */
function doGet(e) {
  return respond_(function () {
    const action = param_(e, 'action');
    if (action === 'shop') return apiShop_();
    return { ok: true, message: '쿠키 주문 서버가 잘 동작하고 있어요 🍪', version: VERSION };
  });
}

function doPost(e) {
  return respond_(function () {
    const body = parseBody_(e);
    const action = param_(e, 'action') || str_(body.action);
    if (action === 'order') return apiOrder_(body);
    if (action === 'track') return apiTrack_(body);
    if (action === 'deposit') {
      const text = body.text !== undefined ? body.text : param_(e, 'text');
      return apiDeposit_(param_(e, 'key') || body.key, text);
    }
    return fail_('UNKNOWN', '알 수 없는 요청이에요.');
  });
}

/** 사이트가 처음 열릴 때: 쿠키 목록, 주문 가능 여부, 배송비, 입금 계좌 */
function apiShop_() {
  const s = getSettings_();
  const closed = closedReason_(s, new Date());
  return {
    ok: true,
    open: !closed,
    closedReason: closed,
    deadline: s.deadline ? fmt_(s.deadline, 'M월 d일 HH:mm') : '',
    shippingFee: s.shippingFee,
    jejuShippingFee: s.jejuShippingFee,
    freeShippingOver: s.freeShippingOver,
    bank: s.bank,
    carrier: s.carrier,
    products: readProducts_().filter(function (p) { return p.onSale; }).map(function (p) {
      return { code: p.code, name: p.name, desc: p.desc, price: p.price, image: p.image, remaining: p.stock };
    }),
  };
}

/** 주문서 제출 */
function apiOrder_(body) {
  if (str_(body.website)) return fail_('INVALID', '주문을 접수하지 못했어요.'); // 자동 등록 프로그램 막는 숨김 칸

  const name = cleanText_(body.name, 20);
  const phone = digits_(body.phone);
  const address = cleanText_(body.address, 200);
  const request = cleanMultiline_(body.request, 300);
  const rid = str_(body.rid).replace(/[^\w-]/g, '').slice(0, 64);

  if (name.length < 2) return fail_('INVALID', '입금자 성함을 2글자 이상 적어주세요.');
  if (!/^0\d{8,10}$/.test(phone)) return fail_('INVALID', '전화번호를 다시 확인해 주세요.');
  if (address.length < 5) return fail_('INVALID', '받으실 주소를 정확히 적어주세요.');
  if (body.agree !== true) return fail_('INVALID', '개인정보 수집·이용에 동의해 주세요.');

  const wanted = {};
  const items = Array.isArray(body.items) ? body.items : [];
  for (let i = 0; i < items.length; i++) {
    const code = str_(items[i] && items[i].code);
    const qty = Number(items[i] && items[i].qty);
    if (!code || !Number.isInteger(qty) || qty < 1) return fail_('INVALID', '쿠키 수량을 다시 확인해 주세요.');
    wanted[code] = (wanted[code] || 0) + qty;
    if (wanted[code] > MAX_QTY) return fail_('INVALID', '한 종류당 ' + MAX_QTY + '개까지 주문할 수 있어요.');
  }
  const codes = Object.keys(wanted);
  if (!codes.length) return fail_('INVALID', '쿠키를 1개 이상 골라주세요.');

  return withLock_(function () {
    const s = getSettings_();
    const ordersSh = getSheet_(SHEETS.orders);

    // 같은 주문서가 두 번 들어오면(인터넷이 끊겨 다시 보낸 경우 등) 처음 주문을 그대로 알려줘요
    if (rid) {
      const dup = readOrders_(ordersSh).filter(function (o) { return o.meta.rid === rid; })[0];
      if (dup) return { ok: true, duplicate: true, order: receipt_(dup, s) };
    }

    if (closedReason_(s, new Date())) return fail_('CLOSED', '지금은 주문을 받지 않아요. 다음 기념일에 만나요!');

    const byCode = {};
    readProducts_().forEach(function (p) { byCode[p.code] = p; });
    const lines = [];
    for (let i = 0; i < codes.length; i++) {
      const p = byCode[codes[i]];
      const qty = wanted[codes[i]];
      if (!p || !p.onSale) return fail_('UNAVAILABLE', '판매가 끝난 쿠키가 있어요. 새로고침한 뒤 다시 골라주세요.');
      if (p.stock !== null && qty > p.stock) {
        return fail_('SOLD_OUT', p.stock === 0
          ? '‘' + p.name + '’ 쿠키가 방금 품절됐어요.'
          : '‘' + p.name + '’ 쿠키는 지금 ' + p.stock + '개까지만 주문할 수 있어요.');
      }
      lines.push({ code: p.code, name: p.name, price: p.price, qty: qty, row: p.row, stock: p.stock });
    }

    const subtotal = lines.reduce(function (sum, l) { return sum + l.price * l.qty; }, 0);
    const shipping = shippingFor_(s, subtotal, address);
    const total = subtotal + shipping;
    if (body.expectedTotal !== undefined && body.expectedTotal !== null && Number(body.expectedTotal) !== total) {
      return fail_('PRICE_CHANGED', '그사이 가격이나 배송비가 바뀌었어요. 바뀐 금액을 확인하고 다시 주문해 주세요.');
    }

    // 재고 빼기 (재고 칸이 비어 있는 쿠키는 무제한이라 그대로 둬요)
    const productsSh = getSheet_(SHEETS.products);
    lines.forEach(function (l) {
      if (l.stock !== null) productsSh.getRange(l.row, PRC.stock).setValue(l.stock - l.qty);
    });

    const orderNo = nextOrderNo_(ordersSh);
    const now = new Date();
    const itemsText = lines.map(function (l) { return l.name + ' ×' + l.qty; }).join(', ');
    const meta = {
      rid: rid,
      items: lines.map(function (l) {
        return { code: l.code, name: l.name, price: l.price, qty: l.qty, stocked: l.stock !== null };
      }),
      stockReturned: false,
    };
    ordersSh.appendRow([orderNo, now, STATUS.waiting, safeText_(name), safeText_(formatPhone_(phone)),
      safeText_(address), safeText_(itemsText), subtotal, shipping, total, safeText_(request), '',
      JSON.stringify(meta)]);

    return {
      ok: true,
      order: { orderNo: orderNo, name: name, itemsText: itemsText, subtotal: subtotal,
        shippingFee: shipping, total: total, bank: s.bank },
    };
  });
}

/** 배송(운송장) 조회: 주문할 때 적은 이름 + 전화번호 */
function apiTrack_(body) {
  const name = normName_(body.name);
  const phone = phoneKey_(body.phone);
  if (name.length < 2 || phone.length < 8) return fail_('INVALID', '주문할 때 적은 이름과 전화번호를 입력해 주세요.');

  const s = getSettings_();
  const tracking = readTrackingMap_();
  const found = readOrders_(getSheet_(SHEETS.orders)).filter(function (o) {
    return normName_(o.name) === name && phoneKey_(o.phone) === phone;
  }).sort(function (a, b) { return b.no - a.no; });

  return {
    ok: true,
    bank: s.bank,
    carrier: s.carrier,
    orders: found.map(function (o) {
      return {
        orderNo: o.no,
        date: o.date instanceof Date ? fmt_(o.date, 'yyyy-MM-dd') : str_(o.date).slice(0, 10),
        itemsText: o.itemsText,
        total: o.total,
        status: o.status,
        trackingNo: o.status === STATUS.paid ? (tracking[o.no] || '') : '',
      };
    }),
  };
}

/** 아이폰 단축어가 보내는 입금 문자 */
function apiDeposit_(key, text) {
  const s = getSettings_();
  if (!s.depositKey || str_(key) !== s.depositKey) {
    return fail_('UNAUTHORIZED', '입금확인키가 맞지 않아요. 단축어에 넣은 주소를 다시 확인해 주세요.');
  }
  const msg = cleanMultiline_(text, 1000);
  return withLock_(function () {
    if (!msg) {
      getSheet_(SHEETS.sms).appendRow([new Date(), '', '⚠️ 문자 내용이 비어 있음 → 단축어의 text 칸 설정 확인', '']);
      return fail_('INVALID', '문자 내용이 비어 있어요.');
    }
    return processDepositText_(msg);
  });
}


/* =================================================================
 *  3. 입금 문자 → 주문 자동 매칭
 *     "입금자명 + 금액"이 모두 맞는 '입금대기' 주문을 찾아 입금확인으로 바꿔요.
 * ================================================================= */
function processDepositText_(msg) {
  const smsSh = getSheet_(SHEETS.sms);
  const log = function (result, orderNo) {
    smsSh.appendRow([new Date(), safeText_(msg), result, safeText_(orderNo === undefined ? '' : String(orderNo))]);
  };

  if (alreadyMatched_(smsSh, msg)) {
    log('이미 처리한 문자라 건너뜀');
    return { ok: true, result: 'duplicate' };
  }
  if (msg.indexOf('입금') === -1) {
    log("'입금' 글자가 없어 건너뜀");
    return { ok: true, result: 'ignored' };
  }

  const amounts = extractAmounts_(msg);
  const ordersSh = getSheet_(SHEETS.orders);
  const candidates = readOrders_(ordersSh).filter(function (o) {
    return o.status === STATUS.waiting && amounts.indexOf(o.total) !== -1 && nameInText_(o.name, msg);
  });

  if (!candidates.length) {
    log('⚠️ 이름·금액이 맞는 입금대기 주문 없음 → 직접 확인 필요');
    return { ok: true, result: 'unmatched' };
  }
  const phones = {};
  candidates.forEach(function (o) { phones[phoneKey_(o.phone)] = true; });
  if (Object.keys(phones).length > 1) {
    log('⚠️ 이름·금액이 같은 주문이 여러 개 → 직접 확인 필요',
      candidates.map(function (o) { return o.no; }).join(', '));
    return { ok: true, result: 'ambiguous' };
  }

  candidates.sort(function (a, b) { return a.no - b.no; });
  const target = candidates[0];
  setPaid_(ordersSh, target);
  log(MATCHED_MARK + ' 자동 입금확인', target.no);
  return { ok: true, result: 'matched', orderNo: target.no };
}

/** 문자에서 입금 금액 후보 찾기 (잔액·날짜·시간·계좌번호 조각은 빼요) */
function extractAmounts_(msg) {
  const re = /\d{1,3}(?:,\d{3})+|\d+/g;
  const strong = [];
  const weak = [];
  let m;
  while ((m = re.exec(msg)) !== null) {
    const start = m.index;
    const end = start + m[0].length;
    const before = msg.slice(Math.max(0, start - 6), start);
    const next2 = msg.slice(end, end + 2);
    const prev2 = msg.slice(Math.max(0, start - 2), start);
    if (before.indexOf('잔액') !== -1) continue;                          // 잔액
    if (/^[\/:.]\d/.test(next2) || /\d[\/:.]$/.test(prev2)) continue;   // 날짜·시간 (12/02, 14:30)
    if (/^[*\-]/.test(next2) || /[*\-]$/.test(prev2)) continue;         // 계좌번호 조각 (3333-**-1234)
    const value = Number(m[0].replace(/,/g, ''));
    if (!value) continue;
    if (/^\s?원/.test(msg.slice(end, end + 2)) || /입금\s*:?\s*$/.test(before)) strong.push(value);
    else weak.push(value);
  }
  return strong.length ? strong : weak;
}

/** 주문자 이름이 문자 안에 있는지 (은행이 '홍*동'처럼 가린 경우도 인정) */
function nameInText_(name, msg) {
  const n = normName_(name);
  if (!n) return false;
  if (normName_(msg).indexOf(n) !== -1) return true;
  const masked = msg.match(/[가-힣A-Za-z]*\*+[가-힣A-Za-z*]*/g) || [];
  return masked.some(function (tok) {
    if (!tok.replace(/\*/g, '') || tok.length !== n.length) return false;
    const pattern = tok.split('').map(function (ch) { return ch === '*' ? '.' : escapeRe_(ch); }).join('');
    return new RegExp('^' + pattern + '$', 'i').test(n);
  });
}

function alreadyMatched_(smsSh, msg) {
  const last = smsSh.getLastRow();
  if (last < 2) return false;
  const start = Math.max(2, last - 99);
  return smsSh.getRange(start, 1, last - start + 1, 3).getValues().some(function (r) {
    return str_(r[2]).indexOf(MATCHED_MARK) === 0 && str_(r[1]) === msg;
  });
}


/* =================================================================
 *  4. 입금확인 시트(엑셀) 맞추기
 * ================================================================= */
function setPaid_(ordersSh, o) {
  ordersSh.getRange(o.row, OC.status).setValue(STATUS.paid);
  if (!o.paidAt) {
    o.paidAt = new Date();
    ordersSh.getRange(o.row, OC.paidAt).setValue(o.paidAt);
  }
  o.status = STATUS.paid;
  upsertPaid_(o);
}

/** 입금확인 시트에 넣거나 고치고, 주문번호 순서로 정렬 (운송장번호 칸은 건드리지 않음) */
function upsertPaid_(o) {
  const sh = getSheet_(SHEETS.paid);
  const values = [o.no, o.date, o.paidAt, safeText_(o.name), safeText_(o.phone), safeText_(o.address),
    safeText_(o.itemsText), o.total, safeText_(o.request)];
  const row = findRowByNo_(sh, o.no);
  if (row) sh.getRange(row, 1, 1, values.length).setValues([values]);
  else sh.appendRow(values);
  const last = sh.getLastRow();
  if (last >= 3) {
    sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), PAID_HEADERS.length))
      .sort({ column: PC.no, ascending: true });
  }
}

function removePaid_(no) {
  const sh = getSheet_(SHEETS.paid);
  const row = findRowByNo_(sh, no);
  if (row) sh.deleteRow(row);
}

/**
 * [주문접수] 시트에서 '상태' 칸을 직접 바꾸면 자동으로 실행돼요.
 *  - 입금확인 → [입금확인] 시트에 추가
 *  - 입금대기·취소 → [입금확인] 시트에서 빠짐
 *  - 취소 → 재고를 되돌림 (취소를 풀면 다시 뺌)
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sh = e.range.getSheet();
    if (sh.getName() !== SHEETS.orders) return;
    const c1 = e.range.getColumn();
    const c2 = c1 + e.range.getNumColumns() - 1;
    if (OC.status < c1 || OC.status > c2) return;
    const r1 = Math.max(2, e.range.getRow());
    const r2 = e.range.getRow() + e.range.getNumRows() - 1;
    if (r2 < r1) return;
    runWithOptionalLock_(function () {
      for (let r = r1; r <= r2; r++) syncOrderRow_(sh, r);
    });
  } catch (err) {
    console.error('상태 변경 처리 중 오류: ' + (err && err.stack ? err.stack : err));
  }
}

function syncOrderRow_(ordersSh, rowNum) {
  const o = rowToOrder_(ordersSh.getRange(rowNum, 1, 1, ORDER_HEADERS.length).getValues()[0], rowNum);
  if (!o.no) return;

  if (o.status === STATUS.canceled && !o.meta.stockReturned) {
    moveStock_(o.meta.items, +1);
    o.meta.stockReturned = true;
    ordersSh.getRange(rowNum, OC.meta).setValue(JSON.stringify(o.meta));
  } else if (o.status !== STATUS.canceled && o.meta.stockReturned) {
    moveStock_(o.meta.items, -1);
    o.meta.stockReturned = false;
    ordersSh.getRange(rowNum, OC.meta).setValue(JSON.stringify(o.meta));
  }

  if (o.status === STATUS.paid) {
    if (!o.paidAt) {
      o.paidAt = new Date();
      ordersSh.getRange(rowNum, OC.paidAt).setValue(o.paidAt);
    }
    upsertPaid_(o);
  } else {
    if (o.status === STATUS.waiting && o.paidAt) ordersSh.getRange(rowNum, OC.paidAt).setValue('');
    removePaid_(o.no);
  }
}

function moveStock_(items, sign) {
  const sh = getSheet_(SHEETS.products);
  const byCode = {};
  readProducts_().forEach(function (p) { byCode[p.code] = p; });
  (items || []).forEach(function (it) {
    const p = byCode[it.code];
    if (!it.stocked || !p || p.stock === null) return; // 재고를 세지 않는 쿠키는 그대로
    p.stock = Math.max(0, p.stock + sign * Number(it.qty || 0));
    sh.getRange(p.row, PRC.stock).setValue(p.stock);
  });
}


/* =================================================================
 *  5. 시트 메뉴 기능
 * ================================================================= */
function menuManualDeposit() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('입금 문자 직접 넣기',
    '은행에서 온 입금 문자를 그대로 붙여넣어 주세요.\n(자동 확인이 안 됐을 때나 미리 테스트해 볼 때 써요)',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const msg = cleanMultiline_(res.getResponseText(), 1000);
  if (!msg) return;
  const out = withLock_(function () { return processDepositText_(msg); });
  const text = {
    matched: '✅ 주문번호 ' + out.orderNo + '번 입금확인 완료! [입금확인] 시트에 들어갔어요.',
    unmatched: '⚠️ 이름과 금액이 맞는 입금대기 주문을 찾지 못했어요.\n[주문접수] 시트에서 상태를 직접 "입금확인"으로 바꿔주세요.',
    ambiguous: '⚠️ 이름·금액이 같은 주문이 여러 개라 자동으로 고르지 않았어요. 직접 확인해 주세요.',
    duplicate: '이미 처리한 문자예요.',
    ignored: "'입금'이라는 글자가 없어서 입금 문자로 보지 않았어요.",
  }[out.result] || out.message || '처리하지 못했어요.';
  ui.alert(text);
}

function startNewSeason() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert('새 기념일 시작하기',
    '지금의 [주문접수]·[입금확인]·[입금문자기록] 시트는 이름 뒤에 "_보관날짜"를 붙여 그대로 보관하고, 빈 시트를 새로 만들어요.\n' +
    '[상품]·[설정] 시트는 그대로이고, 주문번호는 1번부터 다시 시작해요.\n\n진행할까요?',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;
  const out = withLock_(function () {
    archiveSeason_(SpreadsheetApp.getActiveSpreadsheet());
    return { ok: true };
  });
  ui.alert(out.ok
    ? '완료! 이제 [상품] 시트를 새 기념일 쿠키로 바꾸고, [설정]에서 주문받기·마감일시를 확인하세요.'
    : out.message);
}

function archiveSeason_(ss) {
  const stamp = fmt_(new Date(), 'yyMMdd');
  [SHEETS.orders, SHEETS.paid, SHEETS.sms].forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    let newName = name + '_보관' + stamp;
    let i = 2;
    while (ss.getSheetByName(newName)) newName = name + '_보관' + stamp + '_' + (i++);
    sh.setName(newName);
  });
  ensureOrderSheets_(ss);
}


/* =================================================================
 *  6. 읽기 도우미
 * ================================================================= */
function getSheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('[' + name + '] 시트가 없어요. Apps Script 편집기에서 setup 을 먼저 실행해 주세요.');
  return sh;
}

function readSettingMap_(sheet) {
  const map = {};
  const last = sheet.getLastRow();
  if (last < 2) return map;
  sheet.getRange(2, 1, last - 1, 2).getValues().forEach(function (r, i) {
    const k = str_(r[0]);
    if (k && !map[k]) map[k] = { row: i + 2, value: r[1] };
  });
  return map;
}

function getSettings_() {
  const m = readSettingMap_(getSheet_(SHEETS.settings));
  const v = function (k) { return m[k] ? m[k].value : ''; };
  const shippingFee = Math.max(0, toInt_(v('배송비'), 0));
  return {
    open: isYes_(v('주문받기')),
    deadline: parseDateTime_(v('주문마감일시')),
    bank: { name: str_(v('은행')), account: str_(v('계좌번호')), holder: str_(v('예금주')) },
    shippingFee: shippingFee,
    jejuShippingFee: Math.max(0, toInt_(v('제주배송비'), shippingFee)), // 비어 있으면 일반 배송비
    freeShippingOver: Math.max(0, toInt_(v('무료배송기준'), 0)), // 0 이면 사용 안 함
    carrier: str_(v('택배사')),
    depositKey: str_(v('입금확인키')),
  };
}

/** 배송비: 상품 금액이 무료배송 기준 이상이면 0원(제주도 포함), 아니면 제주도는 제주배송비 */
function shippingFor_(s, subtotal, address) {
  if (s.freeShippingOver > 0 && subtotal >= s.freeShippingOver) return 0;
  return isJeju_(address) ? s.jejuShippingFee : s.shippingFee;
}

/**
 * 제주도 주소인지 판별 (사이트 app.js 의 isJeju 와 똑같이 맞춰야 해요)
 *  - 맨 앞 (우편번호)가 63000~63644 이거나
 *  - 주소가 '제주'로 시작하거나, 제주특별자치도·제주도·제주시·서귀포 가 들어 있으면 제주도
 */
function isJeju_(address) {
  const a = str_(address);
  const zip = a.match(/^\((\d{5})\)/);
  if (zip && Number(zip[1]) >= 63000 && Number(zip[1]) <= 63644) return true;
  const rest = a.replace(/^\(\d{5}\)\s*/, '');
  return /^제주/.test(rest) || /제주특별자치도|제주도|제주시|서귀포/.test(rest);
}

function closedReason_(s, now) {
  if (!s.open) return 'manual';
  if (s.deadline && now.getTime() >= s.deadline.getTime()) return 'deadline';
  return '';
}

function readProducts_() {
  const sh = getSheet_(SHEETS.products);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const seen = {};
  const list = [];
  sh.getRange(2, 1, last - 1, PRODUCT_HEADERS.length).getValues().forEach(function (r, i) {
    const code = str_(r[PRC.code - 1]);
    const name = str_(r[PRC.name - 1]);
    const price = toInt_(r[PRC.price - 1], -1);
    if (!code || !name || price < 0 || seen[code]) return; // 빈 줄·덜 적은 줄·겹치는 코드는 건너뜀
    seen[code] = true;
    const stock = str_(r[PRC.stock - 1]) === '' ? null : toInt_(r[PRC.stock - 1], null);
    list.push({
      row: i + 2,
      code: code,
      name: name,
      desc: str_(r[PRC.desc - 1]),
      price: price,
      onSale: !isNo_(r[PRC.onSale - 1]),
      stock: stock === null ? null : Math.max(0, stock),
      image: str_(r[PRC.image - 1]),
    });
  });
  return list;
}

function readOrders_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, ORDER_HEADERS.length).getValues()
    .map(function (r, i) { return rowToOrder_(r, i + 2); })
    .filter(function (o) { return o.no > 0; });
}

function rowToOrder_(r, row) {
  let meta = {};
  try { meta = JSON.parse(str_(r[OC.meta - 1]) || '{}') || {}; } catch (err) { meta = {}; }
  if (!Array.isArray(meta.items)) meta.items = [];
  return {
    row: row,
    no: Number(r[OC.no - 1]) || 0,
    date: r[OC.date - 1],
    status: str_(r[OC.status - 1]),
    name: str_(r[OC.name - 1]),
    phone: str_(r[OC.phone - 1]),
    address: str_(r[OC.address - 1]),
    itemsText: str_(r[OC.items - 1]),
    subtotal: toInt_(r[OC.subtotal - 1], 0),
    shipping: toInt_(r[OC.shipping - 1], 0),
    total: toInt_(r[OC.total - 1], 0),
    request: str_(r[OC.request - 1]),
    paidAt: r[OC.paidAt - 1] || '',
    meta: meta,
  };
}

function receipt_(o, s) {
  return { orderNo: o.no, name: o.name, itemsText: o.itemsText, subtotal: o.subtotal,
    shippingFee: o.shipping, total: o.total, bank: s.bank };
}

function nextOrderNo_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return 1;
  let max = 0;
  sh.getRange(2, OC.no, last - 1, 1).getValues().forEach(function (r) {
    const n = Number(r[0]);
    if (n > max) max = n;
  });
  return max + 1;
}

function findRowByNo_(sh, no) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const col = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < col.length; i++) {
    if (Number(col[i][0]) === Number(no)) return i + 2;
  }
  return 0;
}

function readTrackingMap_() {
  const sh = getSheet_(SHEETS.paid);
  const last = sh.getLastRow();
  const map = {};
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, PC.tracking).getValues().forEach(function (r) {
    const no = Number(r[0]);
    const t = str_(r[PC.tracking - 1]);
    if (no && t) map[no] = t;
  });
  return map;
}


/* =================================================================
 *  7. 작은 도우미 함수들
 * ================================================================= */
function respond_(fn) {
  let out;
  try {
    out = fn();
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    out = fail_('SERVER_ERROR', '서버에서 문제가 생겼어요. ' + (err && err.message ? err.message : String(err)));
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function fail_(code, message) {
  return { ok: false, code: code, message: message };
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_WAIT_MS)) {
    return fail_('BUSY', '주문이 한꺼번에 몰려서 잠시 늦어지고 있어요. 잠시 후 다시 시도해 주세요.');
  }
  try {
    return fn();
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

function runWithOptionalLock_(fn) {
  let lock = null;
  try {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) lock = null;
  } catch (err) {
    lock = null;
  }
  try {
    fn();
  } finally {
    if (lock) {
      SpreadsheetApp.flush();
      lock.releaseLock();
    }
  }
}

function parseBody_(e) {
  const raw = e && e.postData && e.postData.contents;
  if (!raw) return {};
  try {
    const obj = JSON.parse(raw);
    return obj && typeof obj === 'object' ? obj : {};
  } catch (err) {
    return {}; // 폼 형식으로 온 값은 e.parameter 에서 읽어요
  }
}

function param_(e, name) {
  return e && e.parameter && e.parameter[name] !== undefined ? str_(e.parameter[name]) : '';
}

function str_(v) {
  return v === null || v === undefined ? '' : String(v).trim();
}

function digits_(v) {
  return str_(v).replace(/\D/g, '');
}

/** 전화번호 비교용 (시트에서 앞자리 0이 사라진 경우도 같은 번호로 봄) */
function phoneKey_(v) {
  return digits_(v).replace(/^0+/, '');
}

function normName_(v) {
  return str_(v).replace(/\s+/g, '').toLowerCase();
}

function cleanText_(v, max) {
  return str_(v).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
}

function cleanMultiline_(v, max) {
  return str_(v).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g, ' ')
    .replace(/\n{3,}/g, '\n\n').trim().slice(0, max);
}

/** 손님이 적은 글자가 수식(=…)이나 숫자로 바뀌지 않도록 앞에 ' 를 붙여 글자로 저장 */
function safeText_(v) {
  const s = v === null || v === undefined ? '' : String(v);
  if (s === '') return '';
  if (/^[=+\-@']/.test(s) || /^[\d\s.,:\/\-()]+$/.test(s) || /^(true|false)$/i.test(s)) return "'" + s;
  return s;
}

function formatPhone_(d) {
  if (/^02\d{7,8}$/.test(d)) return d.replace(/^(02)(\d{3,4})(\d{4})$/, '$1-$2-$3');
  if (/^0\d{9,10}$/.test(d)) return d.replace(/^(0\d{2})(\d{3,4})(\d{4})$/, '$1-$2-$3');
  return d;
}

function toInt_(v, fallback) {
  if (typeof v === 'number') return isFinite(v) ? Math.round(v) : fallback;
  const m = str_(v).replace(/,/g, '').match(/-?\d+(\.\d+)?/);
  return m ? Math.round(Number(m[0])) : fallback;
}

function isYes_(v) {
  return v === true || /^(예|네|y|yes|o|true|on)$/i.test(str_(v));
}

function isNo_(v) {
  return v === false || /^(아니오|아니요|아니|n|no|x|false|off|중지|숨김)$/i.test(str_(v));
}

/** '2026-12-20 23:59' 같은 글자를 한국 시간으로 읽기 (시간이 없으면 그날 23:59:59) */
function parseDateTime_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  const s = str_(v);
  if (!s) return null;
  const m = s.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})(?:\s*일)?(?:\s+(\d{1,2})\s*[:시]\s*(\d{1,2})?)?/);
  if (!m) return null;
  const hasTime = m[4] !== undefined;
  const h = hasTime ? Number(m[4]) : 23;
  const mi = hasTime ? Number(m[5] || 0) : 59;
  const sec = hasTime ? 0 : 59;
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), h - 9, mi, sec));
}

function fmt_(d, pattern) {
  return Utilities.formatDate(d, TZ, pattern);
}

function newKey_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 20);
}

function escapeRe_(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function listRule_(values) {
  return SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build();
}

function styleHeader_(sh, numCols) {
  sh.getRange(1, 1, 1, numCols).setFontWeight('bold').setBackground('#f3ead8');
  sh.setFrozenRows(1);
}
