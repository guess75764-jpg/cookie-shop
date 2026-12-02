/* =================================================================
   🍪 기념일 쿠키 주문 사이트
   흐름: ① 쿠키 고르기 → ② 총 금액 확인 → ③ 주문서 작성 → ④ 입금 안내
   + 배송 조회(이름·전화번호)
   서버: 구글 Apps Script (apps-script/Code.gs)
   ================================================================= */
(function () {
  'use strict';

  const CFG = window.SHOP_CONFIG || {};
  const API = String(CFG.SCRIPT_URL || '').trim();
  const MAX_QTY = 99;
  const DEFAULT_IMAGE = 'images/cookie.svg';
  const POSTCODE_URLS = [
    'https://t1.kakaocdn.net/mapjsapi/bundle/postcode/prod/postcode.v2.js',
    'https://t1.daumcdn.net/mapjsapi/bundle/postcode/prod/postcode.v2.js',
  ];

  const state = {
    shop: null,        // 서버에서 받은 가게 정보 (쿠키 목록, 배송비, 계좌 등)
    cart: new Map(),   // 상품코드 → 수량
    step: 'pick',      // pick | checkout | done
    rid: null,         // 주문서 고유번호 (같은 주문이 두 번 들어가지 않게)
    lastOrder: null,
    lastForm: null,
    submitting: false,
  };
  const cards = new Map(); // 상품코드 → 카드 화면 요소

  /* ---------------- 작은 도우미 ---------------- */
  const $ = (sel, root) => (root || document).querySelector(sel);
  const won = (n) => Number(n || 0).toLocaleString('ko-KR') + '원';
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  function el(tag, attrs, ...children) {
    const node = document.createElement(tag);
    if (attrs) {
      for (const [k, v] of Object.entries(attrs)) {
        if (v === null || v === undefined || v === false) continue;
        if (k === 'class') node.className = v;
        else if (k === 'text') node.textContent = v;
        else if (k.startsWith('on') && typeof v === 'function') node.addEventListener(k.slice(2), v);
        else node.setAttribute(k, v === true ? '' : String(v));
      }
    }
    for (const c of children.flat()) {
      if (c === null || c === undefined || c === false) continue;
      node.append(c instanceof Node ? c : document.createTextNode(String(c)));
    }
    return node;
  }

  function newRid() {
    if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
    return Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 12);
  }

  function formatPhone(v) {
    const d = String(v).replace(/\D/g, '').slice(0, 11);
    if (d.startsWith('02')) {
      if (d.length <= 2) return d;
      if (d.length <= 5) return d.slice(0, 2) + '-' + d.slice(2);
      if (d.length <= 9) return d.slice(0, 2) + '-' + d.slice(2, 5) + '-' + d.slice(5);
      return d.slice(0, 2) + '-' + d.slice(2, 6) + '-' + d.slice(6, 10);
    }
    if (d.length <= 3) return d;
    if (d.length <= 6) return d.slice(0, 3) + '-' + d.slice(3);
    if (d.length <= 10) return d.slice(0, 3) + '-' + d.slice(3, 6) + '-' + d.slice(6);
    return d.slice(0, 3) + '-' + d.slice(3, 7) + '-' + d.slice(7);
  }

  function imageSrc(v) {
    const s = String(v || '').trim();
    if (!s) return DEFAULT_IMAGE;
    if (/^https?:\/\//i.test(s) || s.includes('/')) return s;
    return 'images/' + encodeURIComponent(s);
  }

  let toastTimer;
  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg;
    t.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => t.classList.remove('show'), 2400);
  }

  async function copyText(text, doneMessage) {
    try {
      await navigator.clipboard.writeText(text);
    } catch (err) {
      const ta = el('textarea', { readonly: true, style: 'position:fixed;opacity:0' });
      ta.value = text;
      document.body.append(ta);
      ta.select();
      try { document.execCommand('copy'); } catch (e) { /* 복사 실패 시 그냥 둠 */ }
      ta.remove();
    }
    toast(doneMessage || '복사했어요');
  }

  function scrollToMain() {
    const top = $('#main').getBoundingClientRect().top + window.scrollY - 64;
    const smooth = !window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    window.scrollTo({ top: Math.max(0, top), behavior: smooth ? 'smooth' : 'auto' });
  }

  /* ---------------- 서버와 주고받기 ---------------- */
  function isConfigured() {
    return /^https?:\/\//.test(API) && !API.includes('여기에');
  }

  async function call(url, options, opts) {
    const retries = (opts && opts.retries) || 0;
    const timeout = (opts && opts.timeout) || 20000;
    let lastErr;
    for (let attempt = 0; attempt <= retries; attempt++) {
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), timeout);
      try {
        const res = await fetch(url, Object.assign({}, options, { redirect: 'follow', signal: ctrl.signal }));
        if (!res.ok) throw new Error('HTTP ' + res.status);
        return await res.json();
      } catch (err) {
        lastErr = err;
        if (attempt < retries) await sleep(1000 * (attempt + 1));
      } finally {
        clearTimeout(timer);
      }
    }
    throw lastErr;
  }

  function apiGet(params, opts) {
    const qs = new URLSearchParams(Object.assign({}, params, { t: Date.now() }));
    return call(API + (API.includes('?') ? '&' : '?') + qs, { method: 'GET' }, opts);
  }

  // ⚠️ Content-Type 을 직접 넣지 마세요. 구글 Apps Script 는 브라우저의 사전 확인 요청(OPTIONS)을 받지 못해요.
  function apiPost(body, opts) {
    return call(API, { method: 'POST', body: JSON.stringify(body) }, opts);
  }

  /* ---------------- 안내 띠 ---------------- */
  function showBanner(kind, message, action) {
    const box = $('#banner');
    box.replaceChildren();
    if (!message) return;
    box.append(el('div', { class: 'banner ' + kind },
      el('p', null, message),
      action ? el('button', { type: 'button', class: 'btn btn-small btn-soft', onclick: action.onClick }, action.label) : null));
  }

  /* ---------------- 처음 화면 채우기 ---------------- */
  function applyConfig() {
    document.documentElement.dataset.theme = CFG.theme || 'christmas';
    const themeColor = getComputedStyle(document.documentElement).getPropertyValue('--hero-from').trim();
    const meta = document.querySelector('meta[name="theme-color"]');
    if (meta && themeColor) meta.setAttribute('content', themeColor);
    document.querySelectorAll('[data-text]').forEach((n) => {
      const v = CFG[n.dataset.text];
      if (v) n.textContent = v;
    });
    if (CFG.seasonTitle) document.title = CFG.seasonTitle + (CFG.shopName ? ' | ' + CFG.shopName : '');
    renderNotices();

    const p = CFG.privacy || {};
    $('#privacy-detail').replaceChildren(
      el('p', null, '수집 항목: ' + (p.items || '이름, 전화번호, 주소')),
      el('p', null, '이용 목적: ' + (p.purpose || '주문 확인 및 배송')),
      el('p', null, '보유 기간: ' + (p.retention || '배송 완료 후 파기')),
      el('p', null, '동의하지 않을 수 있지만, 동의하지 않으면 주문할 수 없어요.'));

    const b = CFG.business || {};
    const info = [
      b.name && '상호 ' + b.name, b.owner && '대표 ' + b.owner, b.regNo && '사업자등록번호 ' + b.regNo,
      b.mailOrderNo && '통신판매업신고 ' + b.mailOrderNo, b.address && '주소 ' + b.address, b.phone && '연락처 ' + b.phone,
    ].filter(Boolean).join(' · ');
    $('#footer').replaceChildren(
      info ? el('p', null, info) : null,
      el('p', { class: 'copy' }, '© ' + new Date().getFullYear() + ' ' + (b.name || CFG.shopName || '')));
  }

  function renderNotices() {
    const list = $('#notice-list');
    list.replaceChildren();
    if (state.shop && state.shop.open && state.shop.deadline) {
      list.append(el('li', { class: 'deadline' }, '⏰ ' + state.shop.deadline + '에 주문이 마감돼요.'));
    }
    (CFG.notices || []).forEach((t) => list.append(el('li', null, t)));
  }

  function renderSkeleton() {
    const box = $('#products');
    box.replaceChildren();
    for (let i = 0; i < 4; i++) {
      box.append(el('div', { class: 'card skeleton', 'aria-hidden': 'true' },
        el('div', { class: 'card-img' }),
        el('div', { class: 'card-body' }, el('div', { class: 'sk-line' }), el('div', { class: 'sk-line', style: 'width:60%' }))));
    }
  }

  async function loadShop(quiet) {
    if (!quiet) renderSkeleton();
    try {
      const res = await apiGet({ action: 'shop' }, { retries: 2 });
      if (!res || !res.ok) throw new Error((res && res.message) || '불러오기 실패');
      state.shop = res;
      clampCart();
      renderShop();
      return true;
    } catch (err) {
      if (!quiet) {
        $('#products').replaceChildren(el('p', { class: 'empty' }, '쿠키 목록을 불러오지 못했어요.'));
        showBanner('error', '인터넷 연결이 불안정하거나 잠시 문제가 생겼어요. ' + (err && err.message && err.message.length < 80 ? '(' + err.message + ')' : ''),
          { label: '다시 시도', onClick: () => { showBanner(); loadShop(); } });
      }
      return false;
    }
  }

  function renderShop() {
    const shop = state.shop;
    if (!shop.open) {
      showBanner('closed', CFG.closedMessage || '지금은 주문을 받지 않아요.');
    } else {
      showBanner();
    }
    renderNotices();
    renderProducts();
    renderBankBox();
    if (state.step === 'checkout') renderSummary();
    updateCart();
  }

  /* ---------------- ① 쿠키 고르기 ---------------- */
  function maxQty(p) {
    return p.remaining === null || p.remaining === undefined ? MAX_QTY : Math.min(MAX_QTY, p.remaining);
  }

  function renderProducts() {
    const box = $('#products');
    box.replaceChildren();
    cards.clear();
    const list = state.shop.products || [];
    if (!list.length) {
      box.append(el('p', { class: 'empty' }, '지금 준비된 쿠키가 없어요.'));
      return;
    }
    list.forEach((p) => box.append(productCard(p)));
  }

  function productCard(p) {
    const soldOut = p.remaining === 0;
    const img = el('img', { src: imageSrc(p.image), alt: p.name, loading: 'lazy', decoding: 'async' });
    img.addEventListener('error', () => {
      if (img.dataset.fallback) return;
      img.dataset.fallback = '1';
      img.src = DEFAULT_IMAGE;
    });
    let badge = null;
    if (soldOut) badge = el('span', { class: 'badge sold' }, '품절');
    else if (p.remaining !== null && p.remaining !== undefined && p.remaining <= 10) {
      badge = el('span', { class: 'badge few' }, p.remaining + '개 남음');
    }

    const minus = el('button', { type: 'button', class: 'qty-btn', 'aria-label': p.name + ' 하나 빼기', onclick: () => changeQty(p, -1) }, '−');
    const plus = el('button', { type: 'button', class: 'qty-btn', 'aria-label': p.name + ' 하나 더하기', onclick: () => changeQty(p, 1) }, '+');
    const qty = el('span', { class: 'qty', 'aria-label': p.name + ' 수량' }, '0');

    const card = el('article', { class: 'card' + (soldOut ? ' is-soldout' : ''), 'data-code': p.code },
      el('div', { class: 'card-img' }, img, badge),
      el('div', { class: 'card-body' },
        el('h3', { class: 'card-name' }, p.name),
        p.desc ? el('p', { class: 'card-desc' }, p.desc) : null,
        el('p', { class: 'card-price' }, won(p.price)),
        el('div', { class: 'card-foot' }, el('div', { class: 'stepper' }, minus, qty, plus))));
    cards.set(p.code, { card, minus, plus, qty, p });
    updateCard(p.code);
    return card;
  }

  function updateCard(code) {
    const c = cards.get(code);
    if (!c) return;
    const n = state.cart.get(code) || 0;
    const open = state.shop && state.shop.open;
    c.qty.textContent = String(n);
    c.minus.disabled = !open || n <= 0;
    c.plus.disabled = !open || n >= maxQty(c.p);
    c.card.classList.toggle('is-picked', n > 0);
  }

  function changeQty(p, delta) {
    if (!state.shop || !state.shop.open) return;
    const now = state.cart.get(p.code) || 0;
    const next = Math.max(0, Math.min(maxQty(p), now + delta));
    if (next === now) {
      if (delta > 0) toast(p.remaining !== null && p.remaining !== undefined ? '남은 수량은 ' + p.remaining + '개예요' : '한 번에 ' + MAX_QTY + '개까지 주문할 수 있어요');
      return;
    }
    if (next) state.cart.set(p.code, next);
    else state.cart.delete(p.code);
    state.rid = null; // 장바구니가 바뀌면 새 주문서
    updateCard(p.code);
    updateCart();
  }

  /** 서버에서 새로 받은 남은 수량에 맞게 장바구니를 줄여요 */
  function clampCart() {
    if (!state.shop) return;
    const byCode = new Map((state.shop.products || []).map((p) => [p.code, p]));
    for (const [code, n] of Array.from(state.cart.entries())) {
      const p = byCode.get(code);
      const max = p ? maxQty(p) : 0;
      if (n > max) {
        if (max > 0) state.cart.set(code, max);
        else state.cart.delete(code);
        state.rid = null;
      }
    }
  }

  function totals() {
    const lines = [];
    ((state.shop && state.shop.products) || []).forEach((p) => {
      const qty = state.cart.get(p.code);
      if (qty) lines.push({ code: p.code, name: p.name, price: p.price, qty, amount: p.price * qty });
    });
    const count = lines.reduce((s, l) => s + l.qty, 0);
    const subtotal = lines.reduce((s, l) => s + l.amount, 0);
    return { lines, count, subtotal };
  }

  /** 제주도 주소인지 (서버 Code.gs 의 isJeju_ 와 똑같이 맞춰야 해요) */
  function isJeju(address) {
    const a = String(address || '').trim();
    const zip = a.match(/^\((\d{5})\)/);
    if (zip && Number(zip[1]) >= 63000 && Number(zip[1]) <= 63644) return true;
    const rest = a.replace(/^\(\d{5}\)\s*/, '');
    return /^제주/.test(rest) || /제주특별자치도|제주도|제주시|서귀포/.test(rest);
  }

  /** 주문서 단계의 금액: 상품 금액 + 배송비(주소가 제주도면 제주 배송비, 무료배송 기준 이상이면 0원) */
  function checkoutTotals() {
    const t = totals();
    const shop = state.shop || {};
    const freeOver = Number(shop.freeShippingOver || 0); // 무료배송 기준 (0 이면 없음)
    const hasJejuFee = shop.jejuShippingFee !== undefined && shop.jejuShippingFee !== null;
    const jeju = hasJejuFee && isJeju(readForm().address);
    let shipping = jeju ? Number(shop.jejuShippingFee) : Number(shop.shippingFee || 0);
    if (!t.count || (freeOver > 0 && t.subtotal >= freeOver)) shipping = 0;
    return Object.assign(t, { shipping, freeOver, jeju, total: t.subtotal + shipping });
  }

  /** 100000 → '10만원', 그 밖에는 '12,500원' */
  function shortWon(n) {
    return n % 10000 === 0 ? (n / 10000) + '만원' : won(n);
  }

  function updateCart() {
    const t = totals();
    const show = currentView() === 'order' && state.step === 'pick' && t.count > 0 && !!state.shop && state.shop.open;
    $('#cartbar').hidden = !show;
    document.body.classList.toggle('has-cartbar', show);
    $('#cart-count').textContent = '쿠키 ' + t.count + '개 담음';
    $('#cart-total').textContent = won(t.subtotal); // 고르는 화면에서는 쿠키 금액만 (배송비는 주문서에서)
  }

  /* ---------------- 단계 이동 ---------------- */
  function showStep() {
    $('#step-pick').hidden = state.step !== 'pick';
    $('#step-checkout').hidden = state.step !== 'checkout';
    $('#step-done').hidden = state.step !== 'done';
    const active = { pick: ['pick'], checkout: ['price', 'form'], done: ['pay'] }[state.step];
    const order = ['pick', 'price', 'form', 'pay'];
    const firstActive = order.indexOf(active[0]);
    document.querySelectorAll('.steps li').forEach((li) => {
      const i = order.indexOf(li.dataset.step);
      li.classList.toggle('active', active.includes(li.dataset.step));
      li.classList.toggle('done', i < firstActive);
      if (active.includes(li.dataset.step)) li.setAttribute('aria-current', 'step');
      else li.removeAttribute('aria-current');
    });
    updateCart();
  }

  function goCheckout() {
    if (!totals().count) return;
    if (!state.rid) state.rid = newRid();
    state.step = 'checkout';
    setFormError('');
    renderSummary();
    renderBankBox();
    showStep();
    scrollToMain();
    $('#checkout-title').focus({ preventScroll: true });
  }

  function backToPick() {
    state.step = 'pick';
    showStep();
    scrollToMain();
  }

  /* ---------------- ② 총 금액 확인 ---------------- */
  function renderSummary() {
    const t = checkoutTotals();
    $('#summary').replaceChildren(
      el('ul', { class: 'sum-lines' }, t.lines.map((l) =>
        el('li', null, el('span', null, l.name + ' × ' + l.qty), el('span', null, won(l.amount))))),
      el('div', { class: 'sum-row' }, el('span', null, '상품 금액'), el('span', null, won(t.subtotal))),
      el('div', { class: 'sum-row' },
        el('span', null, t.jeju ? '배송비 (제주도)' : '배송비'),
        el('span', null, t.shipping ? won(t.shipping) : '무료')),
      t.freeOver > 0 ? el('p', { class: 'sum-free' }, '(' + shortWon(t.freeOver) + ' 이상 무료 배송)') : null,
      el('div', { class: 'sum-total' }, el('span', null, '총 결제 금액'), el('strong', { id: 'sum-total' }, won(t.total))));
    $('#submit-btn').textContent = won(t.total) + ' 주문하기';
  }

  function renderBankBox() {
    const box = $('#bank-box');
    const bank = (state.shop && state.shop.bank) || {};
    if (!bank.account) {
      box.replaceChildren(el('p', { class: 'bank-note' }, '입금 계좌는 주문 후 안내해 드려요.'));
      return;
    }
    box.replaceChildren(
      el('div', { class: 'bank-line' },
        el('div', null,
          el('div', { class: 'bank-name' }, bank.name || ''),
          el('div', { class: 'bank-account' }, bank.account),
          el('div', { class: 'bank-holder' }, '예금주 ' + (bank.holder || ''))),
        el('button', { type: 'button', class: 'btn btn-small btn-line', onclick: () => copyText(bank.account, '계좌번호를 복사했어요') }, '계좌번호 복사')),
      el('p', { class: 'bank-note' }, '주문을 마치면 이 계좌로 총 결제 금액을 입금해 주세요.'));
  }

  /* ---------------- ③ 주문서 ---------------- */
  function readForm() {
    const zip = $('#f-zip').value.trim();
    const addr1 = $('#f-addr1').value.trim();
    const addr2 = $('#f-addr2').value.trim();
    return {
      name: $('#f-name').value.trim(),
      phone: $('#f-phone').value.trim(),
      addr1,
      address: [zip ? '(' + zip + ')' : '', addr1, addr2].filter(Boolean).join(' '),
      request: $('#f-request').value.trim(),
      agree: $('#f-agree').checked,
      website: $('#f-website').value,
    };
  }

  function validate(d) {
    const errors = {};
    if (d.name.replace(/\s/g, '').length < 2) errors.name = '입금자 성함을 적어주세요.';
    if (!/^0\d{8,10}$/.test(d.phone.replace(/\D/g, ''))) errors.phone = '전화번호를 정확히 적어주세요. (예: 010-1234-5678)';
    if (d.addr1.length < 2 || d.address.length < 5) errors.addr = '받으실 주소를 적어주세요.';
    if (!d.agree) errors.agree = '개인정보 수집·이용에 동의해야 주문할 수 있어요.';
    return errors;
  }

  const FIELD_INPUT = { name: '#f-name', phone: '#f-phone', addr: '#f-addr1', agree: '#f-agree' };
  function showFieldErrors(errors) {
    Object.keys(FIELD_INPUT).forEach((k) => {
      $('#err-' + k).textContent = errors[k] || '';
      $(FIELD_INPUT[k]).setAttribute('aria-invalid', errors[k] ? 'true' : 'false');
    });
    const first = Object.keys(FIELD_INPUT).find((k) => errors[k]);
    if (first) $(FIELD_INPUT[first]).focus();
  }

  function setFormError(msg) {
    $('#form-error').textContent = msg || '';
  }

  async function submitOrder(e) {
    e.preventDefault();
    if (state.submitting) return;
    setFormError('');
    const d = readForm();
    const errors = validate(d);
    showFieldErrors(errors);
    if (Object.keys(errors).length) return;
    const t = checkoutTotals();
    if (!t.count) { backToPick(); return; }
    if (!state.rid) state.rid = newRid();

    const btn = $('#submit-btn');
    state.submitting = true;
    btn.disabled = true;
    btn.textContent = '주문 접수 중…';
    try {
      const res = await apiPost({
        action: 'order',
        rid: state.rid,
        name: d.name,
        phone: d.phone,
        address: d.address,
        request: d.request,
        agree: d.agree,
        website: d.website,
        items: t.lines.map((l) => ({ code: l.code, qty: l.qty })),
        expectedTotal: t.total,
      }, { retries: 2, timeout: 40000 });

      if (res && res.ok) {
        state.lastOrder = res.order;
        state.lastForm = { name: d.name, phone: d.phone };
        state.cart.clear();
        state.rid = null;
        $('#order-form').reset();
        cards.forEach((c, code) => updateCard(code));
        showDone(res.order);
        loadShop(true); // 남은 수량 새로고침
        return;
      }
      await handleOrderFailure(res || {});
    } catch (err) {
      setFormError('인터넷 연결이 불안정해서 주문을 보내지 못했어요. 잠시 후 다시 눌러주세요. (같은 주문이 두 번 들어가지 않아요)');
    } finally {
      state.submitting = false;
      btn.disabled = false;
      if (state.step === 'checkout') btn.textContent = won(checkoutTotals().total) + ' 주문하기';
    }
  }

  async function handleOrderFailure(res) {
    const msg = res.message || '주문을 접수하지 못했어요. 잠시 후 다시 시도해 주세요.';
    if (['SOLD_OUT', 'UNAVAILABLE', 'PRICE_CHANGED', 'CLOSED'].includes(res.code)) {
      await loadShop(true);
      if (!state.shop.open) {
        state.step = 'pick';
        showStep();
        scrollToMain();
        return;
      }
      if (!totals().count) {
        state.step = 'pick';
        showStep();
        showBanner('error', msg + ' 쿠키를 다시 골라주세요.');
        scrollToMain();
        return;
      }
      renderSummary();
      setFormError(msg + ' 위의 바뀐 금액을 확인한 뒤 다시 주문해 주세요.');
      $('#checkout-title').scrollIntoView({ block: 'start' });
      return;
    }
    setFormError(msg);
  }

  /* ---------------- ④ 주문 완료 · 입금 안내 ---------------- */
  function showDone(order) {
    const bank = order.bank || (state.shop && state.shop.bank) || {};
    const box = $('#done');
    box.replaceChildren(
      el('div', { class: 'done-emoji', 'aria-hidden': 'true' }, CFG.theme === 'valentine' ? '💝' : '🎄'),
      el('h2', null, '주문이 접수됐어요!'),
      el('div', { class: 'order-no' }, '주문번호 ' + order.orderNo + '번'),
      el('div', { class: 'pay-box' },
        el('h3', null, '입금 안내'),
        el('div', { class: 'pay-row' }, el('span', null, '입금하실 금액'), el('strong', { class: 'pay-amount', id: 'done-total' }, won(order.total))),
        el('div', { class: 'pay-row' }, el('span', null, '입금 계좌'),
          el('strong', null, (bank.name || '') + ' ' + (bank.account || ''), el('br'), el('small', null, '예금주 ' + (bank.holder || '')))),
        el('div', { class: 'pay-row' }, el('span', null, '입금자명'), el('strong', null, order.name)),
        el('button', { type: 'button', class: 'btn btn-small btn-line', onclick: () => copyText(bank.account || '', '계좌번호를 복사했어요') }, '계좌번호 복사'),
        el('p', { class: 'pay-warn' }, '입금자명을 꼭 "' + order.name + '"(으)로 해주세요. 이름과 금액이 같아야 입금이 자동으로 확인돼요.'),
        CFG.depositNotice ? el('p', { class: 'bank-note' }, CFG.depositNotice) : null),
      el('p', { class: 'done-items' }, '주문 내역: ' + order.itemsText + ' (배송비 ' + won(order.shippingFee) + ' 포함)'),
      el('div', { class: 'done-actions' },
        el('button', { type: 'button', class: 'btn btn-primary btn-big', onclick: goTrackFromDone }, '주문 상태·배송 조회하기'),
        el('button', { type: 'button', class: 'btn btn-soft', onclick: () => { state.step = 'pick'; showStep(); scrollToMain(); } }, '처음 화면으로')));
    state.step = 'done';
    showStep();
    scrollToMain();
    box.focus({ preventScroll: true });
  }

  function goTrackFromDone() {
    if (state.lastForm) {
      $('#t-name').value = state.lastForm.name;
      $('#t-phone').value = formatPhone(state.lastForm.phone);
    }
    state.step = 'pick';
    showStep();
    location.hash = '#track';
  }

  /* ---------------- 배송 조회 ---------------- */
  async function submitTrack(e) {
    e.preventDefault();
    const name = $('#t-name').value.trim();
    const phone = $('#t-phone').value.trim();
    const errBox = $('#track-error');
    errBox.textContent = '';
    if (name.replace(/\s/g, '').length < 2 || phone.replace(/\D/g, '').length < 9) {
      errBox.textContent = '주문할 때 적은 입금자 성함과 전화번호를 입력해 주세요.';
      return;
    }
    if (!isConfigured()) {
      errBox.textContent = '사이트 설정이 아직 끝나지 않았어요.';
      return;
    }
    const btn = $('#track-btn');
    btn.disabled = true;
    btn.textContent = '조회 중…';
    try {
      const res = await apiPost({ action: 'track', name, phone }, { retries: 1 });
      if (!res || !res.ok) errBox.textContent = (res && res.message) || '조회하지 못했어요.';
      else renderTrack(res);
    } catch (err) {
      errBox.textContent = '인터넷 연결이 불안정해요. 잠시 후 다시 시도해 주세요.';
    } finally {
      btn.disabled = false;
      btn.textContent = '조회하기';
    }
  }

  function renderTrack(res) {
    const box = $('#track-result');
    box.replaceChildren();
    if (!res.orders.length) {
      box.append(el('p', { class: 'empty' }, '일치하는 주문이 없어요. 주문할 때 적은 입금자 성함과 전화번호를 확인해 주세요.'));
      return;
    }
    res.orders.forEach((o) => box.append(trackCard(o, res)));
  }

  /** 운송장번호 아래 택배사 배송조회 사이트 링크 (config.js 의 trackingLink) */
  function trackingLink() {
    const link = CFG.trackingLink || {};
    if (!link.url) return null;
    return el('div', { class: 'track-site' },
      el('p', { class: 'track-help' }, '운송장번호를 복사한 뒤 아래 사이트에서 붙여넣어 조회하세요.'),
      el('a', { class: 'btn btn-small btn-primary', href: link.url, target: '_blank', rel: 'noopener' }, (link.label || '택배사 배송조회') + ' →'));
  }

  function trackCard(o, res) {
    let badge;
    let info;
    if (o.status === '입금대기') {
      badge = el('span', { class: 'status wait' }, '입금 확인 전');
      const b = res.bank || {};
      info = el('div', { class: 'track-info' },
        '아직 입금이 확인되지 않았어요. ', el('b', null, (b.name || '') + ' ' + (b.account || '')),
        ' (예금주 ' + (b.holder || '') + ')로 ', el('b', null, won(o.total)), '을 입금해 주세요.');
    } else if (o.status === '입금확인' && o.trackingNo) {
      badge = el('span', { class: 'status sent' }, '발송 완료');
      info = el('div', { class: 'track-info' },
        el('div', null, (res.carrier || '택배') + ' 운송장번호'),
        el('div', { class: 'track-no' },
          el('strong', null, o.trackingNo),
          el('button', { type: 'button', class: 'btn btn-small btn-line', onclick: () => copyText(o.trackingNo, '운송장번호를 복사했어요') }, '복사')),
        trackingLink());
    } else if (o.status === '입금확인') {
      badge = el('span', { class: 'status paid' }, '발송 준비 중');
      info = el('div', { class: 'track-info' }, '입금이 확인됐어요! 정성껏 준비해서 보내드릴게요. 보내면 여기에 운송장번호가 나와요.');
    } else if (o.status === '취소') {
      badge = el('span', { class: 'status cancel' }, '취소');
      info = el('div', { class: 'track-info' }, '취소된 주문이에요.');
    } else {
      badge = el('span', { class: 'status wait' }, o.status || '확인 중');
      info = null;
    }
    return el('article', { class: 'track-card' },
      el('div', { class: 'track-head' },
        el('span', { class: 'meta' }, '주문번호 ' + o.orderNo + '번 · ' + o.date), badge),
      el('p', { class: 'track-items' }, o.itemsText + ' · ', el('b', null, won(o.total))),
      info);
  }

  /* ---------------- 주소 검색 (카카오 우편번호 서비스) ---------------- */
  let postcodePromise = null;
  function postcodeCtor() {
    return (window.kakao && window.kakao.Postcode) || (window.daum && window.daum.Postcode) || null;
  }
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      const timer = setTimeout(() => { s.remove(); reject(new Error('timeout')); }, 8000);
      s.src = src;
      s.async = true;
      s.onload = () => { clearTimeout(timer); resolve(); };
      s.onerror = () => { clearTimeout(timer); s.remove(); reject(new Error('load failed')); };
      document.head.append(s);
    });
  }
  function loadPostcode() {
    if (postcodeCtor()) return Promise.resolve(postcodeCtor());
    if (!postcodePromise) {
      postcodePromise = POSTCODE_URLS.reduce(
        (p, url) => p.catch(() => loadScript(url).then(() => {
          if (!postcodeCtor()) throw new Error('postcode not ready');
        })),
        Promise.reject(new Error('start')))
        .then(postcodeCtor);
      postcodePromise.catch(() => { postcodePromise = null; });
    }
    return postcodePromise;
  }
  async function openPostcode() {
    const btn = $('#addr-search');
    btn.disabled = true;
    try {
      const Postcode = await loadPostcode();
      const layer = $('#postcode-layer');
      const box = $('#postcode-box');
      box.replaceChildren();
      layer.hidden = false;
      new Postcode({
        oncomplete(data) {
          $('#f-zip').value = data.zonecode || '';
          let addr = data.roadAddress || data.address || '';
          if (data.buildingName && data.apartment === 'Y') addr += ' (' + data.buildingName + ')';
          $('#f-addr1').value = addr;
          layer.hidden = true;
          if (state.step === 'checkout') renderSummary(); // 제주도면 배송비가 바뀌어요
          $('#f-addr2').focus();
        },
        width: '100%',
        height: '100%',
      }).embed(box);
    } catch (err) {
      toast('주소 검색을 열지 못했어요. 주소를 직접 적어주세요.');
      $('#f-addr1').focus();
    } finally {
      btn.disabled = false;
    }
  }

  /* ---------------- 화면 전환 (주문하기 / 배송 조회) ---------------- */
  function currentView() {
    return location.hash === '#track' ? 'track' : 'order';
  }
  function route() {
    const v = currentView();
    $('#view-order').hidden = v !== 'order';
    $('#view-track').hidden = v !== 'track';
    $('#tab-order').setAttribute('aria-current', v === 'order' ? 'page' : 'false');
    $('#tab-track').setAttribute('aria-current', v === 'track' ? 'page' : 'false');
    updateCart();
  }

  /* ---------------- 시작 ---------------- */
  function bindEvents() {
    window.addEventListener('hashchange', () => { route(); scrollToMain(); });
    $('#to-checkout').addEventListener('click', goCheckout);
    $('#back-to-pick').addEventListener('click', backToPick);
    $('#order-form').addEventListener('submit', submitOrder);
    $('#track-form').addEventListener('submit', submitTrack);
    $('#addr-search').addEventListener('click', openPostcode);
    $('#postcode-close').addEventListener('click', () => { $('#postcode-layer').hidden = true; });
    ['#f-phone', '#t-phone'].forEach((sel) => {
      $(sel).addEventListener('input', (e) => { e.target.value = formatPhone(e.target.value); });
    });
    ['#f-zip', '#f-addr1', '#f-addr2'].forEach((sel) => {
      $(sel).addEventListener('input', () => { if (state.step === 'checkout') renderSummary(); }); // 제주도 배송비
    });
    ['#f-name', '#f-phone', '#f-addr1', '#f-agree'].forEach((sel) => {
      $(sel).addEventListener('change', () => {
        const key = Object.keys(FIELD_INPUT).find((k) => FIELD_INPUT[k] === sel);
        $('#err-' + key).textContent = '';
        $(sel).setAttribute('aria-invalid', 'false');
      });
    });
  }

  function init() {
    applyConfig();
    bindEvents();
    route();
    showStep();
    if (!isConfigured()) {
      showBanner('setup', '⚙️ 사이트 설정이 아직 끝나지 않았어요. config.js 의 SCRIPT_URL 에 구글 Apps Script 웹 앱 주소를 넣어주세요.');
      $('#products').replaceChildren(el('p', { class: 'empty' }, '서버 주소를 넣으면 여기에 쿠키 목록이 나와요.'));
      return;
    }
    loadShop();
  }

  init();
})();
