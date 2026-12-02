'use strict';
/**
 * 인수인계 가이드 PDF 만들기: docs/handover.html → docs/handover-guide.pdf
 * 실행: node dev/make-handover-pdf.js
 * (한글 글꼴은 구글 웹폰트에서 받아요 — 인터넷 연결 필요)
 */
const path = require('path');
const { chromium } = require('playwright');

(async () => {
  const src = path.join(__dirname, '..', 'docs', 'handover.html');
  const out = process.argv[2] || path.join(__dirname, '..', 'docs', 'handover-guide.pdf');
  const browser = await chromium.launch();
  const page = await browser.newPage();
  await page.goto('file://' + src, { waitUntil: 'networkidle' });
  await page.evaluate(async () => {
    await document.fonts.ready;
    await Promise.all(Array.from(document.images).map((img) => (img.complete ? null : new Promise((r) => { img.onload = img.onerror = r; }))));
  });
  const missing = await page.evaluate(() => ['Noto Sans KR', 'Nanum Gothic Coding']
    .filter((f) => !document.fonts.check(`12px "${f}"`, '가')));
  if (missing.length) throw new Error('글꼴을 불러오지 못했어요: ' + missing.join(', '));
  await page.pdf({
    path: out,
    format: 'A4',
    printBackground: true,
    preferCSSPageSize: true,
    displayHeaderFooter: true,
    headerTemplate: '<div></div>',
    footerTemplate: '<div style="width:100%;font-size:8px;color:#8a7b6b;text-align:center;font-family:Arial,sans-serif;">'
      + '<span class="pageNumber"></span> / <span class="totalPages"></span></div>',
  });
  await browser.close();
  console.log('PDF 저장:', out);
})().catch((e) => { console.error(e); process.exit(1); });
