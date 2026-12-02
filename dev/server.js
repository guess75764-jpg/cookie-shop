'use strict';
/**
 * 로컬 미리보기·테스트용 서버 (실제 운영에는 필요 없어요)
 *  - 사이트:   http://127.0.0.1:8787   (site 폴더)
 *  - 가짜 구글 서버: http://127.0.0.1:8788/exec  (apps-script/Code.gs 를 모의 환경에서 실행)
 * 실제 구글 Apps Script 처럼 응답을 한 번 다른 주소로 넘겨주고(302), 사전 확인 요청(OPTIONS)은 거절해요.
 * 실행: node dev/server.js
 */
const http = require('http');
const fs = require('fs');
const path = require('path');
const { URL } = require('url');
const { createGasEnv } = require('./gas-mock');

const SITE_DIR = path.join(__dirname, '..', 'site');
const TYPES = { '.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.svg': 'image/svg+xml', '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.webp': 'image/webp' };

function start({ sitePort = 8787, apiPort = 8788, host = '127.0.0.1', log = false } = {}) {
  const env = createGasEnv();
  env.call('setup');
  env.setSetting('계좌번호', '3333-12-3456789');
  env.setSetting('예금주', '김사장');

  const echoes = new Map();
  let echoSeq = 0;
  const preflights = [];
  const apiBase = `http://${host}:${apiPort}`;

  const api = http.createServer((req, res) => {
    const url = new URL(req.url, apiBase);
    const cors = { 'Access-Control-Allow-Origin': '*' };
    if (log) console.log('[api]', req.method, url.pathname + url.search);
    if (req.method === 'OPTIONS') {
      preflights.push(url.pathname);
      res.writeHead(405, { 'Content-Type': 'text/plain' }); // 구글도 사전 확인 요청을 받지 않아요
      res.end('preflight not supported');
      return;
    }
    if (url.pathname === '/echo') {
      const body = echoes.get(url.searchParams.get('id'));
      echoes.delete(url.searchParams.get('id'));
      res.writeHead(body ? 200 : 404, { ...cors, 'Content-Type': 'application/json; charset=utf-8' });
      res.end(body || '{}');
      return;
    }
    if (url.pathname !== '/exec') { res.writeHead(404); res.end(); return; }
    const parameter = Object.fromEntries(url.searchParams.entries());
    const finish = (output) => {
      const id = String(++echoSeq);
      echoes.set(id, output.getContent());
      res.writeHead(302, { ...cors, Location: `${apiBase}/echo?id=${id}` });
      res.end();
    };
    if (req.method === 'GET') {
      finish(env.context.doGet({ parameter }));
      return;
    }
    if (req.method === 'POST') {
      let raw = '';
      req.setEncoding('utf8');
      req.on('data', (c) => { raw += c; });
      req.on('end', () => {
        const type = req.headers['content-type'] || '';
        if (type.includes('application/x-www-form-urlencoded')) {
          Object.assign(parameter, Object.fromEntries(new URLSearchParams(raw).entries()));
        }
        finish(env.context.doPost({ parameter, postData: { contents: raw, type } }));
      });
      return;
    }
    res.writeHead(405); res.end();
  });

  const site = http.createServer((req, res) => {
    const url = new URL(req.url, `http://${host}:${sitePort}`);
    let rel = decodeURIComponent(url.pathname);
    if (rel.endsWith('/')) rel += 'index.html';
    if (rel === '/config.js') {
      // 진짜 config.js 를 읽되 서버 주소만 로컬 가짜 서버로 바꿔서 보내요
      const text = fs.readFileSync(path.join(SITE_DIR, 'config.js'), 'utf8')
        .replace(/SCRIPT_URL:\s*'[^']*'/, `SCRIPT_URL: '${apiBase}/exec'`);
      res.writeHead(200, { 'Content-Type': TYPES['.js'], 'Cache-Control': 'no-store' });
      res.end(text);
      return;
    }
    const file = path.normalize(path.join(SITE_DIR, rel));
    if (!file.startsWith(SITE_DIR) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
      res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
      res.end('없는 파일');
      return;
    }
    res.writeHead(200, { 'Content-Type': TYPES[path.extname(file)] || 'application/octet-stream', 'Cache-Control': 'no-store' });
    fs.createReadStream(file).pipe(res);
  });

  return new Promise((resolve) => {
    api.listen(apiPort, host, () => site.listen(sitePort, host, () => resolve({
      env,
      preflights,
      siteUrl: `http://${host}:${sitePort}/`,
      apiUrl: `${apiBase}/exec`,
      close: () => Promise.all([new Promise((r) => api.close(r)), new Promise((r) => site.close(r))]),
    })));
  });
}

module.exports = { start };

if (require.main === module) {
  start({ log: true }).then((s) => {
    console.log('사이트:', s.siteUrl);
    console.log('가짜 구글 서버:', s.apiUrl);
    console.log('입금확인키:', s.env.depositKey());
  });
}
