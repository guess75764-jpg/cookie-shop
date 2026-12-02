'use strict';
/**
 * 구글 Apps Script 환경(SpreadsheetApp 등)을 흉내 내는 테스트용 모의 환경.
 * apps-script/Code.gs 를 그대로 불러와 로컬에서 실행해 볼 수 있게 해요.
 * 실제 구글 시트의 동작 중 이 프로젝트에 중요한 것만 따라 해요:
 *  - 숫자처럼 생긴 글자는 숫자로 바뀜(앞자리 0 사라짐), 날짜처럼 생긴 글자는 날짜로 바뀜
 *  - '로 시작하면 글자 그대로 저장, =로 시작하면 수식으로 저장됨
 *  - 일반 텍스트(@) 서식 칸은 적은 그대로 글자로 저장
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

const CODE_PATH = path.join(__dirname, '..', 'apps-script', 'Code.gs');

const isDate = (v) => Object.prototype.toString.call(v) === '[object Date]';
const isBlank = (v) => v === '' || v === null || v === undefined;

function createGasEnv(options = {}) {
  const errors = [];
  const logs = [];
  const fakeConsole = {
    log: (...a) => logs.push(a.join(' ')),
    info: (...a) => logs.push(a.join(' ')),
    warn: (...a) => logs.push(a.join(' ')),
    error: (...a) => errors.push(a.join(' ')),
  };

  const context = vm.createContext({ console: fakeConsole });
  const CtxDate = vm.runInContext('Date', context);
  const cloneDate = (d) => new CtxDate(d.getTime());

  function parseKstDateTime(s) {
    const m = s.trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
    if (!m) return null;
    return new CtxDate(Date.UTC(+m[1], +m[2] - 1, +m[3], (m[4] ? +m[4] : 0) - 9, m[5] ? +m[5] : 0, m[6] ? +m[6] : 0));
  }

  /** 사람이 칸에 적거나 스크립트가 setValue 했을 때 구글 시트가 값을 바꾸는 방식 흉내 */
  function convertInput(v, fmt) {
    if (isBlank(v)) return '';
    if (isDate(v)) return cloneDate(v);
    if (typeof v === 'number' || typeof v === 'boolean') return v;
    const s = String(v);
    if (s.startsWith("'")) return s.slice(1);
    if (fmt === '@') return s;
    if (s.startsWith('=')) return { formula: s };
    const t = s.trim();
    if (/^[+-]?\d+(\.\d+)?$/.test(t)) return Number(t);
    if (/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) return Number(t.replace(/,/g, ''));
    if (/^(true|false)$/i.test(t)) return t.toLowerCase() === 'true';
    const d = parseKstDateTime(t);
    if (d) return d;
    return s;
  }

  function outputValue(v) {
    if (isBlank(v)) return '';
    if (isDate(v)) return cloneDate(v);
    if (v && typeof v === 'object' && v.formula) return '#FORMULA:' + v.formula;
    return v;
  }

  function compareCells(a, b) {
    const ab = isBlank(a), bb = isBlank(b);
    if (ab && bb) return 0;
    if (ab) return 1;
    if (bb) return -1;
    const an = isDate(a) ? a.getTime() : a;
    const bn = isDate(b) ? b.getTime() : b;
    const aNum = typeof an === 'number', bNum = typeof bn === 'number';
    if (aNum && bNum) return an - bn;
    if (aNum) return -1;
    if (bNum) return 1;
    return String(an).localeCompare(String(bn));
  }

  class MockRange {
    constructor(sheet, row, col, numRows, numCols) {
      if (!(row >= 1 && col >= 1 && numRows >= 1 && numCols >= 1)) {
        throw new Error(`잘못된 범위: row=${row} col=${col} numRows=${numRows} numCols=${numCols}`);
      }
      Object.assign(this, { sheet, row, col, numRows, numCols });
    }
    getSheet() { return this.sheet; }
    getRow() { return this.row; }
    getColumn() { return this.col; }
    getNumRows() { return this.numRows; }
    getNumColumns() { return this.numCols; }
    getLastRow() { return this.row + this.numRows - 1; }
    getLastColumn() { return this.col + this.numCols - 1; }
    _cells(fn) {
      for (let r = 0; r < this.numRows; r++) for (let c = 0; c < this.numCols; c++) fn(this.row + r, this.col + c, r, c);
    }
    getValues() {
      const out = [];
      for (let r = 0; r < this.numRows; r++) {
        const row = [];
        for (let c = 0; c < this.numCols; c++) row.push(outputValue(this.sheet._get(this.row + r, this.col + c)));
        out.push(row);
      }
      return out;
    }
    getValue() { return outputValue(this.sheet._get(this.row, this.col)); }
    setValues(values) {
      if (!Array.isArray(values) || values.length !== this.numRows) {
        throw new Error(`데이터 행 수(${values && values.length})가 범위 행 수(${this.numRows})와 달라요`);
      }
      values.forEach((rowVals, r) => {
        if (!Array.isArray(rowVals) || rowVals.length !== this.numCols) {
          throw new Error(`데이터 열 수(${rowVals && rowVals.length})가 범위 열 수(${this.numCols})와 달라요`);
        }
        rowVals.forEach((v, c) => {
          const rr = this.row + r, cc = this.col + c;
          this.sheet._set(rr, cc, convertInput(v, this.sheet._fmt(rr, cc)));
        });
      });
      return this;
    }
    setValue(v) {
      this._cells((r, c) => this.sheet._set(r, c, convertInput(v, this.sheet._fmt(r, c))));
      return this;
    }
    clearContent() { this._cells((r, c) => this.sheet._set(r, c, '')); return this; }
    setNumberFormat(fmt) { this._cells((r, c) => this.sheet._setFmt(r, c, fmt)); return this; }
    setDataValidation(rule) { this._cells((r, c) => this.sheet._setRule(r, c, rule)); return this; }
    sort(spec) {
      const specs = (Array.isArray(spec) ? spec : [spec]).map((s) =>
        typeof s === 'number' ? { column: s, ascending: true } : { column: s.column, ascending: s.ascending !== false });
      specs.forEach((s) => {
        if (s.column < this.col || s.column > this.getLastColumn()) throw new Error('정렬 열이 범위 밖이에요');
      });
      const rows = [];
      for (let r = 0; r < this.numRows; r++) rows.push(this.sheet._takeRow(this.row + r, this.col, this.numCols));
      rows.sort((a, b) => {
        for (const s of specs) {
          const idx = s.column - this.col;
          const d = compareCells(a.values[idx], b.values[idx]);
          if (d !== 0) {
            if (isBlank(a.values[idx]) || isBlank(b.values[idx])) return d; // 빈칸은 항상 아래로
            return s.ascending ? d : -d;
          }
        }
        return 0;
      });
      rows.forEach((rowData, r) => this.sheet._putRow(this.row + r, this.col, rowData));
      return this;
    }
    // 모양 관련 함수는 테스트에 영향이 없어서 그냥 통과
    setFontWeight() { return this; }
    setBackground() { return this; }
    setFontColor() { return this; }
    setWrap() { return this; }
    setHorizontalAlignment() { return this; }
    setVerticalAlignment() { return this; }
  }

  class MockSheet {
    constructor(ss, name) {
      this.ss = ss;
      this.name = name;
      this.data = [];    // data[r-1][c-1]
      this.fmt = [];     // fmt[r-1][c-1]
      this.rules = [];   // 데이터 확인 규칙
      this.frozenRows = 0;
      this.hidden = new Set();
    }
    getName() { return this.name; }
    setName(n) {
      if (this.ss.getSheetByName(n)) throw new Error(`이미 "${n}" 이름의 시트가 있어요`);
      this.name = n;
      return this;
    }
    getMaxRows() { return Math.max(1000, this.data.length); }
    getMaxColumns() { return 26; }
    getLastRow() {
      for (let r = this.data.length; r >= 1; r--) {
        const row = this.data[r - 1];
        if (row && row.some((v) => !isBlank(v))) return r;
      }
      return 0;
    }
    getLastColumn() {
      let max = 0;
      this.data.forEach((row) => {
        if (!row) return;
        for (let c = row.length; c >= 1; c--) if (!isBlank(row[c - 1])) { max = Math.max(max, c); break; }
      });
      return max;
    }
    getRange(row, col, numRows = 1, numCols = 1) {
      if (typeof row === 'string') throw new Error('모의 환경은 A1 표기를 지원하지 않아요');
      return new MockRange(this, row, col, numRows, numCols);
    }
    getDataRange() {
      return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn()));
    }
    appendRow(values) {
      const r = this.getLastRow() + 1;
      this.getRange(r, 1, 1, values.length).setValues([values]);
      return this;
    }
    deleteRow(r) {
      this.data.splice(r - 1, 1);
      this.fmt.splice(r - 1, 1);
      this.rules.splice(r - 1, 1);
      return this;
    }
    setFrozenRows(n) { this.frozenRows = n; return this; }
    setColumnWidth() { return this; }
    hideColumns(c) { this.hidden.add(c); return this; }
    setTabColor() { return this; }

    _ensure(arr, r, c, fill) {
      while (arr.length < r) arr.push([]);
      const row = arr[r - 1] || (arr[r - 1] = []);
      while (row.length < c) row.push(fill);
      return row;
    }
    _get(r, c) { const row = this.data[r - 1]; return row && row[c - 1] !== undefined ? row[c - 1] : ''; }
    _set(r, c, v) { this._ensure(this.data, r, c, '')[c - 1] = v; }
    _fmt(r, c) { const row = this.fmt[r - 1]; return row ? row[c - 1] || null : null; }
    _setFmt(r, c, f) { this._ensure(this.fmt, r, c, null)[c - 1] = f; }
    _setRule(r, c, rule) { this._ensure(this.rules, r, c, null)[c - 1] = rule; }
    _takeRow(r, c0, n) {
      const values = [], fmts = [];
      for (let i = 0; i < n; i++) { values.push(this._get(r, c0 + i)); fmts.push(this._fmt(r, c0 + i)); }
      return { values, fmts };
    }
    _putRow(r, c0, rowData) {
      rowData.values.forEach((v, i) => this._set(r, c0 + i, v));
      rowData.fmts.forEach((f, i) => this._setFmt(r, c0 + i, f));
    }

    /** 테스트용: 머리글을 키로 하는 객체 배열 */
    rowsAsObjects() {
      const last = this.getLastRow();
      if (last < 1) return [];
      const width = this.getLastColumn();
      const header = this.getRange(1, 1, 1, width).getValues()[0];
      if (last < 2) return [];
      return this.getRange(2, 1, last - 1, width).getValues().map((r) => {
        const o = {};
        header.forEach((h, i) => { o[h] = r[i]; });
        return o;
      });
    }
    /** 테스트용: 수식으로 저장된 칸이 있는지 */
    hasFormula() { return this.data.some((row) => row && row.some((v) => v && typeof v === 'object' && v.formula)); }
  }

  class MockSpreadsheet {
    constructor() { this.sheets = []; this.timeZone = 'America/Los_Angeles'; }
    getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }
    getSheets() { return this.sheets.slice(); }
    insertSheet(name) {
      if (this.getSheetByName(name)) throw new Error(`이미 "${name}" 이름의 시트가 있어요`);
      const s = new MockSheet(this, name);
      this.sheets.push(s);
      return s;
    }
    deleteSheet(sheet) {
      if (this.sheets.length <= 1) throw new Error('마지막 시트는 지울 수 없어요');
      this.sheets = this.sheets.filter((s) => s !== sheet);
    }
    setSpreadsheetTimeZone(tz) { this.timeZone = tz; }
    toast(msg, title) { this.toasts = (this.toasts || []).concat([String(title || '') + ' ' + String(msg)]); }
    getSpreadsheetTimeZone() { return this.timeZone; }
  }

  const ss = new MockSpreadsheet();
  if (options.defaultSheet !== false) ss.insertSheet('시트1');

  const ui = {
    alerts: [],
    menus: [],
    promptQueue: [],
    alertAnswer: 'YES',
    Button: { OK: 'OK', CANCEL: 'CANCEL', YES: 'YES', NO: 'NO', CLOSE: 'CLOSE' },
    ButtonSet: { OK: 'OK', OK_CANCEL: 'OK_CANCEL', YES_NO: 'YES_NO', YES_NO_CANCEL: 'YES_NO_CANCEL' },
    alert(...args) {
      this.alerts.push(args.filter((a) => typeof a === 'string' && !(a in this.ButtonSet)).join('\n'));
      return args.length >= 3 ? this.alertAnswer : 'OK';
    },
    prompt() {
      const next = this.promptQueue.shift() || { button: 'CANCEL', text: '' };
      return { getSelectedButton: () => next.button, getResponseText: () => next.text };
    },
    createMenu(name) {
      const menu = {
        name, items: [],
        addItem(label, fn) { this.items.push([label, fn]); return this; },
        addSeparator() { return this; },
        addToUi: () => { ui.menus.push(menu); },
      };
      return menu;
    },
  };

  let locked = false;
  const lock = {
    tryLock() { if (locked) return false; locked = true; return true; },
    waitLock() { if (!lock.tryLock()) throw new Error('잠금을 얻지 못했어요'); },
    releaseLock() { locked = false; },
    hasLock() { return locked; },
  };

  function formatDate(date, tz, pattern) {
    const parts = {};
    new Intl.DateTimeFormat('en-GB', {
      timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
    }).formatToParts(date).forEach((p) => { parts[p.type] = p.value; });
    const map = {
      yyyy: parts.year, yy: parts.year.slice(2), MM: parts.month, M: String(+parts.month),
      dd: parts.day, d: String(+parts.day), HH: parts.hour, H: String(+parts.hour),
      mm: parts.minute, ss: parts.second,
    };
    return pattern.replace(/yyyy|yy|MM|M|dd|d|HH|H|mm|ss/g, (t) => map[t]);
  }

  function ruleBuilder() {
    const rule = {};
    const b = {
      requireValueInList(values) { rule.list = values; return b; },
      requireCheckbox() { rule.checkbox = true; return b; },
      setAllowInvalid(v) { rule.allowInvalid = v; return b; },
      setHelpText() { return b; },
      build() { return rule; },
    };
    return b;
  }

  Object.assign(context, {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getActive: () => ss,
      getUi: () => {
        if (options.uiThrows) throw new Error('Cannot call SpreadsheetApp.getUi() from this context.');
        return ui;
      },
      flush: () => {},
      newDataValidation: ruleBuilder,
    },
    LockService: { getScriptLock: () => lock, getDocumentLock: () => lock },
    ContentService: {
      MimeType: { JSON: 'application/json', TEXT: 'text/plain' },
      createTextOutput(content) {
        return {
          content, mimeType: 'text/plain',
          setMimeType(m) { this.mimeType = m; return this; },
          getContent() { return this.content; },
        };
      },
    },
    Utilities: { formatDate, getUuid: () => crypto.randomUUID() },
    Logger: { log: (...a) => logs.push(a.join(' ')) },
  });

  vm.runInContext(fs.readFileSync(CODE_PATH, 'utf8'), context, { filename: 'Code.gs' });

  const env = {
    context, ss, ui, errors, logs,
    isLocked: () => locked,
    sheet: (name) => ss.getSheetByName(name),
    call: (fn, ...args) => context[fn](...args),

    /** 실제 웹 요청처럼 doGet / doPost 를 부르고 JSON 결과를 돌려줌 */
    get(params = {}) {
      return JSON.parse(context.doGet({ parameter: { ...params } }).getContent());
    },
    post(body, params = {}) {
      const contents = typeof body === 'string' ? body : JSON.stringify(body);
      return JSON.parse(context.doPost({
        parameter: { ...params },
        postData: { contents, type: 'text/plain' },
      }).getContent());
    },

    setSetting(key, value) {
      const sh = ss.getSheetByName('설정');
      const last = sh.getLastRow();
      for (let r = 2; r <= last; r++) {
        if (sh.getRange(r, 1).getValue() === key) { sh.getRange(r, 2).setValue(value); return; }
      }
      throw new Error('설정 항목이 없어요: ' + key);
    },
    getSetting(key) {
      const sh = ss.getSheetByName('설정');
      const last = sh.getLastRow();
      for (let r = 2; r <= last; r++) if (sh.getRange(r, 1).getValue() === key) return sh.getRange(r, 2).getValue();
      return undefined;
    },
    depositKey() { return String(env.getSetting('입금확인키')); },

    /** 사장님이 시트 칸을 직접 고친 것처럼: 값을 바꾸고 onEdit 실행 */
    userEdit(sheetName, row, col, value) {
      const sh = ss.getSheetByName(sheetName);
      const range = sh.getRange(row, col);
      const oldValue = range.getValue();
      range.setValue(value);
      context.onEdit({ range, value, oldValue, source: ss });
    },
    /** 여러 칸을 한 번에 붙여넣은 것처럼 */
    userPaste(sheetName, row, col, values) {
      const sh = ss.getSheetByName(sheetName);
      const range = sh.getRange(row, col, values.length, values[0].length);
      range.setValues(values);
      context.onEdit({ range, source: ss });
    },
    findOrderRow(no) {
      const sh = ss.getSheetByName('주문접수');
      const last = sh.getLastRow();
      for (let r = 2; r <= last; r++) if (Number(sh.getRange(r, 1).getValue()) === Number(no)) return r;
      return 0;
    },
  };
  return env;
}

module.exports = { createGasEnv };
