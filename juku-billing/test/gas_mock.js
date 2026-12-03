// Google Apps Script（SpreadsheetApp など）の最小限の模擬。Code.gs をそのまま Node.js で動かして検証するためのもの。
'use strict';
const fs = require('fs');
const vm = require('vm');
const path = require('path');

// 書式設定など、値に関係しないメソッドは何もしない（自分自身を返す）
function chain(target) {
  return new Proxy(target, {
    get(t, p) {
      if (p in t) return t[p];
      if (p === 'then') return undefined;
      return () => chain(t);
    },
  });
}

class MockRange {
  constructor(sheet, r, c, nr, nc) { Object.assign(this, { sheet, r, c, nr, nc }); return chain(this); }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = [];
      for (let j = 0; j < this.nc; j++) row.push(this.sheet.get(this.r + i, this.c + j));
      out.push(row);
    }
    return out;
  }
  getValue() { return this.sheet.get(this.r, this.c); }
  setValues(v) {
    if (v.length !== this.nr || v.some((r) => r.length !== this.nc)) throw new Error(`setValues: サイズ不一致 ${v.length}x${v[0] && v[0].length} → ${this.nr}x${this.nc}`);
    v.forEach((row, i) => row.forEach((x, j) => this.sheet.set(this.r + i, this.c + j, x)));
    return this;
  }
  setValue(x) { this.sheet.set(this.r, this.c, x); return this; }
  setFormula(f) { this.sheet.formulas.push(f); this.sheet.set(this.r, this.c, '選択用'); return this; }
  clearContent() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sheet.set(this.r + i, this.c + j, ''); return this; }
  setDataValidation(rule) { this.sheet.validations.push({ c: this.c, rule }); return this; }
  setBackgrounds(bg) { this.sheet.backgrounds.push({ r: this.r, bg }); return this; }
  getSheet() { return this.sheet; }
}

class MockSheet {
  constructor(name, data) { this.name = name; this.data = (data || []).map((r) => r.slice()); this.formulas = []; this.validations = []; this.backgrounds = []; return chain(this); }
  getName() { return this.name; }
  get(r, c) { const row = this.data[r - 1]; const v = row ? row[c - 1] : undefined; return v === undefined || v === null ? '' : v; }
  set(r, c, v) { while (this.data.length < r) this.data.push([]); const row = this.data[r - 1]; while (row.length < c) row.push(''); row[c - 1] = v; }
  getLastRow() {
    for (let i = this.data.length - 1; i >= 0; i--) if (this.data[i].some((v) => v !== '' && v !== null && v !== undefined)) return i + 1;
    return 0;
  }
  getLastColumn() {
    let m = 0;
    this.data.forEach((r) => { for (let j = r.length - 1; j >= 0; j--) if (r[j] !== '' && r[j] !== null && r[j] !== undefined) { m = Math.max(m, j + 1); break; } });
    return m;
  }
  getMaxRows() { return Math.max(this.getLastRow(), 1) + 100; }
  getDataRange() { return new MockRange(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  getRange(r, c, nr, nc) { return new MockRange(this, r, c, nr || 1, nc || 1); }
  clearContents() { this.data = []; return this; }
  appendRow(row) { this.data[this.getLastRow()] = row.slice(); return this; }
  getProtections() { return []; }
  protect() { return chain({}); }
  activate() { MockSheet.active = this.name; return this; }
  // 表として読む（テスト用）
  table() {
    const v = this.data.filter((r) => r.some((x) => x !== '' && x !== undefined));
    const h = v[0] || [];
    return v.slice(1).map((r) => Object.fromEntries(h.map((k, i) => [k, r[i] === undefined ? '' : r[i]])));
  }
}

function reviveDates(rows) {
  return rows.map((r) => r.map((v) => (v && typeof v === 'object' && v.$date ? new Date(v.$date) : v)));
}

function createEnv(sheetsJson, opts = {}) {
  const sheets = {};
  const order = [];
  Object.entries(sheetsJson).forEach(([name, rows]) => { sheets[name] = new MockSheet(name, reviveDates(rows)); order.push(name); });
  const alerts = [];
  const files = [];
  const confirmAnswer = opts.confirm === undefined ? true : opts.confirm;
  const ss = chain({
    getSheetByName: (n) => sheets[n] || null,
    insertSheet: (n) => { sheets[n] = new MockSheet(n, []); order.push(n); return sheets[n]; },
    getSheets: () => order.map((n) => sheets[n]),
    getSpreadsheetTimeZone: () => 'Asia/Tokyo',
  });
  const ui = {
    prompt: () => ({ getSelectedButton: () => 'OK', getResponseText: () => opts.promptText || '' }),
    alert: (msg, buttons) => { alerts.push(msg); return buttons ? (confirmAnswer ? 'YES' : 'NO') : 'OK'; },
    ButtonSet: { YES_NO: 'YES_NO', OK_CANCEL: 'OK_CANCEL' },
    Button: { YES: 'YES', NO: 'NO', OK: 'OK' },
    createMenu: () => chain({}),
  };
  const fmt = (d, tz, f) => {
    const p = (n) => String(n).padStart(2, '0');
    return f.replace('yyyy', d.getFullYear()).replace('MM', p(d.getMonth() + 1)).replace('dd', p(d.getDate()))
      .replace('HH', p(d.getHours())).replace('mm', p(d.getMinutes()));
  };
  const mkFolder = (name, path) => {
    const f = { name, path, children: [], editors: [],
      createFile: (b) => { files.push(b); return { getUrl: () => 'https://drive.google.com/mock/' + b.name }; },
      getFoldersByName: (n) => { const m = f.children.filter((c) => c.name === n); let i = 0; return { hasNext: () => i < m.length, next: () => m[i++] }; },
      createFolder: (n) => { const c = mkFolder(n, path + '/' + n); f.children.push(c); return c; },
      addEditor: (e) => { f.editors.push(e); return f; },
      getUrl: () => 'https://drive.google.com/drive/folders/mock' + path };
    return f;
  };
  const root = mkFolder('マイドライブ', '');
  const blob = (name) => ({ name, data: '', charset: '', setDataFromString(s, cs) { this.data = s; this.charset = cs; return this; } });
  const context = {
    console,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => ui,
      newDataValidation: () => chain({ build: () => ({}) }),
      ProtectionType: { SHEET: 'SHEET' },
    },
    Utilities: { formatDate: fmt, newBlob: (d, type, name) => blob(name) },
    DriveApp: {
      getRootFolder: () => root,
      getFolderById: () => root,
    },
    LockService: { getDocumentLock: () => ({ tryLock: () => true, waitLock: () => true, releaseLock: () => {} }) },
    Session: { getActiveUser: () => ({ getEmail: () => 'tester' }) },
    PropertiesService: { getDocumentProperties: () => ({ getProperty: () => null, setProperty: () => {} }) },
  };
  vm.createContext(context);
  const code = fs.readFileSync(path.join(__dirname, '..', 'gas', 'Code.gs'), 'utf8');
  vm.runInContext(code, context, { filename: 'Code.gs' });
  return { context, sheets, alerts, files, ss, root };
}

module.exports = { createEnv, MockSheet };
