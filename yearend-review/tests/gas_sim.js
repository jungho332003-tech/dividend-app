// 아주 작은 Apps Script 흉내: dist/Code.gs를 그대로 불러와 서버 함수를 시험한다
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const chain = new Proxy(function () {}, { get: (t, k) => (k === 'build' ? () => ({}) : () => chain), apply: () => chain });

function a1ToRC(a1) {
  const m = /^([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$/.exec(a1);
  const col = s => s.split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const r1 = m[2] ? +m[2] : 1, c1 = col(m[1]);
  const r2 = m[3] ? (m[4] ? +m[4] : 1000) : r1, c2 = m[3] ? col(m[3]) : c1;
  return [r1, c1, r2 - r1 + 1, c2 - c1 + 1];
}

// 시트 크기를 넘는 범위를 막을지 (예전 코드로 설치하는 업데이트 재현 때만 잠깐 끈다)
let STRICT = true;
// 시트 호출 횟수 (최적화 측정용)
const OPS = { read: 0, write: 0, meta: 0, cache: 0, cacheBytes: 0, props: 0, open: 0, session: 0 };
class Sheet {
  constructor(name, id) { this.name = name; this.id = id; this.d = []; this.prot = []; this.maxRows = 1000; this.maxCols = 26; this.frozen = 0; }
  getName() { return this.name; }
  getSheetId() { return this.id; }
  getLastRow() { OPS.meta++; for (let r = this.d.length; r > 0; r--) if ((this.d[r - 1] || []).some(v => v !== '' && v != null)) return r; return 0; }
  getLastColumn() { OPS.meta++; let m = 0; this.d.forEach(row => { for (let c = row.length; c > 0; c--) if (row[c - 1] !== '' && row[c - 1] != null) { m = Math.max(m, c); break; } }); return m; }
  getMaxRows() { OPS.meta++; return this.maxRows; }
  getMaxColumns() { OPS.meta++; return this.maxCols; }
  insertColumnsAfter(after, n) { this.d.forEach(row => { if (row.length > after) row.splice(after, 0, ...Array(n).fill('')); }); this.maxCols += n; return this; }
  getFrozenRows() { return this.frozen; }
  setFrozenRows(n) { this.frozen = n; return this; }
  insertRowsAfter(after, n) { this.d.splice(after, 0, ...Array.from({ length: n }, () => [])); this.maxRows += n; return this; }
  get(r, c) { return (this.d[r - 1] || [])[c - 1] ?? ''; }
  set(r, c, v) { if (r > this.maxRows) this.maxRows = r; if (c > this.maxCols) this.maxCols = c; /* appendRow는 시트를 늘린다 */ while (this.d.length < r) this.d.push([]); const row = this.d[r - 1]; while (row.length < c) row.push(''); row[c - 1] = v; }
  getRange(a, b, nr, nc) {
    // '1:1'처럼 행 전체: 실제 시트처럼 최대 열 수만큼
    const rows = typeof a === 'string' && /^(\d+):(\d+)$/.exec(a);
    if (rows) [a, b, nr, nc] = [+rows[1], 1, rows[2] - rows[1] + 1, this.maxCols];
    else if (typeof a === 'string') [a, b, nr, nc] = a1ToRC(a);
    nr = nr || 1; nc = nc || 1;
    // 실제 시트처럼: 최대 행·열 수를 넘는 범위는 만들 수 없다 (쓰기 전에 insertRowsAfter 등으로 늘려야 한다)
    if (a < 1 || b < 1) throw new Error('범위 시작이 1보다 작습니다.');
    if (STRICT && (a + nr - 1 > this.maxRows || b + nc - 1 > this.maxCols)) throw new Error(`The coordinates of the range are outside the dimensions of the sheet. (${this.name} ${a},${b} ${nr}x${nc} / ${this.maxRows}x${this.maxCols})`);
    return new Range(this, a, b, nr, nc);
  }
  appendRow(vals) { OPS.write++; const m = OPS.meta; const r = this.getLastRow() + 1; OPS.meta = m; /* 실제 appendRow는 크기 조회 없이 한 번 */ vals.forEach((v, i) => this.set(r, i + 1, v)); }
  // 실제 시트처럼: 고정되지 않은 행을 모두 지울 수는 없다
  deleteRow(r) { this.deleteRows(r, 1); }
  deleteRows(r, n) { if (this.maxRows - n <= this.frozen || this.maxRows - n < 1) throw new Error('고정되지 않은 행을 모두 삭제할 수는 없습니다.'); this.d.splice(r - 1, n); this.maxRows -= n; }
  getProtections() { return this.prot; }
  protect() { const p = { warn: false, eds: [], setDescription() { return p; }, setWarningOnly(w) { p.warn = w; return p; }, isWarningOnly() { return p.warn; }, remove: () => { this.prot = this.prot.filter(x => x !== p); }, addEditor(e) { p.eds.push(e); }, addEditors(l) { p.eds.push(...l); }, removeEditors() { p.eds = []; }, getEditors() { return p.eds.map(e => ({ getEmail: () => e })); }, canDomainEdit() { return false; }, setDomainEdit() {}, setUnprotectedRanges() {} }; this.prot.push(p); return p; }
}
['setColumnWidth', 'setFrozenColumns', 'setRowHeight', 'hideColumns', 'hideSheet'].forEach(k => { Sheet.prototype[k] = function () { return this; }; });
Sheet.prototype.clear = function () { this.d = []; return this; };
Sheet.prototype.deleteColumns = function (c, n) { this.d.forEach(row => row.splice(c - 1, n)); this.maxCols -= n; return this; };
// 다른 스프레드시트로 시트 복사 (값·크기)
Sheet.prototype.copyTo = function (book) { const s = book.insertSheet('사본 ' + this.name); s.d = this.d.map(r => r.slice()); s.maxRows = this.maxRows; s.maxCols = this.maxCols; return s; };
Sheet.prototype.setName = function (n) { this.name = n; return this; };
// getDataRange는 실제 시트에서 크기 조회 없이 한 번에 읽으므로 크기 조회로 세지 않는다
Sheet.prototype.getDataRange = function () { const m = OPS.meta; const r = this.getRange(1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); OPS.meta = m; return r; };

class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  getValues() { OPS.read++; return Array.from({ length: this.nr }, (_, i) => Array.from({ length: this.nc }, (_, j) => this.sh.get(this.r + i, this.c + j))); }
  getValue() { OPS.read++; return this.sh.get(this.r, this.c); }
  setValues(v) { OPS.write++; assert.strictEqual(v.length, this.nr, 'rows mismatch'); v.forEach((row, i) => { assert.strictEqual(row.length, this.nc, 'cols mismatch'); row.forEach((x, j) => this.sh.set(this.r + i, this.c + j, x)); }); return this; }
  setValue(v) { OPS.write++; this.sh.set(this.r, this.c, v); return this; }
  clearContent() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.set(this.r + i, this.c + j, ''); return this; }
  getRow() { return this.r; }
  getColumn() { return this.c; }
  // 범위 안에서 글자 찾기: 찾은 칸들을 돌려준다 (읽기 호출로 세지 않는다 — 실제로도 서버에서 찾아 칸 위치만 준다)
  createTextFinder(text) {
    let whole = false;
    const f = {
      matchEntireCell: on => { whole = on; return f; },
      findAll: () => {
        OPS.meta++;
        const out = [];
        for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) {
          const v = String(this.sh.get(this.r + i, this.c + j));
          if (whole ? v === String(text) : v.indexOf(String(text)) >= 0) out.push(new Range(this.sh, this.r + i, this.c + j, 1, 1));
        }
        return out;
      },
    };
    return f;
  }
  protect() { return this.sh.protect(); }
}
['clearDataValidations', 'setNumberFormat', 'setWrap', 'setBackground', 'setFontWeight', 'setHorizontalAlignment', 'setBorder', 'setNote', 'setDataValidation', 'setFontSize', 'setFontColor', 'merge', 'breakApart', 'clear', 'setVerticalAlignment', 'insertCheckboxes'].forEach(k => { Range.prototype[k] = function () { return this; }; });

function makeBook(name, id) {
  const sheets = [new Sheet('Sheet1', 0)];
  let sid = 1;
  return {
    sheets, getSheets: () => sheets, getId: () => id, getUrl: () => 'https://docs/' + id, getName: () => name,
    getSheetByName: n => sheets.find(s => s.name === n) || null,
    insertSheet: n => { const s = new Sheet(n, sid++); sheets.push(s); return s; },
    deleteSheet: sh => { const i = sheets.indexOf(sh); if (i >= 0) sheets.splice(i, 1); },
    setActiveSheet() {},
  };
}

function makeEnv(opts = {}) {
  const sheets = [];
  let sid = 1;
  const books = {};
  const ss = {
    getSheetByName: n => sheets.find(s => s.name === n) || null,
    getSheets: () => sheets,
    insertSheet: n => { const s = new Sheet(n, sid++); sheets.push(s); return s; },
    getUrl: () => 'https://sheet', getName: () => '연말정산 검토', getId: () => 'SSID',
    setSpreadsheetTimeZone() {}, getOwner: () => ({ getEmail: () => 'owner@x.com' }),
    deleteSheet: sh => { const i = sheets.indexOf(sh); if (i >= 0) sheets.splice(i, 1); },
  };
  const scriptProps = {};
  const cacheStore = {};
  const userProps = {};
  const state = { user: 'owner@x.com', files: {}, fseq: 0, editors: {}, trashed: [] };
  const mkFolder = (name) => {
    const subs = {};
    const f = {
      getName: () => name,
      getFoldersByName: n => { const has = !!subs[n]; return { hasNext: () => has, next: () => subs[n] }; },
      createFolder: n => (subs[n] = mkFolder(n)),
      createFile: blob => { const id = 'F' + (++state.fseq); const file = { getId: () => id, getName: () => blob.name, getUrl: () => 'https://drive/' + id, getMimeType: () => blob.mime, setDescription() {}, setTrashed(t) { if (t) state.trashed.push(id); } }; state.files[id] = file; return file; },
      getOwner: () => ({ getEmail: () => 'owner@x.com' }), getEditors: () => [], getViewers: () => [], addEditor() {}, removeEditor() {}, removeViewer() {},
    };
    return f;
  };
  const root = mkFolder('root');
  const cacheObj = {
    get: k => { OPS.cache++; const v = cacheStore[k] ?? null; if (v) OPS.cacheBytes += v.length; return v; },
    put: (k, v) => { OPS.cache++; OPS.cacheBytes += v.length; assert(Buffer.byteLength(v) <= 100000, 'cache value too big'); cacheStore[k] = v; },
    getAll: ks => { OPS.cache++; const o = Object.fromEntries(ks.filter(k => k in cacheStore).map(k => [k, cacheStore[k]])); Object.values(o).forEach(v => { OPS.cacheBytes += v.length; }); return o; },
    putAll: o => { OPS.cache++; Object.entries(o).forEach(([k, v]) => { OPS.cacheBytes += v.length; assert(Buffer.byteLength(v) <= 100000, 'cache value too big'); cacheStore[k] = v; }); },
    remove: k => { OPS.cache++; delete cacheStore[k]; }, removeAll: ks => { OPS.cache++; ks.forEach(k => delete cacheStore[k]); },
  };
  const lockObj = { waitLock() {}, tryLock() { return true; }, releaseLock() {} };
  const g = {
    console,
    SpreadsheetApp: {
      // standalone: script.google.com에서 따로 만든 프로젝트 (연결된 시트·문서 캐시·문서 잠금이 없다)
      getActive: () => { OPS.open++; return opts.standalone ? null : ss; }, getUi: () => ({ alert() {}, createMenu: () => chain, showModalDialog() {} }),
      newDataValidation: () => chain, ProtectionType: { SHEET: 'S', RANGE: 'R' }, BorderStyle: {}, flush() {},
      create: n => { if (opts.standalone && !scriptProps.SHEET_ID) return ss; const id = 'BOOK' + (Object.keys(books).length + 1); books[id] = makeBook(n, id); return books[id]; },
      openById: id => (id === 'SSID' ? ss : books[id]),
    },
    Session: { getActiveUser: () => ({ getEmail: () => { OPS.session++; return state.user; } }), getEffectiveUser: () => ({ getEmail: () => state.user }) },
    CacheService: { getDocumentCache: () => (opts.standalone ? null : cacheObj), getScriptCache: () => cacheObj },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => scriptProps[k] ?? null, setProperty: (k, v) => { scriptProps[k] = v; } }), getUserProperties: () => ({ getProperty: k => { OPS.props++; return (userProps[state.user] || {})[k] ?? null; }, getProperties: () => { OPS.props++; return Object.assign({}, userProps[state.user] || {}); }, setProperty: (k, v) => { OPS.props++; (userProps[state.user] = userProps[state.user] || {})[k] = v; } }) },
    LockService: { getDocumentLock: () => (opts.standalone ? null : lockObj), getScriptLock: () => lockObj },
    Utilities: {
      formatDate: (d, tz, p) => { const k = new Date(d.getTime() + 9 * 3600e3); const pad = n => String(n).padStart(2, '0'); return p.replace('yyyy', k.getUTCFullYear()).replace('MM', pad(k.getUTCMonth() + 1)).replace('dd', pad(k.getUTCDate())).replace('HH', pad(k.getUTCHours())).replace('mm', pad(k.getUTCMinutes())); },
      getUuid: () => 'u' + Math.random().toString(36).slice(2) + Date.now().toString(36),
      base64Decode: s => Array.from(Buffer.from(s, 'base64')), newBlob: (bytes, mime, name) => ({ bytes, mime, name }),
    },
    DriveApp: { getFolderById: id => { if (id !== 'FOLDER') throw new Error('no folder'); return root; }, getFileById: id => books[id] ? { isTrashed: () => false } : id === 'SSID' ? { getOwner: () => ({ getEmail: () => 'owner@x.com' }), getEditors: () => [], getViewers: () => [], addEditor(e) { state.editors[e] = 1; }, removeEditor() {}, removeViewer() {} } : (state.files[id] || (() => { throw new Error('nf'); })()) },
    ScriptApp: { getService: () => ({ getUrl: () => 'https://webapp' }) },
    HtmlService: {
      // doGet: App 파일 내용의 자리표시(<?!= boot ?>)를 바꿔 끼운 결과에서 첫 화면 데이터를 꺼내 둔다 (state.lastTemplate.boot)
      createHtmlOutputFromFile: () => Object.assign(Object.create(chain), { getContent: () => '\u0001<?!= boot ?>' }),
      createHtmlOutput: html => { if (String(html).charAt(0) === '\u0001') state.lastTemplate = { boot: html.slice(1) }; return chain; }, createTemplateFromFile: () => { const t = { evaluate: () => { state.lastTemplate = t; return chain; } }; return t; } },
  };
  // 코드를 실어 api를 만든다. codePath를 바꿔 실으면 같은 시트·캐시·속성 위에서 다른 버전 코드를 돌릴 수 있다 (업데이트 재현)
  const NAMES = ["COLS", "apiPrevNotes", "statusOf_", "colMap_", "initialize", "apiBootstrap", "apiSavePerson", "apiLockPerson", "apiUnlockPerson", "apiImportPeople", "apiBulkUpdate", "apiAddPerson", "apiDeletePerson", "apiDeletePeople", "apiAddLog", "apiSaveNotice", "apiDeleteNotice", "apiAddNoticeComment", "apiMarkRead", "apiMarkUnread", "apiSaveRule", "apiDeleteRule", "apiUploadFile", "apiDeleteFile", "apiAdminData", "apiSaveMembers", "apiSaveMenuAccess", "apiSaveSettings", "apiApplyPermissions", "apiRevokeAccess", "putCache_", "cached_", "peekCache_", "decodePeople_", "setupProtections", "apiTemplateLink", "apiSaveEvent", "apiDeleteEvent", "apiStartYear", "apiCloseYear", "apiSetYear", "apiPoll", "doGet", "apiPersonHistory", "apiEditLog", "apiDeleteLog", "apiExportStatus", "onEdit", "refreshWebAppData", "apiSaveNoticeTemplates", "warmCaches"];
  let ctxG = null;
  const load = codePath => {
    ctxG = Object.assign({}, g);
    vm.createContext(ctxG);
    const src = fs.readFileSync(codePath || require('path').join(__dirname, '..', 'dist', 'Code.gs'), 'utf8');
    vm.runInContext(src + '\n;this.__api = {' + NAMES.map(n => `${n}: typeof ${n} === 'undefined' ? undefined : ${n}`).join(',') + ', CtxDate: Date };', ctxG);
    return ctxG.__api;
  };
  const raw = load(opts.codePath);
  // 실제 Apps Script는 요청마다 새로 실행된다: 실행 하나 동안만 쓰는 기억(읽어 둔 캐시·사용자 설정)을 요청마다 비운다
  const fresh = ['RAW_', 'VAL_'].map(n => `if (typeof ${n} !== 'undefined') for (const k in ${n}) delete ${n}[k];`).join(' ') + ['UPROPS_', 'VIEW_MEMO_', 'BOOK_', 'MY_EMAIL_'].map(n => ` if (typeof ${n} !== 'undefined') ${n} = null;`).join('');
  const wrap = rawApi => {
    const api = {};
    Object.keys(rawApi).forEach(k => {
      const fn = rawApi[k];
      api[k] = typeof fn === 'function' && /^(api|initialize|doGet|setupProtections|onEdit|refreshWebAppData|warmCaches)/.test(k) ? (...args) => { vm.runInContext(fresh, ctxG); return fn(...args); } : fn;
    });
    return api;
  };
  const api = wrap(raw);
  /** 같은 시트·캐시 위에서 다른 코드로 바꿔 싣기 (예전 버전 → 새 버전 업데이트 재현) */
  const swapCode = codePath => Object.assign(api, wrap(load(codePath)));
  const setStrict = on => { STRICT = on; };
  return { api, ss, state, cacheStore, books, scriptProps, swapCode, setStrict };
}

module.exports = { makeEnv, assert, OPS };
