/**
 * 구글 Apps Script 흉내 (테스트용).
 * dist/Code.gs 를 node 에서 실제로 돌려 본다. 서버 함수 한 번 = 실행 한 번 (전역 변수는 매번 새로),
 * 시트·캐시·속성·캘린더·드라이브 내용은 실행 사이에 이어진다. 서비스 호출 횟수를 센다.
 *
 * 사용:
 *   const { createRuntime } = require('./gas_fake');
 *   const rt = createRuntime({ code: fs.readFileSync('dist/Code.gs', 'utf8'), owner: 'admin@x.com' });
 *   const { result, metrics } = rt.exec('apiBootstrap', [], { user: 'a@x.com' });
 */
'use strict';
const trace = (op, k) => { if (process.env.TRACE_CACHE) console.log('    cache', op, JSON.stringify(k), new Error().stack.split('\n')[3].trim().replace(/\(.*\)/, '')); };
const vm = require('vm');
const crypto = require('crypto');

/* ---------- 호출 수 ---------- */
function newMetrics() {
  return { cacheCalls: 0, propCalls: 0, sheetReads: 0, sheetWrites: 0, calReads: 0, calWrites: 0, locks: 0, driveCalls: 0, mails: 0 };
}

/* ---------- 아무 메서드나 받아 주는 객체 (서식 지정 등 결과가 필요 없는 호출) ---------- */
function chain(extra) {
  const target = Object.assign(function () {}, extra || {});
  const p = new Proxy(target, {
    get(t, k) {
      if (k in t) return t[k];
      if (k === 'then') return undefined;
      return () => p;
    },
    apply() { return p; },
  });
  return p;
}

/* ---------- A1 ---------- */
function colNum(letters) { let n = 0; for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function colLetters(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function parseA1(a1, maxRows) {
  const [a, b] = String(a1).split(':');
  const p = x => { const m = /^([A-Z]+)(\d*)$/.exec(x); return { c: colNum(m[1]), r: m[2] ? Number(m[2]) : null }; };
  const s = p(a), e = b ? p(b) : s;
  const r0 = s.r || 1, r1 = e.r || maxRows;
  return { row: r0, col: s.c, nr: r1 - r0 + 1, nc: e.c - s.c + 1 };
}

/* ---------- 스프레드시트 ---------- */
function makeSpreadsheet(state, M) {
  let sheetSeq = 1;
  const ss = {
    sheets: [],
    getSheetByName(name) { return ss.sheets.find(s => s._name === name) || null; },
    getSheets() { return ss.sheets.slice(); },
    insertSheet(name, index) {
      if (ss.getSheetByName(name)) throw new Error('이미 있는 시트: ' + name);
      const sh = makeSheet(name);
      if (typeof index === 'number') ss.sheets.splice(index, 0, sh); else ss.sheets.push(sh);
      return sh;
    },
    deleteSheet(sh) { ss.sheets = ss.sheets.filter(s => s !== sh); },
    getUrl() { return 'https://docs.google.com/spreadsheets/d/SSID/edit'; },
    getId() { return 'SSID'; },
    getName() { return '업무관리'; },
    getProtections() { return []; },
    getOwner() { return { getEmail: () => state.owner }; },
    setSpreadsheetTimeZone() {},
    toast() {},
  };
  function makeSheet(name) {
    const sh = {
      _name: name, _data: [], _fmt: {}, _id: sheetSeq++, _maxRows: 1000,
      getName() { return sh._name; },
      setName(n) { sh._name = n; return sh; },
      getSheetId() { return sh._id; },
      getLastRow() {
        for (let r = sh._data.length - 1; r >= 0; r--) if ((sh._data[r] || []).some(v => v !== '' && v != null)) return r + 1;
        return 0;
      },
      getLastColumn() {
        let c = 0;
        sh._data.forEach(row => (row || []).forEach((v, i) => { if (v !== '' && v != null) c = Math.max(c, i + 1); }));
        return c;
      },
      getMaxRows() { return Math.max(sh._maxRows, sh._data.length); },
      getMaxColumns() { return 26; },
      getRange(a, b, c, d) {
        if (typeof a === 'string') { const x = parseA1(a, sh.getMaxRows()); return makeRange(sh, x.row, x.col, x.nr, x.nc); }
        return makeRange(sh, a, b, c || 1, d || 1);
      },
      getRangeList(list) {
        const ranges = (list || []).map(a1 => sh.getRange(a1));
        return chain({ setFontWeight(w) { ranges.forEach(r => r.setFontWeight(w)); return this; } });
      },
      appendRow(vals) { M.sheetWrites++; sh._data.push(vals.slice()); return sh; },
      deleteRow(r) { M.sheetWrites++; sh._data.splice(r - 1, 1); return sh; },
      insertRowsAfter(after, n) { sh._maxRows += n; return sh; },
      insertColumnsBefore(col, n) { M.sheetWrites++; sh._data.forEach(row => { if (row) row.splice(col - 1, 0, ...Array(n).fill('')); }); return sh; },
      insertColumnBefore(col) { return sh.insertColumnsBefore(col, 1); },
      getProtections() { return []; },
      protect() { return chain(); },
      copyTo(dest) { const cp = (dest || ss).insertSheet(sh._name + ' 사본 ' + sheetSeq); cp._data = sh._data.map(r => (r || []).slice()); cp._fmt = JSON.parse(JSON.stringify(sh._fmt)); return cp; },
      hideSheet() { return sh; },
      hideColumns(c, n) { sh._hidden = sh._hidden || {}; for (let i = 0; i < (n || 1); i++) sh._hidden[c + i] = true; return sh; },
      setColumnWidth() { return sh; },
      setFrozenRows() { return sh; },
      isColumnHiddenByUser(c) { return !!(sh._hidden && sh._hidden[c]); },
      showColumns(c, n) { for (let i = 0; i < (n || 1); i++) if (sh._hidden) delete sh._hidden[c + i]; return sh; },
      setConditionalFormatRules() { return sh; },
    };
    return sh;
  }
  function cell(sh, r, c) { const row = sh._data[r - 1]; return row && row[c - 1] !== undefined && row[c - 1] !== null ? row[c - 1] : ''; }
  function put(sh, r, c, v) {
    while (sh._data.length < r) sh._data.push([]);
    const row = sh._data[r - 1] || (sh._data[r - 1] = []);
    while (row.length < c) row.push('');
    row[c - 1] = v instanceof Date ? new Date(v.getTime()) : v;
  }
  function makeRange(sh, row, col, nr, nc) {
    const each = fn => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) fn(row + i, col + j); };
    const grid = fn => { const out = []; for (let i = 0; i < nr; i++) { const line = []; for (let j = 0; j < nc; j++) line.push(fn(row + i, col + j)); out.push(line); } return out; };
    const rg = chain({
      getValues() {
        M.sheetReads++;
        if (process.env.TRACE_READS) console.log('    read', sh._name, row, col, nr, nc, new Error().stack.split('\n')[2].trim());
        const out = [];
        for (let i = 0; i < nr; i++) { const line = []; for (let j = 0; j < nc; j++) { const v = cell(sh, row + i, col + j); line.push(v instanceof Date ? new Date(v.getTime()) : v); } out.push(line); }
        return out;
      },
      getValue() { M.sheetReads++; if (process.env.TRACE_READS) console.log('    read1', sh._name, row, col, new Error().stack.split('\n')[2].trim()); const v = cell(sh, row, col); return v instanceof Date ? new Date(v.getTime()) : v; },
      setValues(vals) {
        M.sheetWrites++;
        if (vals.length !== nr || vals.some(l => l.length !== nc)) throw new Error(`setValues 크기 불일치: 범위 ${nr}x${nc}, 값 ${vals.length}x${(vals[0] || []).length}`);
        vals.forEach((l, i) => l.forEach((v, j) => put(sh, row + i, col + j, v)));
        return rg;
      },
      setFormulas(vals) { M.sheetWrites++; vals.forEach((l, i) => l.forEach((v, j) => put(sh, row + i, col + j, v))); return rg; },
      setValue(v) { M.sheetWrites++; put(sh, row, col, v); return rg; },
      clearContent() { M.sheetWrites++; for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) if (cell(sh, row + i, col + j) !== '') put(sh, row + i, col + j, ''); return rg; },
      clear() { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) delete sh._fmt[(row + i) + ',' + (col + j)]; return rg.clearContent(); },
      setFontWeight(w) { each((r, c) => { const f = sh._fmt[r + ',' + c] = sh._fmt[r + ',' + c] || {}; f.w = w; }); return rg; },
      setBackground(bg) { each((r, c) => { const f = sh._fmt[r + ',' + c] = sh._fmt[r + ',' + c] || {}; if (bg) f.bg = bg; else delete f.bg; }); return rg; },
      getFontWeights() { M.sheetReads++; return grid((r, c) => (sh._fmt[r + ',' + c] || {}).w || 'normal'); },
      getBackgrounds() { M.sheetReads++; return grid((r, c) => (sh._fmt[r + ',' + c] || {}).bg || '#ffffff'); },
      getA1Notation() { return `${colLetters(col)}${row}:${colLetters(col + nc - 1)}${row + nr - 1}`; },
      getSheet() { return sh; },
      getRow() { return row; },
      getColumn() { return col; },
      getNumRows() { return nr; },
      protect() { return chain(); },
    });
    return rg;
  }
  return ss;
}

/* ---------- 캐시 · 속성 ---------- */
function makeCache(store, M) {
  return {
    get(k) { M.cacheCalls++; trace('get', k); return store.has(k) ? store.get(k) : null; },
    getAll(keys) { M.cacheCalls++; trace('getAll', keys); const o = {}; keys.forEach(k => { if (store.has(k)) o[k] = store.get(k); }); return o; },
    // ttl(초)은 store.ttl 에 적어 둔다 (테스트에서 얼마나 담아 두는지 확인)
    put(k, v, ttl) { M.cacheCalls++; trace('put', k); if (String(v).length > 100000) throw new Error('캐시 값이 100KB를 넘습니다: ' + k); store.set(k, String(v)); (store.ttl = store.ttl || new Map()).set(k, ttl); },
    putAll(o, ttl) { M.cacheCalls++; trace('putAll', Object.keys(o)); Object.keys(o).forEach(k => { if (String(o[k]).length > 100000) throw new Error('캐시 값이 100KB를 넘습니다: ' + k); store.set(k, String(o[k])); (store.ttl = store.ttl || new Map()).set(k, ttl); }); },
    remove(k) { M.cacheCalls++; trace('remove', k); store.delete(k); },
    removeAll(keys) { M.cacheCalls++; trace('removeAll', keys); keys.forEach(k => store.delete(k)); },
  };
}
function makeProps(store, M) {
  return {
    getProperty(k) { M.propCalls++; return store.has(k) ? store.get(k) : null; },
    getProperties() { M.propCalls++; return Object.fromEntries(store); },
    setProperty(k, v) { M.propCalls++; store.set(k, String(v)); return this; },
    setProperties(o) { M.propCalls++; Object.keys(o).forEach(k => store.set(k, String(o[k]))); return this; },
    deleteProperty(k) { M.propCalls++; store.delete(k); return this; },
    deleteAllProperties() { M.propCalls++; store.clear(); return this; },
    getKeys() { M.propCalls++; return Array.from(store.keys()); },
  };
}

/* ---------- 캘린더 ---------- */
function makeCalendarApp(state, M, user) {
  const evApi = (cal, e) => ({
    getId: () => e.id,
    getTitle: () => e.title,
    setTitle: t => { M.calWrites++; e.title = t; },
    getDescription: () => e.desc || '',
    setDescription: d => { M.calWrites++; e.desc = d; },
    getLocation: () => e.location || '',
    setLocation: l => { M.calWrites++; e.location = l; },
    getStartTime: () => new Date(e.start.getTime()),
    getEndTime: () => new Date(e.end.getTime()),
    isAllDayEvent: () => !!e.allDay,
    getAllDayStartDate: () => new Date(e.start.getTime()),
    getAllDayEndDate: () => new Date(e.end.getTime()),
    setAllDayDate: d => { M.calWrites++; e.allDay = true; e.start = new Date(d); e.end = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1); },
    setAllDayDates: (s, en) => { M.calWrites++; e.allDay = true; e.start = new Date(s); e.end = new Date(en); },
    setTime: (s, en) => { M.calWrites++; e.allDay = false; e.start = new Date(s); e.end = new Date(en); },
    deleteEvent: () => { M.calWrites++; cal.events = cal.events.filter(x => x !== e); },
    setColor: c => { e.color = c; },
    setVisibility: v => { e.visibility = v; },
    getCreators: () => (e.creators || []).slice(),
  });
  const calApi = cal => ({
    getId: () => cal.id,
    getName: () => cal.name,
    getEvents: (s, en) => { M.calReads++; return cal.events.filter(e => e.start < en && e.end > s).map(e => evApi(cal, e)); },
    getEventById: id => { M.calReads++; const e = cal.events.find(x => x.id === String(id).split('#')[0]); return e ? evApi(cal, e) : null; },
    createAllDayEvent: (title, start, end, opts) => {
      M.calWrites++;
      if (!(end instanceof Date)) { opts = end; end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 1); }
      const e = { id: 'ev' + (++state.evSeq) + '@google.com', title, start: new Date(start), end: new Date(end), allDay: true, desc: (opts && opts.description) || '', location: (opts && opts.location) || '', creators: [user()] };
      cal.events.push(e); return evApi(cal, e);
    },
    createEvent: (title, s, en, opts) => {
      M.calWrites++;
      const e = { id: 'ev' + (++state.evSeq) + '@google.com', title, start: new Date(s), end: new Date(en), allDay: false, desc: (opts && opts.description) || '', location: (opts && opts.location) || '', creators: [user()] };
      cal.events.push(e); return evApi(cal, e);
    },
  });
  const canSee = cal => !cal.viewers || cal.viewers.indexOf(user()) >= 0;
  const defaultCal = () => {
    const id = user();
    if (!state.calendars[id]) state.calendars[id] = { id, name: id, events: [] };
    return state.calendars[id];
  };
  return {
    getCalendarById: id => { const c = state.calendars[id]; return c && canSee(c) ? calApi(c) : null; },
    getDefaultCalendar: () => calApi(defaultCal()),
    getAllCalendars: () => Object.values(state.calendars).filter(canSee).map(calApi),
    EventColor: { RED: '11' },
    Visibility: { PRIVATE: 'PRIVATE' },
  };
}

/* ---------- 드라이브 ---------- */
function makeDriveApp(state, M, user) {
  const fileApi = f => ({
    getId: () => f.id,
    getName: () => f.name,
    getUrl: () => 'https://drive.google.com/file/d/' + f.id,
    getMimeType: () => f.mime || 'application/octet-stream',
    isTrashed: () => !!f.trashed,
    setDescription: d => { f.desc = d; },
    setContent: c => { M.driveCalls++; f.content = String(c); },
    getBlob: () => { M.driveCalls++; return { getDataAsString: () => f.content || '' }; },
    getOwner: () => ({ getEmail: () => f.owner }),
    getEditors: () => (f.editors || []).map(e => ({ getEmail: () => e })),
    getViewers: () => [],
    addEditor: e => { (f.editors = f.editors || []).push(e); },
    removeEditor: () => {},
    removeViewer: () => {},
  });
  return {
    getFileById: id => { M.driveCalls++; const f = state.files[id]; if (!f) throw new Error('파일 없음 ' + id); return fileApi(f); },
    createFile: (name, content, mime) => {
      M.driveCalls++;
      const id = 'file' + (++state.fileSeq);
      state.files[id] = { id, name, content: content || '', mime, owner: user() };
      return fileApi(state.files[id]);
    },
    getFolderById: id => {
      M.driveCalls++;
      const f = state.folders[id]; if (!f) throw new Error('폴더 없음');
      return {
        getName: () => f.name, getOwner: () => ({ getEmail: () => f.owner }),
        getEditors: () => (f.editors || []).map(e => ({ getEmail: () => e })), getViewers: () => [],
        addEditor: e => { (f.editors = f.editors || []).push(e); }, removeEditor: () => {}, removeViewer: () => {},
        getFoldersByName: () => ({ hasNext: () => false }),
        createFolder: n => ({ createFile: blob => fileApi(Object.assign(state.files['up' + (++state.fileSeq)] = { id: 'up' + state.fileSeq, name: blob.name, mime: blob.mime }, {})) }),
      };
    },
  };
}

/* ---------- 날짜 서식 (TZ=Asia/Seoul 로 실행한다고 보고 로컬 시간으로) ---------- */
function formatDate(d, tz, pat) {
  const pad = (n, w) => String(n).padStart(w, '0');
  return pat.replace(/yyyy|MM|M|dd|d|HH|H|mm|ss/g, t => ({
    yyyy: d.getFullYear(), MM: pad(d.getMonth() + 1, 2), M: d.getMonth() + 1, dd: pad(d.getDate(), 2), d: d.getDate(),
    HH: pad(d.getHours(), 2), H: d.getHours(), mm: pad(d.getMinutes(), 2), ss: pad(d.getSeconds(), 2),
  }[t]));
}

/* ---------- 런타임 ---------- */
function createRuntime(opts) {
  const script = new vm.Script(opts.code, { filename: 'Code.gs' });
  const state = {
    owner: opts.owner || 'admin@x.com',
    docCache: new Map(), userCaches: {}, docProps: new Map(), userProps: {}, scriptProps: new Map(),
    calendars: {}, files: {}, folders: {}, evSeq: 0, fileSeq: 0, mails: [], now: null,
  };
  state.files.SSID = { id: 'SSID', name: '업무관리', owner: state.owner, editors: [] };
  const M0 = newMetrics();
  const metricsRef = { cur: M0 };
  const ss = makeSpreadsheet(state, new Proxy({}, { get: (t, k) => metricsRef.cur[k], set: (t, k, v) => { metricsRef.cur[k] = v; return true; } }));
  state.ss = ss;

  function exec(fn, args, o) {
    o = o || {};
    const user = o.user || state.owner;
    const M = newMetrics();
    metricsRef.cur = M;
    const userOf = () => user;
    if (!state.userCaches[user]) state.userCaches[user] = new Map();
    if (!state.userProps[user]) state.userProps[user] = new Map();
    const RealDate = Date;
    const fixed = o.now || state.now;
    // "지금"을 고정할 때: 시트에 들어 있는 날짜(다른 실행에서 만든 것)도 instanceof Date 로 알아보게
    const FakeDate = fixed ? class extends RealDate {
      constructor(...a) { if (a.length) super(...a); else super(fixed.getTime()); }
      static now() { return fixed.getTime(); }
      static [Symbol.hasInstance](x) { return x instanceof RealDate; }
    } : RealDate;
    const g = {
      console, JSON, Math, Object, Array, String, Number, Boolean, RegExp, Error, Map, Set, Promise, Symbol,
      parseInt, parseFloat, isNaN, encodeURIComponent, decodeURIComponent,
      Date: FakeDate,
      SpreadsheetApp: {
        getActive: () => ss, getActiveSpreadsheet: () => ss, flush: () => {},
        getUi: () => chain({ alert: () => 'YES', ButtonSet: { YES_NO: 1 }, Button: { YES: 'YES' } }),
        newDataValidation: () => chain(), newConditionalFormatRule: () => chain(),
        ProtectionType: { SHEET: 'SHEET', RANGE: 'RANGE' }, BorderStyle: { SOLID: 1, SOLID_MEDIUM: 2 },
      },
      CacheService: {
        getDocumentCache: () => makeCache(state.docCache, M),
        getUserCache: () => makeCache(state.userCaches[user], M),
        getScriptCache: () => makeCache(state.docCache, M),
      },
      PropertiesService: {
        getDocumentProperties: () => makeProps(state.docProps, M),
        getUserProperties: () => makeProps(state.userProps[user], M),
        getScriptProperties: () => makeProps(state.scriptProps, M),
      },
      Session: { getActiveUser: () => ({ getEmail: () => user }), getEffectiveUser: () => ({ getEmail: () => o.effective || user }) },
      LockService: { getDocumentLock: () => ({ waitLock: () => { M.locks++; }, tryLock: () => { M.locks++; return true; }, releaseLock: () => {} }), getUserLock: () => ({ waitLock: () => { M.locks++; }, tryLock: () => true, releaseLock: () => {} }) },
      CalendarApp: makeCalendarApp(state, M, userOf),
      Calendar: { Acl: { list: () => ({ items: [] }), insert: () => ({}), remove: () => ({}) } },
      DriveApp: makeDriveApp(state, M, userOf),
      MailApp: { sendEmail: m => { M.mails++; state.mails.push(Object.assign({ at: new FakeDate() }, m)); } },
      ScriptApp: { getService: () => ({ getUrl: () => 'https://script.google.com/macros/s/APP/exec' }), getProjectTriggers: () => [], newTrigger: () => chain(), deleteTrigger: () => {}, WeekDay: { MONDAY: 'MONDAY' } },
      HtmlService: {
        createHtmlOutputFromFile: () => ({ getContent: () => opts.html || "<script>window.__BOOT__ = /*BOOT*/null; window.__WHO__ = /*WHO*/'';</script>" }),
        createHtmlOutput: html => chain({ getContent: () => html }),
      },
      Utilities: {
        formatDate,
        computeDigest: (alg, str) => Array.from(crypto.createHash('md5').update(String(str), 'utf8').digest()).map(b => (b > 127 ? b - 256 : b)),
        base64Encode: bytes => Buffer.from(Array.isArray(bytes) ? bytes.map(b => (b + 256) % 256) : bytes).toString('base64'),
        base64Decode: s => Array.from(Buffer.from(String(s), 'base64')),
        newBlob: (bytes, mime, name) => ({ bytes, mime, name }),
        DigestAlgorithm: { MD5: 'MD5' }, Charset: { UTF_8: 'UTF-8' },
        sleep: () => {},
      },
    };
    const ctx = vm.createContext(g);
    script.runInContext(ctx);
    if (o.before) o.before(ctx);
    let result, error = null;
    try {
      result = typeof fn === 'function' ? fn(ctx) : ctx[fn].apply(null, args || []);
      // google.script.run 처럼 JSON 으로 넘긴다 (Date 는 넘어가지 않는다)
      if (result !== undefined) { const text = JSON.stringify(result); if (text !== undefined) result = JSON.parse(text); }
    } catch (e) { error = e; }
    metricsRef.cur = M0;
    if (error && !o.allowError) { error.metrics = M; throw error; }
    return { result, error, metrics: M, ctx };
  }
  return { exec, state, ss };
}

module.exports = { createRuntime, formatDate };
