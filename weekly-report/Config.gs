/**
 * 공통 설정 / 유틸
 */

const TZ = 'Asia/Seoul';
const DAY_KO = ['일', '월', '화', '수', '목', '금', '토'];

const SHEET = {
  CONFIG: '설정',
  MEMBERS: '팀원',
  HOLIDAYS: '공휴일',
  REPORT: '주간보고',
  INPUT_PREFIX: '입력_',
  ARCHIVE_PREFIX: '보관_',
};

// [설정] 시트의 항목명 (A열) — 값은 B열
const CFG = {
  TEAM: '팀명',
  MONDAY: '이번주 월요일',
  DEADLINE: '이번주 마감일시(비우면 자동)',
  DEADLINE_HOUR: '기본 마감 시각(시)',
  REMIND_HOURS: '미작성 알림(마감 몇 시간 전)',
  CALENDAR: '팀 캘린더 ID(비우면 각자 기본 캘린더)',
  EXTRA_CAL: '함께 볼 캘린더 ID(쉼표로 여러 개)',
  RECRUIT_CAL: '채용 캘린더 ID(채용담당만)',
  DRIVE_FOLDER: '첨부 폴더 ID(구글 드라이브)',
  MEETING_DAY: '주간보고 회의 요일(다음 날 아침 새 주차)',
};

// 팀원 입력시트 레이아웃
const INPUT = {
  DONE_CELL: 'B2',
  NOTE_CELL: 'B3',
  THIS_LABEL: 'A5',
  NEXT_LABEL: 'D5',
  FIRST_ROW: 7,
  ROWS: 20,
  // 다음 주 미리 쓰기 (G~K열): 월요일에 금주·차주로 옮겨진다
  PRE_FLAG: 'H2',        // 'Y'면 미리 쓴 내용이 있음
  PRE_NOTE: 'H3',        // 다음 주 휴무계획/특이사항
  PRE_THIS_COL: 7,       // G:H 다음 주의 "금주" 업무·기한
  PRE_NEXT_COL: 10,      // J:K 다다음 주의 "차주" 업무·기한
  // 중요 표시(★)는 업무·기한 바로 오른쪽의 좁은 칸: C(금주) · F(차주) · I(미리 쓰기 금주) · L(미리 쓰기 차주)
  IMP_MARK: '★',
  PRE_THIS_LABEL: 'G5',
  PRE_NEXT_LABEL: 'J5',
};

// 주간보고 시트 레이아웃
const REPORT = {
  HEADER_ROW: 4,
  FIRST_ROW: 6,
  COLS: 6,
  MIN_BLOCK_ROWS: 1, // 빈 줄 없이 쓴 만큼만 (아무것도 안 썼으면 이름 줄 하나)
};

const PROP = {
  REPORT_WEEK: 'REPORT_WEEK',
  REPORT_HASH: 'REPORT_HASH', // 지난 보고서 내용 요약값 (바뀐 게 없으면 매시간 새로고침을 건너뛴다)
  REMINDED: 'REMINDED_WEEK',
  CLOSED: 'CLOSED_WEEK',
};

/* ---------- 날짜 ---------- */

function fmt(d, pattern) {
  return Utilities.formatDate(d, TZ, pattern);
}

function ymd(d) {
  return fmt(d, 'yyyy-MM-dd');
}

function addDays(d, n) {
  const x = new Date(d.getTime());
  x.setDate(x.getDate() + n);
  return x;
}

/**
 * 주간보고 회의 요일: 회의가 끝난 다음 날 아침 6시에 새 주차로 넘긴다 (그때까지는 지난주 보고가 보인다).
 * 1=월 … 5=금, 0=없음(월요일 아침 7시에 넘김). 설정이 아직 없으면 화요일.
 */
const MEET_DAY_NAMES = ['월', '화', '수', '목', '금'];
function meetingDayIdx_(cfg) {
  const raw = cfg[CFG.MEETING_DAY];
  if (raw === undefined || raw === null) return 2;
  const i = MEET_DAY_NAMES.indexOf(String(raw).trim().replace('요일', ''));
  return i < 0 ? 0 : i + 1;
}
/** monday 주차로 넘어가는 시각 */
function rolloverAt_(monday, cfg) {
  const i = meetingDayIdx_(cfg);
  const d = addDays(monday, i);
  d.setHours(i ? 6 : 7, 0, 0, 0);
  return d;
}

function mondayOf(date) {
  const d = new Date(date.getTime());
  d.setHours(0, 0, 0, 0);
  const dow = d.getDay();
  return addDays(d, dow === 0 ? -6 : 1 - dow);
}

function hourKo(h) {
  if (h < 12) return `오전 ${h}시`;
  return `오후 ${h === 12 ? 12 : h - 12}시`;
}

/** 기한 표시: 날짜면 "10/02 (금)", 그 외(지속 등)는 그대로 */
function formatDue(v) {
  if (v instanceof Date) return `${fmt(v, 'MM/dd')} (${DAY_KO[v.getDay()]})`;
  return String(v || '').trim();
}

/**
 * 주차 정보. 월요일이 속한 달 기준으로 "9월 4주" (그 달의 몇 번째 월요일인지).
 * 기간은 공휴일을 뺀 첫 근무일 ~ 마지막 근무일.
 */
function getWeekInfo(monday, holidays) {
  const days = [0, 1, 2, 3, 4].map(i => addDays(monday, i));
  const work = days.filter(d => !holidays.has(ymd(d)));
  const range = work.length ? work : days;
  const start = range[0];
  const end = range[range.length - 1];
  return {
    key: ymd(monday),
    monday: monday,
    start: start,
    end: end,
    label: `${monday.getMonth() + 1}월 ${Math.ceil(monday.getDate() / 7)}주 (${fmt(start, 'M/dd')}~${fmt(end, 'M/dd')})`,
  };
}

/** 기본 마감: 그 주 목요일 N시. 목요일이 공휴일이면 직전 근무일. */
function defaultDeadline(monday, holidays, hour) {
  let d = addDays(monday, 3);
  while (holidays.has(ymd(d)) && d > monday) d = addDays(d, -1);
  d.setHours(hour, 0, 0, 0);
  return d;
}

function deadlineText(ctx) {
  const regular = `매주 목요일 ${hourKo(ctx.hour)}까지`;
  const d = ctx.deadline;
  if (d.getDay() === 4 && d.getHours() === ctx.hour) return `(${regular})`;
  return `(${regular} / 이번주만 ${fmt(d, 'M/dd')} (${DAY_KO[d.getDay()]}) ${hourKo(d.getHours())}까지)`;
}

/** 메일 본문(HTML)에 넣는 글자: 이름·메모에 <, & 가 있어도 그대로 보이게 */
function htmlEsc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/** 사용자가 넣은 링크: http(s) 주소만 (javascript: 등은 버린다). 주소만 쓰면 https:// 를 붙인다 */
function safeUrl_(u) {
  const s = String(u || '').trim();
  if (!s) return '';
  if (/^https?:\/\//i.test(s)) return s;
  if (/^[a-z][a-z0-9+.-]*:/i.test(s)) return ''; // 다른 형식(javascript:, data: 등)
  return /^[^\s/]+\.[^\s]+/.test(s) ? 'https://' + s : '';
}

/* ---------- 시트 데이터 ---------- */

function getConfig() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.CONFIG);
  const map = {};
  if (!sh) return map;
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues().forEach(([k, v]) => {
    if (k) map[String(k).trim()] = v;
  });
  return map;
}

function setConfigValue(key, value) {
  setConfigValues_({ [key]: value });
}

/**
 * 여러 항목을 한 번에: 시트를 한 번만 읽고, 값이 바뀐 칸만 쓴다 (다른 칸은 건드리지 않는다). 없는 항목은 아래에 붙인다.
 * (예전에는 항목마다 시트를 다시 읽었다)
 */
function setConfigValues_(map) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.CONFIG);
  const last = sh.getLastRow();
  const rows = last ? sh.getRange(1, 1, last, 2).getValues() : [];
  const same = (a, b) => (a instanceof Date || b instanceof Date)
    ? a instanceof Date && b instanceof Date && a.getTime() === b.getTime()
    : String(a == null ? '' : a) === String(b == null ? '' : b);
  const add = [];
  Object.keys(map).forEach(key => {
    const i = rows.findIndex(r => String(r[0]).trim() === key);
    if (i < 0) add.push([key, map[key]]);
    else if (!same(rows[i][1], map[key])) sh.getRange(i + 1, 2).setValue(map[key]);
  });
  if (add.length) sh.getRange(last + 1, 1, add.length, 2).setValues(add);
  clearContextCache_();
}

/** [팀원] 시트: 순서 | 이름 | 이메일(구글 계정) | 역할(팀원/팀장) | 작성대상(Y/N) | 관리자(Y/N) | 예산담당(Y/N) | 알림메일(회사 메일 등) */
function getMembers() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.MEMBERS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues()
    .filter(r => String(r[1]).trim())
    .map(r => ({
      order: Number(r[0]) || 999,
      name: String(r[1]).trim(),
      email: String(r[2]).trim(),
      role: String(r[3]).trim(),
      write: String(r[4]).trim().toUpperCase() !== 'N',
      admin: String(r[5]).trim().toUpperCase() === 'Y',
      budget: String(r[6]).trim().toUpperCase() === 'Y',
      notify: String(r[7] || '').trim(),
      recruit: String(r[8] || '').trim().toUpperCase() === 'Y', // 채용 담당: 수습평가·인터뷰 안내 메일을 받는다
    }))
    .sort((a, b) => a.order - b.order);
}

/**
 * 알림 메일 받는 주소: 본인이 고른 주소(여러 개면 쉼표) → 없으면 [팀원] 알림메일 칸(회사 메일 등) → 구글 계정 이메일
 */
function mailTo_(m) {
  const own = m && m.email ? (mailPrefMap_()[String(m.email).toLowerCase()] || {}).to : null;
  if (own && own.length) return own.join(',');
  return (m && (m.notify || m.email)) || '';
}

/* ---------- 알림 메일: 받을 종류·받을 주소 (각자 선택) ----------
 * 문서 속성 "mailPref:<구글 계정>" = {"off":[끈 종류], "to":[받을 주소], "extra":[직접 추가한 주소]}
 * 기본: 모두 받기, 주소는 알림메일 칸(없으면 구글 계정). (예전 "mailOff:<계정>" 도 읽는다)
 */
const MAIL_KINDS = {
  remind: '주간업무 미작성 알림',
  close: '주간업무 취합 완료 (팀장)',
  recruit: '채용 안내 (입사 70일 수습평가 · 인터뷰 전날)',
};
const MAIL_OFF_PREFIX = 'mailOff:';
const MAIL_PREF_PREFIX = 'mailPref:';
const MAIL_MAX_ADDR = 5;
let MAIL_PREF_CACHE = null; // 한 번 실행하는 동안만

/** 속성 값 → {off, to, extra}. 새 형식(mailPref)이 있으면 그것, 없으면 예전 형식(mailOff: 끈 종류만) */
function parseMailPref_(pref, oldOff) {
  if (pref) {
    let v = {};
    try { v = JSON.parse(pref) || {}; } catch (err) { v = {}; }
    return { off: v.off || [], to: v.to || [], extra: v.extra || [] };
  }
  return { off: String(oldOff || '').split(',').filter(Boolean), to: [], extra: [] };
}

/** { 이메일(소문자): {off, to, extra} } */
function mailPrefMap_() {
  if (MAIL_PREF_CACHE) return MAIL_PREF_CACHE;
  const out = {};
  try {
    const all = PropertiesService.getDocumentProperties().getProperties();
    Object.keys(all).forEach(k => {
      const e = k.indexOf(MAIL_PREF_PREFIX) === 0 ? k.slice(MAIL_PREF_PREFIX.length)
        : k.indexOf(MAIL_OFF_PREFIX) === 0 ? k.slice(MAIL_OFF_PREFIX.length) : '';
      if (e && !out[e]) out[e] = parseMailPref_(all[MAIL_PREF_PREFIX + e], all[MAIL_OFF_PREFIX + e]);
    });
  } catch (e) { /* 못 읽으면 기본값 */ }
  MAIL_PREF_CACHE = out;
  return out;
}



/** { 이메일(소문자): [끈 종류] } */
function mailOffMap_() {
  const out = {};
  const pref = mailPrefMap_();
  Object.keys(pref).forEach(e => { out[e] = pref[e].off || []; });
  return out;
}

function wantsMail_(m, kind, offMap) {
  const off = (offMap || mailOffMap_())[String((m && m.email) || '').toLowerCase()] || [];
  return off.indexOf(kind) < 0;
}

function getLeaders(members) {
  return (members || getMembers()).filter(m => m.role === '팀장' && mailTo_(m));
}

function getHolidaySet() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.HOLIDAYS);
  const set = new Set();
  if (!sh || sh.getLastRow() < 2) return set;
  sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(([d]) => {
    if (d instanceof Date) set.add(ymd(d));
  });
  return set;
}

/** 이번 주 실행에 필요한 값 묶음 */
function getContext() {
  const ss = SpreadsheetApp.getActive();
  const base = sheetBase_();
  const cfg = base.cfg;
  const holidays = new Set(base.holidays);
  const monday = mondayOf(cfg[CFG.MONDAY] instanceof Date ? cfg[CFG.MONDAY] : new Date());
  const hour = Number(cfg[CFG.DEADLINE_HOUR]) || 14;
  return {
    ss: ss,
    cfg: cfg,
    holidays: holidays,
    hour: hour,
    thisWeek: getWeekInfo(monday, holidays),
    nextWeek: getWeekInfo(addDays(monday, 7), holidays),
    afterWeek: getWeekInfo(addDays(monday, 14), holidays),
    deadline: cfg[CFG.DEADLINE] instanceof Date ? cfg[CFG.DEADLINE] : defaultDeadline(monday, holidays, hour),
    members: base.members,
  };
}

/**
 * 설정·공휴일·팀원 시트는 거의 바뀌지 않으므로 캐시한다 (요청마다 시트 3개를 읽지 않도록).
 * 웹앱·메뉴에서 바꾸면 바로 지우고, 시트를 직접 고친 내용은 매시간 자동 실행 때(또는 최대 30분 뒤) 반영된다.
 * 한 번 실행하는 동안은 BASE_MEMO 에 기억해 두어, 같은 실행에서 여러 번 불러도 다시 풀지 않는다.
 */
const CTX_KEY = 'ctx';
const ISO_DATE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;
let BASE_MEMO = null;

function sheetBase_() {
  if (BASE_MEMO) return BASE_MEMO;
  cachePrefetch_([CTX_KEY, CK.owner, 'menus']); // 거의 모든 호출이 같이 쓰는 값 (접속자 확인용): 캐시 왕복 한 번에
  try {
    const hit = cacheGet_(CTX_KEY);
    if (hit) return (BASE_MEMO = JSON.parse(hit, (k, v) => (typeof v === 'string' && ISO_DATE.test(v) ? new Date(v) : v)));
  } catch (e) { /* 캐시 오류는 무시하고 새로 읽는다 */ }
  const base = { cfg: getConfig(), holidays: Array.from(getHolidaySet()), members: getMembers() };
  putCache_(CTX_KEY, base);
  return (BASE_MEMO = base);
}

function clearContextCache_() {
  cacheRemove_(CTX_KEY); // BASE_MEMO 도 같이 비운다
}

/**
 * 시트를 고치지 않고 읽기만 하는 구간(매시간 자동 실행의 보고서·알림·캐시 채우기)에서만 켠다:
 * 같은 입력시트·인사현황을 여러 번 읽지 않도록 이번 실행 동안 기억한다.
 */
let READ_MEMO = null;

/** 팀원 입력시트 읽기 */
function readInput(ss, name) {
  if (READ_MEMO && READ_MEMO.input[name]) return READ_MEMO.input[name];
  const out = readInputSheet_(ss, name);
  if (READ_MEMO) READ_MEMO.input[name] = out;
  return out;
}

function readInputSheet_(ss, name) {
  const sh = ss.getSheetByName(SHEET.INPUT_PREFIX + name);
  if (!sh) return { exists: false, done: false, note: '', thisWeek: [], nextWeek: [], pre: emptyPre_() };
  // 작성완료·특이사항·업무 목록·미리 쓰기를 한 번에 읽는다 (시트 요청 1회)
  const v = sh.getRange(1, 1, INPUT.FIRST_ROW + INPUT.ROWS - 1, INPUT.PRE_NEXT_COL + 2).getValues();
  const at = a1 => v[Number(a1.slice(1)) - 1][a1.charCodeAt(0) - 65];
  const rows = v.slice(INPUT.FIRST_ROW - 1);
  return {
    exists: true,
    done: at(INPUT.DONE_CELL) === true,
    note: String(at(INPUT.NOTE_CELL) || '').trim(),
    thisWeek: rows.filter(r => String(r[0]).trim()).map(r => ({ task: String(r[0]).trim(), due: r[1], imp: !!String(r[2]).trim() })),
    nextWeek: rows.filter(r => String(r[3]).trim()).map(r => ({ task: String(r[3]).trim(), due: r[4], imp: !!String(r[5]).trim() })),
    pre: readPre_(rows, at),
  };
}

function emptyPre_() {
  return { exists: false, note: '', thisWeek: [], nextWeek: [] };
}

/** 입력시트 G~K열의 "다음 주 미리 쓰기" */
function readPre_(rows, at) {
  const t = INPUT.PRE_THIS_COL - 1, n = INPUT.PRE_NEXT_COL - 1;
  const pre = {
    exists: String(at(INPUT.PRE_FLAG)).toUpperCase() === 'Y',
    note: String(at(INPUT.PRE_NOTE) || '').trim(),
    thisWeek: rows.filter(r => String(r[t]).trim()).map(r => ({ task: String(r[t]).trim(), due: r[t + 1], imp: !!String(r[t + 2]).trim() })),
    nextWeek: rows.filter(r => String(r[n]).trim()).map(r => ({ task: String(r[n]).trim(), due: r[n + 1], imp: !!String(r[n + 2]).trim() })),
  };
  if (!pre.exists) return emptyPre_();
  return pre;
}

function sheetUrl(ss, sh) {
  return `${ss.getUrl()}#gid=${sh.getSheetId()}`;
}
