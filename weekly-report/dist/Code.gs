/**
 * 인사팀 업무관리 - 한 파일 설치본 (build.py로 자동 생성, 직접 고치지 말고 원본 .gs 파일을 고친 뒤 다시 생성)
 * Apps Script의 Code.gs 내용을 전부 지우고 이 파일 전체를 붙여넣으세요.
 */

// ===================================================================
// Config.gs
// ===================================================================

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

// ===================================================================
// Setup.gs
// ===================================================================

/**
 * 메뉴 / 초기 설정 / 권한
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📋 주간업무')
    .addItem('🌐 업무관리 웹앱 열기', 'showWebAppLink')
    .addItem('💰 예산전용 신청', 'openBudgetForm')
    .addSeparator()
    .addItem('주간보고 새로고침', 'generateReport')
    .addItem('다음 주차로 넘기기 (차주→금주 이월)', 'menuStartNewWeek')
    .addItem('미작성자 알림 메일 보내기', 'menuSendReminder')
    .addSeparator()
    .addSubMenu(ui.createMenu('⚙️ 관리자 설정')
      .addItem('1. 기본 시트 만들기', 'initialize')
      .addItem('2. 팀원 입력시트 만들기 + 권한 적용', 'setupMembers')
      .addItem('3. 자동 실행(트리거) 켜기', 'setupTriggers'))
    .addToUi();
}

function showWebAppLink() {
  const url = ScriptApp.getService().getUrl();
  const html = url
    ? `<p style="font-family:sans-serif">아래 주소를 팀원에게 공유하세요.</p><p><a href="${url}" target="_blank">${url}</a></p>`
    : '<p style="font-family:sans-serif">아직 웹앱으로 배포되지 않았습니다. README의 "웹앱 배포" 순서를 따라 주세요.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(160), '업무관리 웹앱');
}

/** 1단계: 설정/팀원/공휴일/예산 시트 생성 (이미 있으면 건너뜀) */
function initialize() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  if (!ss.getSheetByName(SHEET.CONFIG)) {
    const sh = ss.insertSheet(SHEET.CONFIG);
    sh.getRange(1, 1, 10, 2).setValues([
      ['항목', '값'],
      [CFG.TEAM, '인사팀'],
      [CFG.MONDAY, mondayOf(new Date())],
      [CFG.DEADLINE, ''],
      [CFG.DEADLINE_HOUR, 14],
      [CFG.REMIND_HOURS, 3],
      [CFG.CALENDAR, ''],
      [CFG.DRIVE_FOLDER, ''],
      [CFG.EXTRA_CAL, ''],
      [CFG.RECRUIT_CAL, ''],
    ]);
    sh.getRange('B8').setNote('드라이브에서 폴더를 열었을 때 주소 .../folders/ 뒤의 값. 팀원에게 편집자로 공유해야 합니다.');
    sh.getRange('B9').setNote('회사 공용 캘린더·다른 팀 캘린더 등 [일정]에 같이 보여줄 캘린더 ID. 쉼표로 여러 개 (최대 6개). 보기만 하고 일정은 넣지 않습니다.');
    sh.getRange('B10').setNote('채용 전용 캘린더 ID. [팀원] 시트에서 채용담당=Y인 사람과 팀장이 [일정]에서 보고 일정을 넣을 수 있습니다. (채용 안내 메일은 채용담당에게만) 채용담당에게 "일정 변경" 권한으로 공유하세요.');
    sh.getRange('B3').setNumberFormat('yyyy-mm-dd (ddd)');
    sh.getRange('B7').setNote('구글 캘린더 > 설정 > 팀 캘린더 선택 > "캘린더 통합"의 캘린더 ID. 팀원에게 캘린더를 공유해야 합니다.');
    sh.getRange('B4').setNumberFormat('yyyy-mm-dd hh:mm').setNote('명절 등으로 이번 주만 마감이 다르면 입력. 예) 2026-09-23 14:00\n다음 주차로 넘어가면 자동으로 비워집니다.');
    styleHeader_(sh.getRange('A1:B1'));
    sh.setColumnWidth(1, 240).setColumnWidth(2, 200);
  }

  if (!ss.getSheetByName(SHEET.MEMBERS)) {
    const sh = ss.insertSheet(SHEET.MEMBERS);
    const rows = [['순서', '이름', '이메일', '역할', '작성대상(Y/N)', '관리자(Y/N)'], [0, '팀장', '', '팀장', 'N', 'N']];
    for (let i = 1; i <= 8; i++) rows.push([i, `팀원${i}`, '', '팀원', 'Y', 'N']);
    sh.getRange(1, 1, rows.length, 6).setValues(rows);
    styleHeader_(sh.getRange('A1:F1'));
    sh.getRange('F2:F50').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N']).build());
    sh.getRange('D2:D50').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['팀원', '팀장']).build());
    sh.getRange('E2:E50').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N']).build());
    sh.setColumnWidth(2, 120).setColumnWidth(3, 240).setColumnWidth(5, 110);
    sh.setFrozenRows(1);
  }

  if (!ss.getSheetByName(SHEET.HOLIDAYS)) {
    const sh = ss.insertSheet(SHEET.HOLIDAYS);
    const rows = [['날짜', '명칭']].concat(DEFAULT_HOLIDAYS.map(([d, n]) => [new Date(d + 'T00:00:00+09:00'), n]));
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
    sh.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd (ddd)');
    styleHeader_(sh.getRange('A1:B1'));
    sh.setColumnWidth(1, 150).setColumnWidth(2, 180);
    sh.setFrozenRows(1);
  }

  setupBudgetSheets_(ss);
  setupBoardSheets_(ss);
  setupRuleSheets_(ss);
  setupHrSheet_(ss);
  setupLeaveSheet_(ss);
  setupMenuSheet_(ss);
  ensureHeader_(ss.getSheetByName(SHEET.MEMBERS), 6, '관리자(Y/N)');
  ensureHeader_(ss.getSheetByName(SHEET.MEMBERS), 7, '예산담당(Y/N)');
  ensureHeader_(ss.getSheetByName(SHEET.MEMBERS), 8, '알림메일');
  ensureHeader_(ss.getSheetByName(SHEET.MEMBERS), 9, '채용담당(Y/N)');
  if (!ss.getSheetByName(SHEET.REPORT)) ss.insertSheet(SHEET.REPORT, 0);

  SpreadsheetApp.getUi().alert('기본 시트를 만들었습니다.\n\n[팀원] 시트에 이름·이메일을, [예산 설정]에서 코스트센터·계정과목 목록을 입력한 뒤\n"2. 팀원 입력시트 만들기 + 권한 적용"을 실행하세요.');
}

// 공휴일 기본값 (정부 발표에 따라 변경될 수 있으니 확인 후 수정하세요)
const DEFAULT_HOLIDAYS = [
  ['2026-09-24', '추석'], ['2026-09-25', '추석'], ['2026-09-26', '추석'],
  ['2026-10-03', '개천절'], ['2026-10-05', '개천절 대체공휴일'], ['2026-10-09', '한글날'], ['2026-12-25', '성탄절'],
  ['2027-01-01', '신정'], ['2027-02-08', '설날'], ['2027-02-09', '설날 대체공휴일'],
  ['2027-03-01', '삼일절'], ['2027-05-05', '어린이날'], ['2027-05-13', '부처님오신날'],
  ['2027-08-16', '광복절 대체공휴일'], ['2027-09-14', '추석'], ['2027-09-15', '추석'],
  ['2027-09-16', '추석'], ['2027-10-04', '개천절 대체공휴일'], ['2027-10-11', '한글날 대체공휴일'],
  ['2027-12-27', '성탄절 대체공휴일'],
];

/** 2단계: 팀원별 입력시트 생성 + 시트 보호(본인만 편집). 웹앱 관리 메뉴의 "권한 적용"도 같은 일을 한다. */
function setupMembers() {
  const ctx = getContext();
  const missing = applyProtections_(ctx);
  const msg = missing.length ? `\n\n⚠️ 이메일이 없어 권한을 적용하지 못한 팀원: ${missing.join(', ')}` : '';
  SpreadsheetApp.getUi().alert(`입력시트와 권한을 적용했습니다.\n스프레드시트를 팀원 전원에게 "편집자"로 공유해야 입력할 수 있습니다.\n(웹앱 관리 메뉴의 "권한 한 번에 적용"을 쓰면 공유까지 자동으로 합니다.)${msg}`);
}

/** 입력시트 생성 + 시트 보호. 이메일이 없어 잠그지 못한 팀원 이름 목록을 돌려준다. */
function applyProtections_(ctx) {
  const ss = ctx.ss;
  const leaders = getLeaders(ctx.members).map(m => m.email);
  const admins = ctx.members.filter(m => m.admin && m.email).map(m => m.email);
  const missing = [];

  let created = 0;
  ctx.members.filter(m => m.write).forEach(m => {
    if (!ss.getSheetByName(SHEET.INPUT_PREFIX + m.name)) created++;
    const sh = setupInputSheet_(ss, m.name, ctx);
    if (m.email) protectSheet_(sh, [m.email].concat(admins));
    else missing.push(m.name);
  });

  // 관리 시트: 관리자만
  [SHEET.CONFIG, SHEET.MEMBERS, SHEET.HOLIDAYS, MENU_SHEET].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) protectSheet_(sh, admins);
  });
  // 예산과목·코스트센터·계정과목: 관리자 + 예산 담당자 (웹앱 [예산 설정]에서 고친다)
  const budgetEditors = admins.concat(ctx.members.filter(m => m.budget && m.email).map(m => m.email));
  [BUDGET.ACCOUNTS, BUDGET.COSTS, BUDGET.ACCT_LIST].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) protectSheet_(sh, budgetEditors);
  });

  // 주간보고: 관리자만 (자동으로 만들어지는 시트). 예전의 팀장 코멘트 칸 보호는 지운다
  const report = ss.getSheetByName(SHEET.REPORT) || ss.insertSheet(SHEET.REPORT, 0);
  report.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => p.remove());
  report.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => { if (p.getUnprotectedRanges().length) p.remove(); });
  protectSheet_(report, admins);

  // 예산전용: 웹앱·메뉴로 신청 (직접 수정 시 경고만). 예전 양식이면 코스트 + 계정과목 양식으로 바꾼다
  migrateBudgetSheets_(ss);
  const budget = ss.getSheetByName(BUDGET.SHEET);
  if (budget) warnOnlyProtect_(budget);

  // 연차 부여: 팀장·관리자만 수정
  [GRANT.SHEET].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) protectSheet_(sh, leaders.concat(admins));
  });

  setupHrSheet_(ss); // 예전 버전에서 업데이트한 경우
  setupLeaveSheet_(ss);
  // 게시판·인사현황·휴가·회의록·회사 기준: 누구나 등록 (직접 수정 시 경고만)
  [BOARD.SHEET, BOARD.COMMENTS, HR.SHEET, LEAVE.SHEET, MARK.SHEET, MINUTES.SHEET, RULES.SHEET, RULES.HISTORY].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) warnOnlyProtect_(sh);
  });

  // 새 팀원 입력시트가 생겼거나 보고서가 비어 있을 때만 보고서를 다시 만든다 (평소엔 매시간 자동 갱신)
  if (created || report.getLastRow() < REPORT.FIRST_ROW) buildReport_(ctx);
  return missing;
}

function setupInputSheet_(ss, name, ctx) {
  const title = SHEET.INPUT_PREFIX + name;
  let sh = ss.getSheetByName(title);
  if (sh) return sh;

  sh = ss.insertSheet(title);
  sh.getRange('A1').setValue(`${name} 주간업무 입력`).setFontSize(14).setFontWeight('bold');
  sh.getRange('A2:A3').setValues([['작성완료 체크'], ['특이사항']]).setFontWeight('bold');
  sh.getRange(INPUT.DONE_CELL).insertCheckboxes();
  sh.getRange('B3:E3').merge().setBackground('#fffbea').setNote('예) 10/2(금) 연차');

  sh.getRange('A5:B5').merge();
  sh.getRange('D5:E5').merge();
  sh.getRange('A5:E6').setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange('A6:E6').setValues([['금주 주요업무', '기한', '', '차주 주요업무', '기한']]);
  styleHeader_(sh.getRange('A5:B6'));
  styleHeader_(sh.getRange('D5:E6'));
  writeInputLabels_(sh, ctx);

  const body = sh.getRange(INPUT.FIRST_ROW, 1, INPUT.ROWS, 5);
  body.setVerticalAlignment('middle').setWrap(true);
  sh.getRange(INPUT.FIRST_ROW, 1, INPUT.ROWS, 2).setBorder(true, true, true, true, true, true, '#bbbbbb', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(INPUT.FIRST_ROW, 4, INPUT.ROWS, 2).setBorder(true, true, true, true, true, true, '#bbbbbb', SpreadsheetApp.BorderStyle.SOLID);
  [2, 5].forEach(c => sh.getRange(INPUT.FIRST_ROW, c, INPUT.ROWS, 1).setNumberFormat('mm/dd (ddd)').setHorizontalAlignment('center'));

  sh.getRange(INPUT.FIRST_ROW + INPUT.ROWS + 1, 1)
    .setValue('※ 기한은 날짜(예: 10/02) 또는 "지속"으로 입력. "지속" 업무는 다음 주에도 차주 계획으로 자동 유지됩니다. 작성이 끝나면 작성완료에 체크하세요.')
    .setFontColor('#777777');

  sh.setColumnWidth(1, 380).setColumnWidth(2, 110).setColumnWidth(3, 16).setColumnWidth(4, 380).setColumnWidth(5, 110);
  sh.setFrozenRows(6);
  ensurePreArea_(sh, ctx);
  return sh;
}

function writeInputLabels_(sh, ctx) {
  sh.getRange(INPUT.THIS_LABEL).setValue(ctx.thisWeek.label);
  sh.getRange(INPUT.NEXT_LABEL).setValue(ctx.nextWeek.label);
  sh.getRange(INPUT.PRE_THIS_LABEL).setValue(ctx.nextWeek.label);
  sh.getRange(INPUT.PRE_NEXT_LABEL).setValue(ctx.afterWeek.label);
}

/** 입력시트 오른쪽(G~K열)에 "다음 주 미리 쓰기" 칸을 만든다. 예전에 만든 시트에도 처음 저장할 때 추가된다. */
function ensurePreArea_(sh, ctx) {
  if (sh.getRange('G1').getValue()) return;
  sh.getRange('G1').setValue('다음 주 미리 쓰기 (월요일에 왼쪽 금주·차주로 옮겨집니다)').setFontWeight('bold');
  sh.getRange('G2:G3').setValues([['미리 씀(Y)'], ['다음 주 휴무/특이사항']]).setFontWeight('bold');
  sh.getRange('H3:K3').merge();
  sh.getRange('G5:H5').merge();
  sh.getRange('J5:K5').merge();
  sh.getRange('G6:K6').setValues([['금주 주요업무', '기한', '', '차주 주요업무', '기한']]);
  styleHeader_(sh.getRange('G5:H6'));
  styleHeader_(sh.getRange('J5:K6'));
  sh.getRange(INPUT.PRE_THIS_LABEL).setValue(ctx.nextWeek.label);
  sh.getRange(INPUT.PRE_NEXT_LABEL).setValue(ctx.afterWeek.label);
  [8, 11].forEach(c => sh.getRange(INPUT.FIRST_ROW, c, INPUT.ROWS, 1).setNumberFormat('mm/dd (ddd)').setHorizontalAlignment('center'));
  sh.setColumnWidth(6, 16).setColumnWidth(7, 320).setColumnWidth(8, 110).setColumnWidth(9, 16).setColumnWidth(10, 320).setColumnWidth(11, 110);
}

function styleHeader_(range) {
  range.setBackground('#efefef').setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#999999', SpreadsheetApp.BorderStyle.SOLID);
}

/* ---------- 보호 ---------- */

/** 시트 전체 보호: 실행한 관리자(소유자) + editors만 편집 */
function protectSheet_(sh, editors) {
  // 이미 원하는 사람들로만 잠겨 있으면 다시 잠그지 않는다 (권한 적용 속도)
  const current = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  if (current.length === 1 && !current[0].isWarningOnly() && sameEditors_(current[0], editors)) return current[0];
  current.forEach(p => p.remove());
  const p = sh.protect().setDescription(`${sh.getName()} 보호`);
  restrictEditors_(p, editors);
  return p;
}

/** 보호의 편집자가 (실행한 관리자 + 소유자 + editors)와 정확히 같은지 */
function sameEditors_(p, editors) {
  if (p.canDomainEdit()) return false;
  const want = new Set(editors.concat(Session.getEffectiveUser().getEmail(), ownerEmail_())
    .filter(Boolean).map(e => e.toLowerCase()));
  const have = new Set(p.getEditors().map(u => u.getEmail().toLowerCase()));
  // 소유자는 보호에서 뺄 수 없으므로 양쪽에 항상 있다고 본다
  const owner = ownerEmail_();
  if (owner) have.add(owner);
  if (want.size !== have.size) return false;
  for (const e of want) if (!have.has(e)) return false;
  return true;
}

/** 스프레드시트 소유자 이메일 (조회가 느려서 6시간 캐시) */
function ownerEmail_() {
  return cached_(CK.owner, readOwnerEmail_, 21600);
}
function readOwnerEmail_() {
  try {
    const o = SpreadsheetApp.getActive().getOwner();
    return o ? o.getEmail().toLowerCase() : '';
  } catch (e) { return ''; /* 공유 드라이브 등 소유자 조회 불가 */ }
}

/** 경고만 하는 시트 보호 (이미 그렇게 되어 있으면 그대로 둔다) */
function warnOnlyProtect_(sh) {
  sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => p.remove());
  const current = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  if (current.length === 1 && current[0].isWarningOnly()) return;
  current.forEach(p => p.remove());
  sh.protect().setDescription(`${sh.getName()} 보호`).setWarningOnly(true);
}

function restrictEditors_(p, editors) {
  const me = Session.getEffectiveUser().getEmail();
  p.addEditor(me);
  p.removeEditors(p.getEditors().map(u => u.getEmail()).filter(e => e && e !== me));
  if (p.canDomainEdit()) p.setDomainEdit(false);
  const list = editors.filter(e => e && e !== me);
  if (list.length) p.addEditors(list);
}

// ===================================================================
// Report.gs
// ===================================================================

/**
 * 주간보고 시트 생성 (보고 양식 그대로 조립)
 *
 *  이 름 | 금주 주요업무 | 기한 | 차주 주요업무 | 기한 | 특이사항
 *  그 아래에 인사현황 표 (Personnel.gs)
 */

/** 메뉴 [주간보고 새로고침]: 내용이 같아도 다시 만든다 */
function generateReport() {
  withReportLock_(ctx => buildReport_(ctx));
}

/** 매시간 자동 새로고침: 내용이 바뀌었을 때만 다시 그린다 (시트 쓰기 수십 번을 아낀다). ctx: 이미 읽은 컨텍스트 */
function refreshReportIfChanged_(ctx) {
  withReportLock_(c => buildReport_(c, true), ctx);
}

function withReportLock_(fn, ctx) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    fn(ctx || getContext());
  } finally {
    lock.releaseLock();
  }
}

/** 보고서를 만든다. onlyIfChanged 면 지난번과 내용이 같을 때 건너뛰고 false 를 돌려준다. */
function buildReport_(ctx, onlyIfChanged) {
  const ss = ctx.ss;
  const existing = ss.getSheetByName(SHEET.REPORT);
  const sh = existing || ss.insertSheet(SHEET.REPORT, 0);
  const title = `■ ${ctx.cfg[CFG.TEAM] || ''} 주간업무 ${deadlineText(ctx)}`;

  // 본문 (쓰기 전에 먼저 모은다)
  const rows = [];
  const blocks = [];
  const bold = []; // 팀장이 굵게 표시한 업무 칸 (A1)
  const marks = marksOf_(ctx);
  let row = REPORT.FIRST_ROW;
  ctx.members.filter(m => m.write).forEach(m => {
    const input = readInput(ss, m.name);
    const mk = marks[m.name] || { thisWeek: [], nextWeek: [] };
    const n = Math.max(REPORT.MIN_BLOCK_ROWS, input.thisWeek.length, input.nextWeek.length);
    for (let i = 0; i < n; i++) {
      const a = input.thisWeek[i];
      const b = input.nextWeek[i];
      // 담당자가 중요(★)로 표시했거나 팀장이 굵게 표시한 업무
      if (a && (a.imp || mk.thisWeek.indexOf(a.task) >= 0)) bold.push('B' + (row + i));
      if (b && (b.imp || mk.nextWeek.indexOf(b.task) >= 0)) bold.push('D' + (row + i));
      rows.push([
        i === 0 ? m.name : '',
        a ? a.task : '', a ? formatDue(a.due) : '',
        b ? b.task : '', b ? formatDue(b.due) : '',
        i === 0 ? combineNote_(memberLeaves_(ctx, m.name, ctx.thisWeek.monday, 2), input.note) : '',
      ]);
    }
    blocks.push({ row: row, n: n, done: input.done });
    row += n;
  });
  const hrTable = hrTable_(readHr_(ctx));

  const props = PropertiesService.getDocumentProperties();
  const digest = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,
    JSON.stringify([title, ctx.thisWeek.label, ctx.nextWeek.label, rows, blocks, bold, hrTable]), Utilities.Charset.UTF_8));
  if (onlyIfChanged && existing && props.getProperty(PROP.REPORT_WEEK) === ctx.thisWeek.key
    && props.getProperty(PROP.REPORT_HASH) === digest) return false;

  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clear();

  // 제목
  sh.getRange('A1').setValue(title).setFontSize(13).setFontWeight('bold');
  sh.getRange('A2').setValue(`※ 이름 칸이 붉으면 작성완료 미체크  |  갱신 ${fmt(new Date(), 'M/dd HH:mm')}`)
    .setFontColor('#b45309');

  // 헤더 (2줄)
  const h = REPORT.HEADER_ROW;
  sh.getRange(h, 1, 2, REPORT.COLS).setValues([
    ['이 름', ctx.thisWeek.label, '', ctx.nextWeek.label, '', '특이사항'],
    ['', '금주 주요업무', '기한', '차주 주요업무', '기한', ''],
  ]);
  ['A', 'F'].forEach(c => sh.getRange(`${c}${h}:${c}${h + 1}`).merge());
  sh.getRange(h, 2, 1, 2).merge();
  sh.getRange(h, 4, 1, 2).merge();
  sh.getRange(h, 1, 2, REPORT.COLS)
    .setBackground('#efefef').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  if (rows.length) {
    const body = sh.getRange(REPORT.FIRST_ROW, 1, rows.length, REPORT.COLS);
    body.setNumberFormat('@').setValues(rows).setVerticalAlignment('middle').setWrap(true);
    [3, 5].forEach(c => sh.getRange(REPORT.FIRST_ROW, c, rows.length, 1).setHorizontalAlignment('center'));

    if (bold.length) sh.getRangeList(bold).setFontWeight('bold');
    blocks.forEach(b => {
      [1, 6].forEach(c => sh.getRange(b.row, c, b.n, 1).merge());
      sh.getRange(b.row, 1, b.n, 1).setHorizontalAlignment('center').setBackground(b.done ? null : '#fde2e2');
    });
  }

  const table = sh.getRange(h, 1, 2 + rows.length, REPORT.COLS);
  table.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  blocks.forEach(b => sh.getRange(b.row, 1, b.n, REPORT.COLS)
    .setBorder(true, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM));

  // 인사현황 표 (입사·휴직·복직·퇴사·인터뷰·기타)
  writeHrTable_(sh, ctx, h + 2 + rows.length + 2, hrTable);

  [110, 330, 95, 330, 95, 170].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(h + 1);
  // 예전 보고서에서 숨겼던 팀장 코멘트 칸(G)은 다시 보이게 (이제 쓰지 않아 비어 있다)
  if (sh.getMaxColumns() > REPORT.COLS && sh.isColumnHiddenByUser(REPORT.COLS + 1)) sh.showColumns(REPORT.COLS + 1);

  const saved = {};
  saved[PROP.REPORT_WEEK] = ctx.thisWeek.key;
  saved[PROP.REPORT_HASH] = digest;
  props.setProperties(saved);
  return true;
}

/* ---------- 지난 주간보고 (보관_ 시트) ----------
 * 매주 월요일 주차를 넘길 때 만든 "보관_yyyy-MM-dd" 시트를 읽어 웹앱에서 보여 준다 (읽기만).
 * 보관본은 바뀌지 않으므로 목록·내용을 6시간 캐시한다 (새로 보관하면 그 주 캐시를 지운다).
 */
const PAST_TTL = 21600;
const PAST_UNDONE_BG = '#fde2e2'; // 보고서에서 작성완료 미체크자 이름 칸 색

/** 'yyyy-MM-dd' → 그날 0시 */
function dateOfKey_(k) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(k || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

/** 보관된 주 목록 (최근 주부터): [{ key: '2026-11-23', label: '11월 4주 (11/23~11/27)' }] */
function listPastWeeks_(ctx) {
  const pre = SHEET.ARCHIVE_PREFIX;
  return ctx.ss.getSheets()
    .map(sh => sh.getName())
    .filter(n => n.indexOf(pre) === 0 && dateOfKey_(n.slice(pre.length)))
    .map(n => n.slice(pre.length))
    .sort().reverse()
    .map(k => ({ key: k, label: getWeekInfo(dateOfKey_(k), ctx.holidays).label }));
}

/** 지난 주간보고 한 주 (팀원별 업무·중요 표시·작성완료·휴무, 인사현황 표) */
function apiPastReport(key) {
  const ctx = getContext();
  requireMenu_(currentMember_(ctx.members), 'weekly');
  if (!dateOfKey_(key)) throw new Error('주차를 골라 주세요.');
  return cached_('past:' + key, () => readPastReport_(ctx, key), PAST_TTL);
}

/**
 * 보관 시트 → 화면용. 이름 칸·휴무 칸은 사람마다 합쳐져 있어 첫 줄에만 값이 있다.
 * 굵은 글씨 = 중요 업무, 이름 칸이 붉으면 작성완료 미체크. 예전 양식(팀장 코멘트 칸이 있던 7칸)도 읽는다.
 */
function readPastReport_(ctx, key) {
  const sh = ctx.ss.getSheetByName(SHEET.ARCHIVE_PREFIX + key);
  if (!sh) throw new Error('그 주의 보관된 주간보고가 없습니다.');
  const last = sh.getLastRow();
  const v = last >= 1 ? sh.getRange(1, 1, last, REPORT.COLS).getValues() : [];
  const str = x => (x instanceof Date ? fmt(x, 'MM/dd') : String(x == null ? '' : x)).trim();
  const empty = r => !r.some(x => str(x));
  // 머리글("이 름") 줄을 찾는다 (양식이 바뀌어도 읽히게)
  let h = v.findIndex(r => /^이\s*름$/.test(str(r[0])));
  if (h < 0) h = REPORT.HEADER_ROW - 1;
  const first = h + 2; // 0부터 센 본문 첫 줄
  const hrAt = v.findIndex(r => str(r[0]).indexOf('■ 인사 현황') === 0);
  let end = first;
  while (end < v.length && end !== hrAt && !empty(v[end])) end++;
  const n = end - first;
  const weights = n > 0 ? sh.getRange(first + 1, 2, n, 4).getFontWeights() : [];
  const bgs = n > 0 ? sh.getRange(first + 1, 1, n, 1).getBackgrounds() : [];

  const members = [];
  for (let i = 0; i < n; i++) {
    const r = v[first + i];
    if (str(r[0])) {
      members.push({ name: str(r[0]), done: String(bgs[i][0]).toLowerCase() !== PAST_UNDONE_BG, note: str(r[5]), thisWeek: [], nextWeek: [] });
    }
    const m = members[members.length - 1];
    if (!m) continue;
    if (str(r[1])) m.thisWeek.push({ task: str(r[1]), due: str(r[2]), bold: weights[i][0] === 'bold' });
    if (str(r[3])) m.nextWeek.push({ task: str(r[3]), due: str(r[4]), bold: weights[i][2] === 'bold' });
  }

  // 인사현황 표: "■ 인사 현황" 아래 머리글 두 줄, 그다음부터 구분별 줄 (구분 칸도 합쳐져 있다)
  const hr = { thisLabel: '', nextLabel: '', groups: [] };
  if (hrAt >= 0) {
    hr.thisLabel = str((v[hrAt + 1] || [])[1]);
    hr.nextLabel = str((v[hrAt + 1] || [])[3]);
    let g = null;
    for (let i = hrAt + 3; i < v.length; i++) {
      const r = v[i];
      if (empty(r)) continue;
      if (str(r[0])) { g = { category: str(r[0]), items: [] }; hr.groups.push(g); }
      if (!g) continue; // "등록된 인사현황이 없습니다" 줄
      const item = {
        a: str(r[1]) ? { target: str(r[1]), when: str(r[2]) } : null,
        b: str(r[3]) ? { target: str(r[3]), when: str(r[4]) } : null,
        memo: str(r[5]),
      };
      if (item.a || item.b || item.memo) g.items.push(item);
    }
    hr.groups = hr.groups.filter(x => x.items.length);
  }

  const upd = /갱신\s*([\d/]+\s+[\d:]+)/.exec(str((v[1] || [])[0]));
  return {
    key: key,
    label: getWeekInfo(dateOfKey_(key), ctx.holidays).label,
    title: str((v[0] || [])[0]).replace(/^■\s*/, ''),
    thisLabel: str((v[h] || [])[1]),
    nextLabel: str((v[h] || [])[3]),
    updated: upd ? upd[1] : '',
    members: members,
    hr: hr,
  };
}

// ===================================================================
// Automation.gs
// ===================================================================

/**
 * 주차 넘기기 / 알림 / 트리거
 */

/* ---------- 주차 넘기기 ---------- */

function menuStartNewWeek() {
  const ui = SpreadsheetApp.getUi();
  const ctx = getContext();
  const target = addDays(ctx.thisWeek.monday, 7);
  const label = getWeekInfo(target, ctx.holidays).label;
  const ok = ui.alert('다음 주차로 넘기기',
    `현재 보고서를 보관하고 [${label}]로 넘어갑니다.\n각자의 "차주 주요업무"가 "금주 주요업무"로 이월됩니다. 진행할까요?`,
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  startNewWeek_(target);
  ui.alert(`[${label}] 주차로 넘어갔습니다.`);
}

/** 트리거: 매주 월요일 아침 (회의 요일이 정해져 있으면 그다음 날 아침에 매시간 점검이 넘긴다) */
function weeklyStart() {
  rolloverIfDue_(new Date());
}

/** 새 주차로 넘길 때가 됐으면 넘긴다: 주간보고 회의 다음 날 아침 (설정 없으면 화요일 회의 → 수요일 6시) */
function rolloverIfDue_(now) {
  const ctx = getContext();
  const monday = mondayOf(now);
  if (monday > ctx.thisWeek.monday && now >= rolloverAt_(monday, ctx.cfg)) { startNewWeek_(monday); return true; }
  return false;
}

function startNewWeek_(targetMonday) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const before = getContext();
    archiveReport_(before);

    setConfigValues_({ [CFG.MONDAY]: targetMonday, [CFG.DEADLINE]: '' });

    const ctx = getContext();
    ctx.members.filter(m => m.write).forEach(m => carryOver_(ctx.ss, m.name, ctx));

    // 회의록도 새 주로: 지난 회의록에서 끝나지 않은 항목을 이어받은 회의록을 만든다
    try { carryMinutes_(ctx); } catch (e) { /* 회의록은 다음에 직접 만들 수 있다 */ }

    const props = PropertiesService.getDocumentProperties();
    props.deleteProperty(PROP.REMINDED);
    props.deleteProperty(PROP.CLOSED);

    buildReport_(ctx);
  } finally {
    lock.releaseLock();
  }
}

/** 차주 → 금주 이월. "지속" 업무는 차주에도 그대로 남긴다. */
function carryOver_(ss, name, ctx) {
  const sh = ss.getSheetByName(SHEET.INPUT_PREFIX + name);
  if (!sh) return;

  const pre = readInput(ss, name).pre;
  // 업무 | 기한 | 중요(★) 를 함께 옮긴다
  const lastNext = sh.getRange(INPUT.FIRST_ROW, 4, INPUT.ROWS, 3).getValues().filter(r => String(r[0]).trim());
  sh.getRange(INPUT.FIRST_ROW, 1, INPUT.ROWS, 3).clearContent();
  sh.getRange(INPUT.FIRST_ROW, 4, INPUT.ROWS, 3).clearContent();

  if (pre.exists) {
    // 미리 써둔 다음 주 보고를 그대로 옮기고 작성완료로 표시
    const toRows = list => list.slice(0, INPUT.ROWS).map(x => [x.task, x.due, x.imp ? INPUT.IMP_MARK : '']);
    const thisRows = toRows(pre.thisWeek), nextRows = toRows(pre.nextWeek);
    if (thisRows.length) sh.getRange(INPUT.FIRST_ROW, 1, thisRows.length, 3).setValues(thisRows);
    if (nextRows.length) sh.getRange(INPUT.FIRST_ROW, 4, nextRows.length, 3).setValues(nextRows);
    sh.getRange(INPUT.DONE_CELL).setValue(true);
    sh.getRange(INPUT.NOTE_CELL).setValue(pre.note);
    clearPre_(sh);
  } else {
    // 기본: 차주 → 금주, "지속" 업무는 차주에도 유지
    const keep = lastNext.filter(r => String(r[1]).trim() === '지속');
    if (lastNext.length) sh.getRange(INPUT.FIRST_ROW, 1, lastNext.length, 3).setValues(lastNext);
    if (keep.length) sh.getRange(INPUT.FIRST_ROW, 4, keep.length, 3).setValues(keep);
    sh.getRange(INPUT.DONE_CELL).setValue(false);
    sh.getRange(INPUT.NOTE_CELL).clearContent();
  }
  writeInputLabels_(sh, ctx);
}

/** 미리 쓰기 칸 비우기 */
function clearPre_(sh) {
  sh.getRange(INPUT.PRE_FLAG).clearContent();
  sh.getRange(INPUT.PRE_NOTE).clearContent();
  sh.getRange(INPUT.FIRST_ROW, INPUT.PRE_THIS_COL, INPUT.ROWS, 3).clearContent();
  sh.getRange(INPUT.FIRST_ROW, INPUT.PRE_NEXT_COL, INPUT.ROWS, 3).clearContent();
}

/** 현재 주간보고를 "보관_yyyy-MM-dd" 시트로 복사해 숨김 */
function archiveReport_(ctx) {
  const ss = ctx.ss;
  const sh = ss.getSheetByName(SHEET.REPORT);
  if (!sh || sh.getLastRow() < REPORT.FIRST_ROW) return;

  const name = SHEET.ARCHIVE_PREFIX + ctx.thisWeek.key;
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);

  const copy = sh.copyTo(ss).setName(name);
  protectSheet_(copy, []);
  copy.hideSheet();
  cacheRemove_(['past:' + ctx.thisWeek.key, CK.pastWeeks]); // 웹앱 "지난 주간보고" 목록·내용을 새로
}

/* ---------- 알림 ---------- */

function menuSendReminder() {
  const sent = sendReminder_(getContext());
  SpreadsheetApp.getUi().alert(sent.length ? `알림을 보냈습니다: ${sent.join(', ')}` : '미작성자가 없습니다.');
}

/** 작성완료 미체크 팀원에게 메일 (알림메일 칸이 있으면 그 주소로). 보낸 사람 이름 목록 반환 */
function sendReminder_(ctx) {
  const off = mailOffMap_();
  const pending = pendingMembers_(ctx).filter(m => mailTo_(m) && wantsMail_(m, 'remind', off)); // 끈 사람은 빼고
  pending.forEach(m => {
    const sh = ctx.ss.getSheetByName(SHEET.INPUT_PREFIX + m.name);
    MailApp.sendEmail({
      to: mailTo_(m),
      subject: `[${ctx.cfg[CFG.TEAM]}] 주간업무 작성 요청 - ${ctx.thisWeek.label}`,
      htmlBody:
        `${htmlEsc_(m.name)}님, 이번 주 주간업무 작성을 부탁드립니다.<br>` +
        `마감: <b>${fmt(ctx.deadline, 'M/dd')} (${DAY_KO[ctx.deadline.getDay()]}) ${hourKo(ctx.deadline.getHours())}</b><br><br>` +
        `<a href="${sh ? sheetUrl(ctx.ss, sh) : ctx.ss.getUrl()}">내 입력시트 열기</a><br>` +
        `작성 후 "작성완료 체크"를 눌러주세요.`,
    });
  });
  return pending.map(m => m.name);
}

function pendingMembers_(ctx) {
  return ctx.members.filter(m => m.write && !readInput(ctx.ss, m.name).done);
}

/** 마감 시 팀장에게 보고서 링크 + 미작성자 안내 */
function sendClosingMail_(ctx) {
  const off = mailOffMap_();
  const leaders = getLeaders(ctx.members).filter(m => wantsMail_(m, 'close', off));
  if (!leaders.length) return;
  const pending = pendingMembers_(ctx).map(m => m.name);
  const report = ctx.ss.getSheetByName(SHEET.REPORT);
  MailApp.sendEmail({
    to: leaders.map(mailTo_).join(','),
    subject: `[${ctx.cfg[CFG.TEAM]}] 주간업무 취합 완료 - ${ctx.thisWeek.label}`,
    htmlBody:
      `${ctx.thisWeek.label} 주간업무가 취합되었습니다.<br><br>` +
      `<a href="${sheetUrl(ctx.ss, report)}">주간보고 열기</a><br><br>` +
      (pending.length ? `⚠️ 작성완료 미체크: ${htmlEsc_(pending.join(', '))}` : '✅ 전원 작성완료'),
  });
}

/* ---------- 트리거 ---------- */

/**
 * 매시간 실행
 *  - 팀 캘린더의 휴가 일정을 [휴가] 시트로 가져오기
 *  - 평일 업무시간엔 보고서 자동 새로고침 (바뀐 내용이 있을 때만)
 *  - 마감 N시간 전 미작성자 알림 (주 1회)
 *  - 마감 후 팀장에게 취합 메일 (주 1회)
 *  - 채용 담당자 안내 메일 (입사 70일 수습평가, 인터뷰 전날)
 *  - 화면 데이터 미리 캐시 (첫 접속 속도)
 */
function hourlyCheck() {
  const now = new Date();
  try { rolloverIfDue_(now); } catch (e) { /* 다음 시간에 다시 */ }
  const ctx = getContext();
  const props = PropertiesService.getDocumentProperties();
  const key = ctx.thisWeek.key;
  // 새벽(1~5시)에는 아무도 안 보므로 캘린더 맞추기·캐시 채우기를 쉰다 (6시에 다시 채워 아침 첫 접속은 빠르다)
  const night = now.getHours() >= 1 && now.getHours() <= 5;
  if (now.getHours() === 3) { try { dailyCleanup_(now); } catch (e) { /* 다음 날 다시 */ } }
  // 회의가 끝났으면(가장 최근 회의록 날짜가 지났으면) 다음 회의 회의록을 만든다 — 주차 넘기기와 따로 매일 아침 확인
  if (!night) { try { carryMinutesIfDue_(now); } catch (e) { /* 다음 시간에 다시 */ } }

  // 캘린더에 직접 넣은 휴가·인사현황 일정 → 시트 (보고서 새로고침 전에)
  if (!night) syncAllCalendars_(ctx);
  // 여기부터는 입력시트·인사현황을 고치지 않으므로, 보고서·알림·캐시 채우기가 한 번 읽은 것을 같이 쓴다
  READ_MEMO = { input: {}, hr: null, hrRows: null };

  const day = now.getDay();
  if (day >= 1 && day <= 5 && now.getHours() >= 8 && now.getHours() <= 20) refreshReportIfChanged_(ctx);

  const remindHours = Number(ctx.cfg[CFG.REMIND_HOURS]) || 3;
  const remindAt = new Date(ctx.deadline.getTime() - remindHours * 3600 * 1000);
  if (now >= remindAt && now < ctx.deadline && props.getProperty(PROP.REMINDED) !== key) {
    sendReminder_(ctx);
    props.setProperty(PROP.REMINDED, key);
  }

  if (now >= ctx.deadline && props.getProperty(PROP.CLOSED) !== key) {
    refreshReportIfChanged_(ctx);
    sendClosingMail_(ctx);
    props.setProperty(PROP.CLOSED, key);
  }

  hrMailCheck_(ctx, now); // 채용 담당자: 입사 70일 수습평가·인터뷰 전날 안내 메일
  // 다음 접속이 빠르도록 화면 데이터를 미리 캐시 (새벽 5시부터 다시 채워 아침 첫 접속도 빠르게)
  if (now.getHours() === 0 || now.getHours() >= 5) warmCaches_(ctx);
  READ_MEMO = null;
}

/**
 * 하루 한 번 (새벽 3시): 문서 속성이 계속 늘지 않게 정리한다
 *  - 120일 지난 채용 안내 메일 발송 기록 (그 뒤로는 다시 보낼 일이 없다)
 *  - 예전 형식 알림 설정(mailOff:) → 새 형식(mailPref:)으로 옮긴다
 */
function dailyCleanup_(now) {
  const props = PropertiesService.getDocumentProperties();
  const all = props.getProperties();
  const old = ymd(addDays(now, -120));
  Object.keys(all).forEach(k => {
    if (k.indexOf('HRMAIL:') === 0) {
      if (String(all[k]) < old) props.deleteProperty(k);
    } else if (k.indexOf(MAIL_OFF_PREFIX) === 0) {
      const e = k.slice(MAIL_OFF_PREFIX.length);
      if (!all[MAIL_PREF_PREFIX + e]) props.setProperty(MAIL_PREF_PREFIX + e, JSON.stringify(parseMailPref_('', all[k])));
      props.deleteProperty(k);
    }
  });
  MAIL_PREF_CACHE = null;
}

// onBudgetEdit: 예전 버전(결재 기능)에서 만든 트리거도 정리한다
const TRIGGER_HANDLERS = ['hourlyCheck', 'weeklyStart', 'onBudgetEdit'];

/** 3단계: 자동 실행 트리거 등록 (다시 실행해도 중복 생성되지 않음) */
function setupTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => TRIGGER_HANDLERS.indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('hourlyCheck').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('weeklyStart').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();

  SpreadsheetApp.getUi().alert(
    '자동 실행을 켰습니다.\n\n' +
    '· 매주 월요일 7시: 다음 주차로 넘기기(이월)\n' +
    '· 매시간: 보고서 새로고침 / 마감 전 미작성 알림 / 마감 후 팀장 메일');
}

// ===================================================================
// Budget.gs
// ===================================================================

/**
 * 예산전용 신청 (결재 없이 신청 내역만 기록)
 *
 * [코스트센터] 코드 | 이름          ← 코스트센터 목록
 * [계정과목]   계정코드 | 계정과목  ← 계정 목록 (신청은 두 목록의 조합으로)
 * [예산과목]  (예전 양식) 코스트 | 계정코드 | 계정과목 | …  ← 목록 시트가 아직 없을 때만 목록을 만드는 데 쓴다
 * [예산전용]  신청번호 | 신청일시 | 신청자 | 변경전 코스트 | 변경전 계정코드 | 변경전 계정과목
 *             | 변경후 코스트 | 변경후 계정코드 | 변경후 계정과목 | 금액 | 사유 | 취소(Y) | 적용월
 *
 * 예산은 "코스트(코스트센터) + 계정과목" 한 쌍마다 관리한다. 변경전(감액) → 변경후(증액)로 옮긴다.
 * 계정코드는 [계정과목] 목록에서 가져와 신청 내역에 함께 남긴다 (담당자가 ERP 등에 옮겨 적을 때 쓴다).
 * 적용월(yyyy-MM): 어느 달 예산을 전용하는지. 신청할 때 고르고, 내역은 월별로 볼 수 있다.
 * 신청하면 바로 예산에 반영된다. 잘못 신청한 건은 신청자 본인이나 팀장·관리자가 취소한다.
 */

const BUDGET = {
  SHEET: '예산전용',
  ACCOUNTS: '예산과목',
  COSTS: '코스트센터',   // 코드 | 이름
  ACCT_LIST: '계정과목', // 계정코드 | 계정과목
  ACCOUNT_ROWS: 100,
};

const BCOL = {
  ID: 1, DATE: 2, REQUESTER: 3,
  FROM_COST: 4, FROM_CODE: 5, FROM: 6,
  TO_COST: 7, TO_CODE: 8, TO: 9,
  AMOUNT: 10, REASON: 11, CANCELED: 12, MONTH: 13,
};
const BUDGET_HEADER = ['신청번호', '신청일시', '신청자', '변경전 코스트', '변경전 계정코드', '변경전 계정과목',
  '변경후 코스트', '변경후 계정코드', '변경후 계정과목', '금액', '사유', '취소(Y)', '적용월'];
const ACCOUNT_HEADER = ['코스트', '계정코드', '계정과목', '편성액', '전입', '전출', '현재예산'];

function setupBudgetSheets_(ss) {
  if (!ss.getSheetByName(BUDGET.SHEET)) {
    const sh = ss.insertSheet(BUDGET.SHEET);
    sh.getRange(1, 1, 1, BCOL.MONTH).setValues([BUDGET_HEADER]);
    formatBudgetSheet_(sh);
  }

  // 새로 설치: 코스트센터·계정과목 목록을 예시와 함께 만든다 (예전 [예산과목]이 있으면 그걸로 목록을 만들므로 건드리지 않는다)
  if (!ss.getSheetByName(BUDGET.COSTS) && !ss.getSheetByName(BUDGET.ACCT_LIST) && !ss.getSheetByName(BUDGET.ACCOUNTS)) {
    writeBudgetList_(ss, BUDGET.COSTS, ['코드', '이름'], [['1100', ''], ['1200', '']]);
    writeBudgetList_(ss, BUDGET.ACCT_LIST, ['계정코드', '계정과목'],
      [['52100', '복리후생비'], ['52300', '채용비'], ['52400', '회의비'], ['52500', '교육훈련비'], ['52600', '도서인쇄비'], ['52700', '행사비']]);
  }
  migrateBudgetSheets_(ss);
}

function formatBudgetSheet_(sh) {
  styleHeader_(sh.getRange(1, 1, 1, BCOL.MONTH));
  sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange('D2:I').setNumberFormat('@');
  sh.getRange('J2:J').setNumberFormat('#,##0');
  sh.getRange('K2:K').setWrap(true);
  sh.getRange('M2:M').setNumberFormat('@');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$L2="Y"')
      .setFontColor('#999999').setStrikethrough(true).setRanges([sh.getRange('A2:M')]).build(),
  ]);
  [110, 130, 80, 90, 90, 120, 90, 90, 120, 110, 300, 70, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  sh.getRange('L1').setNote('Y면 취소된 건으로 예산에 반영되지 않습니다.');
}

/**
 * 양식 확인은 한 번만: 새 양식으로 바뀐 뒤에는 문서 속성 표시만 보고 건너뛴다
 * (예산 화면을 새로 읽을 때마다 시트 머리글 3칸을 읽지 않도록). 권한이 없어 못 바꾸면 다음에 다시.
 */
const BUDGET_SCHEMA_PROP = 'BUDGET_SCHEMA';
let BUDGET_SCHEMA_OK = false; // 이번 실행에서 이미 확인했으면 속성도 다시 읽지 않는다
function migrateBudgetOnce_(ss) {
  if (BUDGET_SCHEMA_OK) return;
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty(BUDGET_SCHEMA_PROP) !== '3') {
    migrateBudgetSheets_(ss);
    props.setProperty(BUDGET_SCHEMA_PROP, '3');
  }
  BUDGET_SCHEMA_OK = true;
}

/**
 * 예전 양식을 지금 양식(코스트 + 계정코드 + 계정과목)으로 바꾼다. 이미 지금 양식이면 아무것도 안 한다.
 *  v1: 과목명만 (전출과목 | 전입과목)
 *  v2: 코스트 + 계정과목 (계정코드 없음)
 * 계정코드는 [예산과목]에 같은 코스트·계정과목이 있으면 그 코드로 채운다.
 */
function migrateBudgetSheets_(ss) {
  const acc = ss.getSheetByName(BUDGET.ACCOUNTS);
  if (acc) {
    const a1 = String(acc.getRange(1, 1).getValue()).trim();
    const b1 = String(acc.getRange(1, 2).getValue()).trim();
    let changed = false;
    if (a1 !== '코스트') { acc.insertColumnsBefore(1, 2); changed = true; }          // v1: 과목명 | 편성액 …
    else if (b1 !== '계정코드') { acc.insertColumnBefore(2); changed = true; }      // v2: 코스트 | 계정과목 …
    if (changed) {
      acc.getRange(1, 1, 1, 7).setValues([ACCOUNT_HEADER]);
      styleHeader_(acc.getRange(1, 1, 1, 7));
      acc.getRange(2, 1, BUDGET.ACCOUNT_ROWS, 2).setNumberFormat('@');
    }
  }

  const req = ss.getSheetByName(BUDGET.SHEET);
  if (!req) return;
  const header = req.getRange(1, 1, 1, 6).getValues()[0].map(v => String(v).trim());
  if (header[BCOL.FROM_CODE - 1] === BUDGET_HEADER[BCOL.FROM_CODE - 1]) return;
  const v1 = header[3] !== '변경전 코스트';
  const last = req.getLastRow();
  const old = last >= 2 ? req.getRange(2, 1, last - 1, 11).getValues() : [];
  const codes = {};
  legacyAccounts_().forEach(a => { codes[a.cost + '\u0000' + a.name] = a.code; });
  const code = (cost, name) => codes[String(cost).trim() + '\u0000' + String(name).trim()] || '';
  const ym = v => (v instanceof Date ? fmt(v, 'yyyy-MM') : v);
  const rows = old.map(r => v1
    // 번호 | 일시 | 신청자 | 전출 | 전입 | 금액 | 사유 | 취소 | 첨부 | 적용월
    ? [r[0], r[1], r[2], '', code('', r[3]), r[3], '', code('', r[4]), r[4], r[5], r[6], r[7], ym(r[9])]
    // 번호 | 일시 | 신청자 | 변경전 코스트 | 변경전 계정과목 | 변경후 코스트 | 변경후 계정과목 | 금액 | 사유 | 취소 | 적용월
    : [r[0], r[1], r[2], r[3], code(r[3], r[4]), r[4], r[5], code(r[5], r[6]), r[6], r[7], r[8], r[9], ym(r[10])]);
  req.getRange(1, 1, Math.max(last, 1), Math.max(req.getLastColumn(), BCOL.MONTH)).clearContent().clearNote();
  req.getRange(1, 1, 1, BCOL.MONTH).setValues([BUDGET_HEADER]);
  if (rows.length) {
    req.getRange(2, BCOL.FROM_COST, rows.length, 6).setNumberFormat('@');
    req.getRange(2, BCOL.MONTH, rows.length, 1).setNumberFormat('@');
    req.getRange(2, 1, rows.length, BCOL.MONTH).setValues(rows);
  }
  formatBudgetSheet_(req);
}

/* ---------- 신청 폼 (스프레드시트 메뉴) ---------- */

function openBudgetForm() {
  // 한 파일 설치본(dist/Code.gs)은 화면을 BUDGET_FORM_HTML 문자열로 갖고 있다
  const html = (typeof BUDGET_FORM_HTML === 'string'
    ? HtmlService.createHtmlOutput(BUDGET_FORM_HTML)
    : HtmlService.createHtmlOutputFromFile('BudgetForm')).setWidth(520).setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(html, '💰 예산전용 신청');
}

/** 폼 초기값: 팀원 목록, 로그인 사용자, 코스트·계정코드·계정과목별 현재예산 */
function getBudgetFormData() {
  const members = getMembers();
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  const me = members.find(m => m.email && m.email.toLowerCase() === email);
  return {
    members: members.map(m => m.name),
    me: me ? me.name : '',
    accounts: getAccounts_(),
    months: budgetMonths_(new Date()),
  };
}

/** 신청할 수 있는 달: 올해 1월 ~ 6개월 뒤. [{value:'2026-10', label:'2026년 10월'}], 이번 달은 current:true */
function budgetMonths_(now) {
  const out = [];
  const cur = fmt(now, 'yyyy-MM');
  const d = new Date(now.getFullYear(), 0, 1);
  const end = new Date(now.getFullYear(), now.getMonth() + 6, 1);
  while (d <= end) {
    const v = fmt(d, 'yyyy-MM');
    out.push({ value: v, label: `${d.getFullYear()}년 ${d.getMonth() + 1}월`, current: v === cur });
    d.setMonth(d.getMonth() + 1);
  }
  return out;
}

/** 'yyyy-MM' 검사. 비어 있으면 이번 달 */
function budgetMonth_(v) {
  const s = String(v || '').trim();
  if (!s) return fmt(new Date(), 'yyyy-MM');
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(s)) throw new Error('적용월을 올바르게 골라 주세요.');
  return s;
}

/** 시트의 적용월 칸 → 'yyyy-MM' (적용월이 없는 건은 신청일시 기준) */
function monthOfRow_(r) {
  const m = r[BCOL.MONTH - 1];
  if (m instanceof Date) return fmt(m, 'yyyy-MM');
  if (/^\d{4}-\d{2}$/.test(String(m).trim())) return String(m).trim();
  return r[BCOL.DATE - 1] instanceof Date ? fmt(r[BCOL.DATE - 1], 'yyyy-MM') : String(r[BCOL.DATE - 1]).slice(0, 7);
}

/** "1100 / 52500 교육훈련비" (비어 있는 부분은 뺀다) */
function budgetLabel_(cost, code, account) {
  const acc = [code, account].filter(Boolean).join(' ');
  return cost ? `${cost} / ${acc}` : acc;
}

/* ---------- 코스트센터·계정과목 목록 ---------- */

/**
 * [코스트센터]·[계정과목] 시트 목록. 시트가 아직 없으면 예전 [예산과목]에 쓰인 것으로 만든다 (읽기만).
 * 예전 시트는 목록 시트가 없을 때만 읽는다 (예산 화면을 읽을 때마다 시트를 두 번 더 읽지 않도록)
 */
function readBudgetLists_(ss) {
  const read = name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return null;
    return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
      .map(r => ({ code: String(r[0]).trim(), name: String(r[1]).trim() }))
      .filter(x => x.code || x.name);
  };
  let legacy = null;
  const old = () => (legacy = legacy || legacyAccounts_());
  const uniq = (list, key) => list.filter((x, i, all) => all.findIndex(y => key(y) === key(x)) === i);
  return {
    costs: read(BUDGET.COSTS) || uniq(old().filter(a => a.cost).map(a => ({ code: a.cost, name: '' })), x => x.code),
    acctList: read(BUDGET.ACCT_LIST) || uniq(old().map(a => ({ code: a.code, name: a.name })), x => x.code + '|' + x.name),
  };
}

function writeBudgetList_(ss, name, header, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() < 1 || String(sh.getRange(1, 1).getValue()) !== header[0]) {
    sh.getRange(1, 1, 1, 2).setValues([header]);
    styleHeader_(sh.getRange(1, 1, 1, 2));
    sh.setColumnWidth(1, 110).setColumnWidth(2, 180);
    sh.setFrozenRows(1);
  }
  const n = Math.max(sh.getLastRow() - 1, rows.length, 1);
  if (sh.getMaxRows() < n + 1) sh.insertRowsAfter(sh.getMaxRows(), n + 1 - sh.getMaxRows());
  sh.getRange(2, 1, n, 2).setNumberFormat('@').clearContent(); // 0으로 시작하는 코드도 그대로
  if (rows.length) sh.getRange(2, 1, rows.length, 2).setValues(rows);
}

/**
 * 웹앱 [예산 설정] 저장 (관리자·예산 담당자).
 * data: { costs: [{code, name}], accts: [{code, name}] }
 *  - costs → [코스트센터], accts → [계정과목]. 신청은 이 두 목록의 조합으로 한다 (편성 예산은 쓰지 않는다).
 * 신청 내역에 쓰인 코스트센터·계정과목을 목록에서 빼면 force 없이는 막고 알려준다.
 */
function apiSaveAccounts(data, force) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'budget');
  if (!me.isAdmin && !me.budgetManager) throw new Error('예산 설정은 관리자와 예산 담당자만 할 수 있습니다.');
  data = data || {};

  // 코스트센터 목록
  const costs = [], costSeen = {};
  (data.costs || []).forEach((c, i) => {
    const code = String(c.code || '').trim(), name = String(c.name || '').trim();
    if (!code && !name) return;
    if (!code) throw new Error(`코스트센터 ${i + 1}번째 줄: 코드를 입력해 주세요.`);
    if (costSeen[code]) throw new Error(`코스트센터 코드가 두 번 있습니다: ${code}`);
    costSeen[code] = true;
    costs.push([code, name]);
  });
  // 계정과목 목록
  const accts = [], acctSeen = {}, codeSeen = {};
  (data.accts || []).forEach((a, i) => {
    const code = String(a.code || '').trim(), name = String(a.name || '').trim();
    if (!code && !name) return;
    if (!name) throw new Error(`계정과목 ${i + 1}번째 줄: 계정과목 이름을 입력해 주세요.`);
    if (code && codeSeen[code]) throw new Error(`계정코드가 두 번 있습니다: ${code}`);
    if (acctSeen[code + '|' + name]) throw new Error(`계정과목이 두 번 있습니다: ${budgetLabel_('', code, name)}`);
    if (code) codeSeen[code] = true;
    acctSeen[code + '|' + name] = true;
    accts.push([code, name]);
  });
  // 신청 내역에 쓰인 코스트센터·계정과목이 목록에서 빠지는지 확인 (편성 예산은 쓰지 않는다)
  const names = {};
  accts.forEach(a => { names[a[1]] = true; });
  if (!force) {
    const used = {};
    const req = ctx.ss.getSheetByName(BUDGET.SHEET);
    if (req && req.getLastRow() >= 2) {
      req.getRange(2, 1, req.getLastRow() - 1, BCOL.MONTH).getValues().forEach(r => {
        if (String(r[BCOL.CANCELED - 1]).toUpperCase() === 'Y') return;
        [[r[BCOL.FROM_COST - 1], r[BCOL.FROM - 1]], [r[BCOL.TO_COST - 1], r[BCOL.TO - 1]]].forEach(([c, n]) => {
          if (String(n).trim()) used[String(c).trim() + '|' + String(n).trim()] = budgetLabel_(String(c).trim(), '', String(n).trim());
        });
      });
    }
    const gone = k => { const p = k.split('|'); return (p[0] && costs.length && !costSeen[p[0]]) || !names[p[1]]; };
    const lost = Object.keys(used).filter(gone).map(k => used[k]);
    if (lost.length) return { needConfirm: true, lost: lost };
  }

  const ss = ctx.ss;
  try { migrateBudgetOnce_(ss); } catch (e) { /* 권한 없음 → 아래에서 알린다 */ }
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    writeBudgetList_(ss, BUDGET.COSTS, ['코드', '이름'], costs);
    writeBudgetList_(ss, BUDGET.ACCT_LIST, ['계정코드', '계정과목'], accts);
  } catch (e) {
    throw new Error('예산 시트를 고칠 권한이 없습니다. 관리자가 [관리 → 팀원·권한 → 권한 한 번에 적용]을 한 번 눌러 주세요.');
  } finally {
    lock.releaseLock();
  }
  SpreadsheetApp.flush();
  cacheRemove_(CK.budget);
  return refreshPart_('budget');
}

/**
 * 신청할 수 있는 코스트 × 계정과목 조합 (편성 예산 없이 목록만으로).
 * 코스트센터 목록이 비어 있으면 코스트 없이 계정과목만. lists: 이미 읽은 목록 (없으면 읽는다)
 */
function getAccounts_(lists) {
  lists = lists || readBudgetLists_(SpreadsheetApp.getActive());
  const costs = lists.costs.length ? lists.costs.map(c => c.code) : [''];
  const out = [];
  costs.forEach(cost => lists.acctList.forEach(a => out.push({ cost: cost, code: a.code, name: a.name })));
  return out;
}

/** 예전 [예산과목] 시트 (코스트 | 계정코드 | 계정과목 | …): 목록 시트가 아직 없을 때 목록을 만드는 데만 쓴다 */
function legacyAccounts_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(BUDGET.ACCOUNTS);
  if (!sh || sh.getLastRow() < 2) return [];
  const head = String(sh.getRange(1, 2).getValue()).trim();
  if (head !== '계정코드') return []; // 아직 예전 양식 (관리자가 "권한 한 번에 적용"을 누르면 바뀐다)
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(r => String(r[2]).trim())
    .map(r => ({ cost: String(r[0]).trim(), code: String(r[1]).trim(), name: String(r[2]).trim() }));
}

/**
 * 신청 → [예산전용] 시트에 한 줄 추가 (알림 메일은 보내지 않는다). 신청번호 반환
 * form: { requester, month, fromCost, from, toCost, to, amount, reason }
 */
function submitBudgetTransfer(form) {
  const requester = String(form.requester || '').trim();
  const fromCost = String(form.fromCost || '').trim();
  const from = String(form.from || '').trim();
  const toCost = String(form.toCost || '').trim();
  const to = String(form.to || '').trim();
  const reason = String(form.reason || '').trim();
  const amount = Math.round(Number(String(form.amount || '').replace(/,/g, '')));
  const month = budgetMonth_(form.month);

  if (!requester || !from || !to || !reason) throw new Error('모든 항목을 입력해 주세요.');
  if (fromCost === toCost && from === to) throw new Error('변경전과 변경후가 같습니다.');
  if (!(amount > 0)) throw new Error('금액을 올바르게 입력해 주세요.');

  const ss = SpreadsheetApp.getActive();
  try { migrateBudgetOnce_(ss); } catch (e) {
    throw new Error('예산 시트를 새 양식(코스트 + 계정코드 + 계정과목)으로 바꾸지 못했습니다. 관리자에게 "권한 한 번에 적용"을 요청하세요.');
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const accounts = getAccounts_();
    const account = accounts.find(a => a.cost === fromCost && a.name === from);
    const target = accounts.find(a => a.cost === toCost && a.name === to);
    if (!account) throw new Error(`[${budgetLabel_(fromCost, '', from)}] 은(는) 코스트센터·계정과목 목록에 없습니다. [예산 설정]을 확인하세요.`);
    if (!target) throw new Error(`[${budgetLabel_(toCost, '', to)}] 은(는) 코스트센터·계정과목 목록에 없습니다. [예산 설정]을 확인하세요.`);

    const sh = ss.getSheetByName(BUDGET.SHEET);
    const now = new Date();
    const id = nextBudgetId_(sh, now);
    const row = sh.getLastRow() + 1;
    // 코드·적용월이 숫자나 날짜로 바뀌지 않게 (0으로 시작하는 코드, '2026-10')
    sh.getRange(row, BCOL.FROM_COST, 1, 6).setNumberFormat('@');
    sh.getRange(row, BCOL.MONTH).setNumberFormat('@');
    sh.getRange(row, 1, 1, BCOL.MONTH).setValues([[id, now, requester, fromCost, account.code, from, toCost, target.code, to, amount, reason, '', month]]);
    SpreadsheetApp.flush();
    cacheRemove_(CK.budget);

    return id;
  } finally {
    lock.releaseLock();
  }
}

/** BT-2026-001 형식 */
function nextBudgetId_(sh, now) {
  const prefix = `BT-${fmt(now, 'yyyy')}-`;
  let max = 0;
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, BCOL.ID, sh.getLastRow() - 1, 1).getValues().forEach(([v]) => {
      const s = String(v);
      if (s.indexOf(prefix) === 0) max = Math.max(max, Number(s.slice(prefix.length)) || 0);
    });
  }
  return prefix + String(max + 1).padStart(3, '0');
}

// ===================================================================
// Calendar.gs
// ===================================================================

/**
 * 일정 (구글 캘린더 연동)
 *
 * [설정] > "팀 캘린더 ID" 에 공유 캘린더 ID를 넣으면 그 캘린더를, 비우면 접속자의 기본 캘린더를 보여준다.
 * 캘린더 ID: 구글 캘린더 > 설정 > (캘린더 선택) > 캘린더 통합 > 캘린더 ID
 * 팀원이 일정을 보려면 그 캘린더가 팀원에게 공유되어 있어야 하고, 추가하려면 "일정 변경" 권한이 필요하다.
 */

/** [설정] "함께 볼 캘린더" — 회사 공용·다른 팀 캘린더 등을 보기 전용으로 같이 띄운다 (최대 6개) */
const EXTRA_CAL_MAX = 6;
function extraCalendarIds_(cfg) {
  const team = String(cfg[CFG.CALENDAR] || '').trim();
  return String(cfg[CFG.EXTRA_CAL] || '').split(/[\s,;]+/).map(s => s.trim()).filter(Boolean)
    .filter((v, i, a) => a.indexOf(v) === i && v !== team).slice(0, EXTRA_CAL_MAX);
}

/** 채용 캘린더: [팀원] 채용담당=Y 인 사람과 팀장이 보고 쓴다 (채용 안내 메일은 채용담당에게만) */
function recruitCalendarId_(cfg) { return String(cfg[CFG.RECRUIT_CAL] || '').trim(); }
function canRecruitCal_(ctx, me) { return !!(me && (me.recruiter || me.isLeader) && recruitCalendarId_(ctx.cfg)); }
function getRecruitCalendar_(ctx) {
  const cal = CalendarApp.getCalendarById(recruitCalendarId_(ctx.cfg));
  if (!cal) throw new Error('채용 캘린더에 접근할 수 없습니다. 캘린더가 공유되어 있는지 관리자에게 확인하세요.');
  return cal;
}

function getTeamCalendar_() {
  const id = String(sheetBase_().cfg[CFG.CALENDAR] || '').trim();
  const cal = id ? CalendarApp.getCalendarById(id) : CalendarApp.getDefaultCalendar();
  if (!cal) throw new Error('팀 캘린더에 접근할 수 없습니다. 캘린더가 공유되어 있는지 관리자에게 확인하세요.');
  return cal;
}

/* ---------- 달력 캐시 ----------
 * 구글 캘린더 읽기가 느려서 결과를 캐시한다.
 *  - 팀 캘린더: 팀 전체가 5분간 공유 (팀 캘린더를 안 정했으면 각자 기본 캘린더라 본인 캐시에)
 *  - 내 캘린더(나만 보기): 본인 캐시에 2분
 * 웹앱에서 일정·휴가를 저장/삭제하면 버전을 바꿔 바로 새로 읽는다.
 */
const CAL_TTL = 300;
const MY_CAL_TTL = 120;

function calVersion_() {
  try { return cacheGet_('calver') || '0'; } catch (e) { return '0'; }
}

function bumpCalendar_() {
  cachePutRaw_('calver', String(Date.now()), 21600);
}

/**
 * 본인 캐시 여러 칸을 한 번에 읽는다. specs: [{ key, build, ttl, fallback? }] → 값 목록
 * 없는 칸만 새로 만들어 TTL별로 한 번에 넣는다. build 가 실패하면 fallback (있을 때)을 쓰고 캐시하지 않는다.
 */
function userCachedAll_(specs) {
  let cache = null, got = {};
  try { cache = CacheService.getUserCache(); got = cache.getAll(specs.map(x => x.key)) || {}; } catch (e) { /* 캐시 오류는 무시 */ }
  const put = {}; // ttl → { key: text }
  const out = specs.map(x => {
    if (got[x.key]) { try { return JSON.parse(got[x.key]); } catch (e) { /* 새로 읽는다 */ } }
    let value;
    try { value = x.build(); } catch (e) { if ('fallback' in x) return x.fallback; throw e; }
    (put[x.ttl] = put[x.ttl] || {})[x.key] = JSON.stringify(value);
    return value;
  });
  if (cache) Object.keys(put).forEach(ttl => {
    try { cache.putAll(put[ttl], Number(ttl)); } catch (e) {
      // 한 칸이 100KB를 넘으면 묶음 전체가 실패한다 → 들어가는 것만 하나씩
      Object.keys(put[ttl]).forEach(k => { try { cache.put(k, put[ttl][k], Number(ttl)); } catch (err) { /* 너무 큼 */ } });
    }
  });
  return out;
}

/** 구글 캘린더 설명은 HTML(목록·굵게 등)로 저장되기도 한다 → 글자만 (목록은 "· " 줄) */
function htmlText_(s) {
  return String(s || '')
    .replace(/<\s*br\s*\/?>/gi, '\n')
    .replace(/<\s*li[^>]*>/gi, '\n· ')
    .replace(/<\s*\/(p|div|li|ul|ol|h[1-6]|tr)\s*>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&')
    .replace(/[ \t]+\n/g, '\n').replace(/\n{2,}/g, '\n').trim();
}

function eventJson_(e, kind) {
  return {
    id: e.getId(),
    title: e.getTitle(),
    start: e.getStartTime().toISOString(),
    end: e.getEndTime().toISOString(),
    allDay: e.isAllDayEvent(),
    location: e.getLocation() || '',
    desc: htmlText_(e.getDescription()),
    kind: kind,
  };
}

/** startIso ~ endIso 사이 일정 + 공휴일 */
function apiCalendar(startIso, endIso, fresh) {
  cachePrefetch_([CTX_KEY, CK.owner, 'menus', 'calver']); // 캐시 왕복 한 번에
  const ctx = getContext(); // 팀원 목록은 캐시에서
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'calendar');
  if (fresh) bumpCalendar_(); // [새로고침]: 구글 캘린더에서 바로 다시 읽는다
  const start = new Date(startIso);
  const end = new Date(endIso);
  const shared = teamCalendarSet_(ctx);
  const teamId = String(ctx.cfg[CFG.CALENDAR] || '').trim();
  const key = `cal:${calVersion_()}:${startIso}:${endIso}`;
  const names = ctx.members.map(m => m.name);

  const readTeam = () => {
    const cal = getTeamCalendar_();
    const events = cal.getEvents(start, end).map(e => {
      const ev = eventJson_(e, isLeaveTitle_(e.getTitle(), names) ? 'leave' : 'event');
      ev.title = leaveTitle_(ev.title, names) || ev.title;
      // 예전에 만든 "기타] 정호" 는 설명 첫 줄(메모)을 사유로 붙인다
      if (ev.kind === 'leave' && /^기타\] [^(]+$/.test(ev.title)) {
        const r = leaveReason_('기타', String(ev.desc || '').split('\n').filter(l => l && l.indexOf('등록: ') !== 0)[0]);
        if (r) ev.title += ` (${r})`;
      }
      // "연차] 민경"처럼 휴가 형식인데 [팀원]에 없는 이름이면 휴가 색으로만 보여준다 (주간보고에는 안 들어감)
      if (ev.kind === 'event') { const t = leaveTagTitle_(ev.title); if (t) { ev.kind = 'leave'; ev.title = t; ev.ro = true; } }
      return ev;
    });
    const hs = addDays(start, -1);
    const sh = ctx.ss.getSheetByName(SHEET.HOLIDAYS);
    if (sh && sh.getLastRow() >= 2) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([d, name]) => {
        if (d instanceof Date && d >= hs && d < end) {
          events.push({ id: 'h-' + ymd(d), title: String(name), start: ymd(d), end: ymd(addDays(d, 1)), allDay: true, location: '', desc: '', kind: 'holiday' });
        }
      });
    }
    return { name: cal.getName(), events: events };
  };
  // 캘린더 하나 읽기 (함께 볼 캘린더·내가 추가로 보는 캘린더): 볼 수 없으면 ok:false
  const readCals = (list, kind, idx) => list.map((id, i) => {
    try {
      const c = CalendarApp.getCalendarById(id);
      if (!c) return { name: '', ok: false, events: [] };
      return { name: c.getName(), ok: true, events: c.getEvents(start, end).map(e => Object.assign(eventJson_(e, kind), { [idx]: i, calName: c.getName() })) };
    } catch (e) { return { name: '', ok: false, events: [] }; }
  });

  // 팀 캘린더를 안 정했으면 각자 기본 캘린더 → 다른 사람에게 보이면 안 되므로 본인 캐시에
  const team = shared ? cached_(key, readTeam, CAL_TTL) : null;
  const ids = extraCalendarIds_(ctx.cfg);
  const recOk = canRecruitCal_(ctx, me);
  // 내가 추가로 보는 캘린더 (각자 고른 것, 나만 보임)
  const ownIds = myCalendarIds_().filter(id => id !== teamId && ids.indexOf(id) < 0);
  const none = { name: '', events: [] };
  // 본인 캐시에 두는 것들을 한 번에 읽는다
  const specs = [];
  if (!shared) specs.push({ part: 'team', key: key, ttl: CAL_TTL, build: readTeam });
  // 내 개인 캘린더 (나만 보기) — 팀 캘린더가 따로 있을 때만. 웹앱은 접속자 본인 계정으로 돌아서 본인 것만 보인다
  if (shared) {
    specs.push({ part: 'mine', key: 'my' + key, ttl: MY_CAL_TTL, fallback: none, build: () => {
      const my = CalendarApp.getDefaultCalendar();
      if (my.getId() === teamId) return none;
      return { name: my.getName(), events: my.getEvents(start, end).map(e => eventJson_(e, 'mine')) };
    } });
  }
  // 함께 볼 캘린더 — 볼 수 있는지는 사람마다 다르므로 본인 캐시에
  if (ids.length) specs.push({ part: 'extras', key: 'x' + key + ':' + ids.join(','), ttl: CAL_TTL, build: () => readCals(ids, 'extra', 'cal') });
  // 채용 캘린더 (채용담당만)
  if (recOk) {
    specs.push({ part: 'rec', key: 'r' + key, ttl: CAL_TTL, fallback: { name: '', ok: false, events: [] }, build: () => {
      const c = getRecruitCalendar_(ctx);
      return { name: c.getName(), ok: true, events: c.getEvents(start, end).map(e => eventJson_(e, 'recruit')) };
    } });
  }
  if (ownIds.length) specs.push({ part: 'owns', key: 'o' + key + ':' + ownIds.join(','), ttl: MY_CAL_TTL, build: () => readCals(ownIds, 'own', 'ocal') });
  const got = {};
  userCachedAll_(specs).forEach((v, i) => { got[specs[i].part] = v; });

  const teamData = team || got.team;
  const mine = got.mine || none;
  const extras = got.extras || [];
  const rec = got.rec || null;
  const owns = got.owns || [];
  const seen = {};
  const once = list => list.filter(e => !seen[e.id] && (seen[e.id] = true));
  // 같은 일정이 여러 캘린더에 있으면(초대 등) 한 번만: 팀 → 내 캘린더 → 함께 볼 캘린더 순
  const events = once(teamData.events).concat(once(mine.events));
  // 채용 캘린더 — 팀 캘린더와 같이 등록한 일정은 한 번만 보이게 제목·시작으로도 겹침을 뺀다
  if (rec) {
    const same = {};
    events.forEach(e => { same[e.title + '|' + e.start] = true; });
    events.push.apply(events, once(rec.events).filter(e => !same[e.title + '|' + e.start]));
  }
  extras.forEach(x => { events.push.apply(events, once(x.events)); });
  owns.forEach(x => { events.push.apply(events, once(x.events)); });
  const merged = mergeLeaves_(events, names);
  return {
    calendarName: teamData.name,
    myCalendarName: mine.name,
    extraCalendars: extras.map((x, i) => ({ cal: i, name: x.name, ok: x.ok })),
    ownCalendars: owns.map((x, i) => ({ cal: i, name: x.name, ok: x.ok })),
    recruitCalendar: rec ? { name: rec.name, ok: rec.ok } : null,
    // 캘린더에 들어 있는 공휴일은 [공휴일] 시트와 겹치면 뺀다
    events: dropHolidayDupes_(merged),
  };
}

/** "[연차] 민경", "오전반차] 소영" → 팀 양식 "연차] 민경" (휴가 단어로 시작하는 제목). 아니면 '' */
function leaveTagTitle_(title) {
  const m = /^\s*\[?\s*([가-힣]+?)\s*\]\s*(.+)$/.exec(String(title || ''));
  if (!m) return '';
  const w = m[1].match(LEAVE.WORDS); // 다른 캘린더는 이름 확인 없이 보므로 출장·교육·기타 태그는 휴가로 보지 않는다
  return w && w[0] === m[1] ? leaveLabel_(leaveType_(w[1], m[1]), m[2].trim()) : '';
}

/**
 * 채용 캘린더·내 캘린더·함께 볼 캘린더에 적힌 휴가도 "[연차] 안지선"처럼 이름을 맞춰 휴가 색으로 보여주고,
 * 팀 캘린더에 같은 날 같은 휴가가 있으면 하나만 남긴다. (팀 캘린더 것이 아니면 여기서 지우지는 못하게 ro)
 */
function mergeLeaves_(events, names) {
  const dayOf = e => (/^\d{4}-\d{2}-\d{2}$/.test(e.start) ? e.start : ymd(new Date(e.start)));
  const keyOf = e => e.title.replace(/\s+/g, '') + '|' + dayOf(e);
  const seen = {};
  events.forEach(e => {
    if (e.kind === 'leave' || e.kind === 'event') {
      if (e.kind === 'leave') { seen[keyOf(e)] = true; e._base = true; } // 팀 캘린더 휴가가 기준
      return;
    }
    if (e.kind !== 'recruit' && e.kind !== 'mine' && e.kind !== 'extra') return;
    const t = (isLeaveTitle_(e.title, names) && leaveTitle_(e.title, names)) || leaveTagTitle_(e.title);
    if (!t) return;
    e.title = t;
    e.kind = 'leave';
    e.ro = true;
  });
  return events.filter(e => {
    if (e._base) { delete e._base; return true; }
    if (!e.ro || e.kind !== 'leave') return true;
    const k = keyOf(e);
    if (seen[k]) return false;
    seen[k] = true;
    return true;
  });
}

/**
 * 구글 캘린더에 공휴일이 일정으로 들어 있으면(공휴일 캘린더를 합쳐 둔 경우 등) [공휴일] 시트의 공휴일과 두 번 보인다.
 * 같은 날의 종일 일정 중 이름이 공휴일과 같거나 서로 포함되면 빼고, 빨간 공휴일만 남긴다.
 */
function dropHolidayDupes_(events) {
  const norm = t => String(t || '').replace(/[\s()\[\]·]/g, '');
  const words = t => String(t || '').split(/[\s()\[\]·]+/).filter(Boolean);
  // "개천절 대체공휴일" ↔ "대체공휴일(개천절)"처럼 순서가 달라도 같은 말이면 같은 공휴일로 본다
  // 거의 같은 이름만 ("한글날 행사 준비" 같은 진짜 일정은 남긴다)
  const EXTRA = ['', '공휴일', '휴일', '연휴', '대체공휴일', '대체휴일'];
  const same = (h, t) => h === t || (t.indexOf(h) >= 0 && EXTRA.indexOf(t.replace(h, '')) >= 0) || (h.indexOf(t) >= 0 && EXTRA.indexOf(h.replace(t, '')) >= 0);
  const dayOf = e => (/^\d{4}-\d{2}-\d{2}$/.test(e.start) ? e.start : ymd(new Date(e.start)));
  const holi = {};
  events.filter(e => e.kind === 'holiday').forEach(e => { (holi[e.start] = holi[e.start] || []).push(e.title); });
  return events.filter(e => {
    if (e.kind === 'holiday' || !e.allDay) return true;
    const names = holi[dayOf(e)];
    if (!names) return true;
    const t = norm(e.title);
    return !names.some(name => {
      const h = norm(name);
      if (!h || !t) return false;
      if (same(h, t)) return true;
      const ws = words(name);
      return ws.length > 1 && ws.every(w => t.indexOf(w) >= 0) && t.length <= h.length + 2;
    });
  });
}

/**
 * 캘린더에 넣은/지운 휴가 일정을 주간보고에 반영.
 * 달력을 그린 뒤 화면이 따로 부른다 → 달력 표시를 늦추지 않는다. 매시간 자동 실행 때도 맞춘다.
 * 여러 사람이 달력을 열어도 팀 전체에서 SYNC_GAP 초에 한 번만 맞춘다. force: [새로고침]을 누르면 바로
 */
const SYNC_GAP = 180;
const SYNC_KEY = { team: 'sync:team', rec: 'sync:rec' };

/** 맞출 차례인지 (맞추기로 하면 시각을 적어 둔다) */
function syncDue_(key, force) {
  try { if (!force && cacheGet_(key)) return false; } catch (e) { /* 캐시를 못 읽으면 그냥 맞춘다 */ }
  cachePutRaw_(key, String(Date.now()), SYNC_GAP);
  return true;
}

function apiSyncLeaves(force) {
  cachePrefetch_([CTX_KEY, CK.owner, 'menus', SYNC_KEY.team, SYNC_KEY.rec]);
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'calendar');
  const shared = teamCalendarSet_(ctx);
  // 팀 캘린더가 없으면 각자 내 캘린더를 맞추므로 사람마다 따로 센다
  const doTeam = syncDue_(shared ? SYNC_KEY.team : SYNC_KEY.team + ':' + me.email, force);
  const doRec = canRecruitCal_(ctx, me) && syncDue_(SYNC_KEY.rec, force);
  let changed = false, hrChanged = false;
  if (doTeam) {
    if (shared) {
      // 팀 캘린더를 한 번 읽어 휴가(주간보고에 나오는 3주)와 인사현황(석 달)을 같이 맞춘다
      const r = syncTeamCalendar_(ctx);
      changed = r.leave;
      hrChanged = r.hr;
    } else {
      changed = syncMyLeaves_(ctx, me); // 팀 캘린더가 없으면 내 캘린더에서 지운 내 휴가만
    }
  }
  if (doRec) {
    // 채용담당이 열면: 채용 캘린더의 채용담당 휴가 → [휴가], 채용 캘린더에 넣은 입사·인터뷰 → 인사현황
    try { changed = syncRecruitLeaves_(ctx) || changed; } catch (e) { /* 다음에 다시 */ }
    try { hrChanged = syncRecruitHr_(ctx) || hrChanged; } catch (e) { /* 다음에 다시 */ }
  }
  if (!changed && !hrChanged) return { changed: false };
  const out = { changed: true };
  if (changed) out.members = cached_(CK.members(ctx), () => readMembers_(ctx));
  if (hrChanged) out.hr = cached_(CK.hr(ctx), () => readHr_(ctx));
  return out;
}

/**
 * ev: { title, date:'yyyy-mm-dd', allDay, startTime:'HH:mm', endTime:'HH:mm', location, desc, target:'team'|'mine' }
 * target 'mine' → 접속자 본인의 기본 캘린더에 "비공개"로 넣는다 (본인만 보기)
 */
function apiAddEvent(ev) {
  const title = String(ev.title || '').trim();
  const m = String(ev.date || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!title || !m) throw new Error('제목과 날짜를 입력해 주세요.');

  const me = currentMember_(sheetBase_().members); // 캐시 (시트를 매번 읽지 않도록)
  requireMenu_(me, 'calendar');
  const ctx = sheetBase_(); // 캐시 (설정·팀원)
  const recruitOnly = ev.target === 'recruit';
  const alsoRecruit = !!ev.recruit && !recruitOnly && ev.target !== 'mine';
  if ((recruitOnly || alsoRecruit) && !canRecruitCal_(ctx, currentMember_(ctx.members))) throw new Error('채용 캘린더는 채용담당과 팀장만 쓸 수 있습니다.');
  const mine = ev.target === 'mine';
  // 팀 일정은 "이름) 업무명" 으로 만든다 (구글 캘린더에서도 누가 넣었는지 보이게). 나만 보기 일정은 그대로
  const fullTitle = !mine && me.name && title.indexOf(me.name + ')') !== 0 ? `${me.name}) ${title}` : title;
  const cal = mine ? CalendarApp.getDefaultCalendar() : recruitOnly ? getRecruitCalendar_(ctx) : getTeamCalendar_();
  const opts = {
    location: String(ev.location || '').trim(),
    description: [String(ev.desc || '').trim(), me.name ? `등록: ${me.name}` : ''].filter(Boolean).join('\n'),
  };
  const day = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));

  const make = c => {
    if (ev.allDay) return c.createAllDayEvent(fullTitle, day, opts);
    const at = (t, fallback) => {
      const [h, mi] = String(t || fallback).split(':').map(Number);
      const d = new Date(day.getTime());
      d.setHours(h || 0, mi || 0, 0, 0);
      return d;
    };
    const s = at(ev.startTime, '09:00');
    let e = at(ev.endTime, '10:00');
    if (e <= s) e = new Date(s.getTime() + 3600 * 1000);
    return c.createEvent(fullTitle, s, e, opts);
  };
  let created = null;
  try {
    created = make(cal);
  } catch (err) {
    if (mine) throw new Error('내 캘린더에 일정을 만들지 못했습니다. 잠시 후 다시 시도하세요.');
    if (recruitOnly) throw new Error('채용 캘린더에 일정을 추가할 권한이 없습니다. "일정 변경" 권한을 관리자에게 요청하세요.');
    throw new Error('일정을 추가할 권한이 없습니다. 팀 캘린더의 "일정 변경" 권한을 관리자에게 요청하세요.');
  }
  // 채용 캘린더에도 같이 (팀 캘린더에는 이미 들어갔으므로 실패해도 알리기만)
  let warning = '';
  if (alsoRecruit) {
    try { make(getRecruitCalendar_(ctx)); } catch (err) { warning = '팀 캘린더에는 넣었지만 채용 캘린더에는 권한이 없어 넣지 못했습니다.'; }
  }
  // 개인 캘린더를 다른 사람과 공유해 두었더라도 내용은 안 보이게
  if (mine && created) {
    try { created.setVisibility(CalendarApp.Visibility.PRIVATE); } catch (e) { /* 무시 */ }
  }
  bumpCalendar_();
  return warning ? { warning: warning } : true;
}

/* ---------- 내가 추가로 보는 캘린더 (각자 고름, 나만 보임) ----------
 * 사용자 속성 "myCals" = [캘린더 ID]. 웹앱이 접속한 사람 권한으로 돌아서, 본인이 볼 수 있는 캘린더만 읽힌다.
 */
const MY_CALS_KEY = 'myCals';
const MY_CALS_MAX = 6;

function myCalendarIds_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty(MY_CALS_KEY) || '[]') || []; } catch (e) { return []; }
}

/** 고를 수 있는 캘린더: 내 구글 캘린더 목록 (기본·팀·채용·함께 볼 캘린더는 이미 보이므로 뺀다) */
function apiMyCalendarChoices() {
  const ctx = sheetBase_();
  requireMenu_(currentMember_(ctx.members), 'calendar');
  const skip = [String(ctx.cfg[CFG.CALENDAR] || '').trim(), recruitCalendarId_(ctx.cfg)].concat(extraCalendarIds_(ctx.cfg)).filter(Boolean);
  let def = '';
  try { def = CalendarApp.getDefaultCalendar().getId(); } catch (e) { /* 무시 */ }
  const chosen = myCalendarIds_();
  const list = [];
  try {
    CalendarApp.getAllCalendars().forEach(c => {
      const id = c.getId();
      if (id === def || skip.indexOf(id) >= 0) return;
      list.push({ id: id, name: c.getName(), on: chosen.indexOf(id) >= 0 });
    });
  } catch (e) { /* 목록을 못 읽으면 ID 직접 입력만 */ }
  // 목록에 없는데 ID로 추가해 둔 캘린더
  chosen.filter(id => !list.some(x => x.id === id)).forEach(id => {
    let name = id;
    try { const c = CalendarApp.getCalendarById(id); if (c) name = c.getName(); } catch (e) { /* 무시 */ }
    list.push({ id: id, name: name, on: true });
  });
  return { list: list, max: MY_CALS_MAX };
}

/** 고른 캘린더 저장 (볼 수 없는 ID는 알려 준다) */
function apiSaveMyCalendars(ids) {
  const ctx = sheetBase_();
  requireMenu_(currentMember_(ctx.members), 'calendar');
  const clean = (ids || []).map(x => String(x || '').trim()).filter((v, i, a) => v && a.indexOf(v) === i);
  if (clean.length > MY_CALS_MAX) throw new Error(`추가로 보는 캘린더는 ${MY_CALS_MAX}개까지입니다.`);
  const bad = clean.filter(id => { try { return !CalendarApp.getCalendarById(id); } catch (e) { return true; } });
  if (bad.length) throw new Error(`볼 수 없는 캘린더입니다: ${bad.join(', ')} (구글 캘린더에서 먼저 구독하거나 공유받아야 합니다)`);
  PropertiesService.getUserProperties().setProperty(MY_CALS_KEY, JSON.stringify(clean));
  return true;
}

/* ---------- 내가 등록한 일정 고치기·지우기 ---------- */

/** where: 'team' | 'mine' | 'recruit' → 캘린더 */
function eventCalendar_(ctx, me, where) {
  if (where === 'mine') return CalendarApp.getDefaultCalendar();
  if (where === 'recruit') {
    if (!canRecruitCal_(ctx, me)) throw new Error('채용 캘린더는 채용담당과 팀장만 쓸 수 있습니다.');
    return getRecruitCalendar_(ctx);
  }
  return getTeamCalendar_();
}

/** 이 일정을 내가 등록했는지: "이름) 제목" 이거나 설명에 "등록: 이름" (내 캘린더는 모두 내 것, 관리자는 모두) */
function ownsEvent_(me, ev, where) {
  if (where === 'mine' || me.isAdmin) return true;
  if (!me.name) return false;
  const desc = htmlText_(ev.getDescription());
  return ev.getTitle().indexOf(me.name + ')') === 0 || desc.split('\n').some(l => l.indexOf('등록: ' + me.name) === 0);
}

/** 웹앱 휴가·인사현황 일정은 각자 화면에서 고친다 */
function plainEventTitle_(title) {
  const t = String(title || '').replace(/^[^\s)]+\)\s*/, '');
  return !/^\s*\[?\s*[가-힣*\s]+\]/.test(t);
}

/** 팀 캘린더에 넣으면서 채용 캘린더에도 같이 넣은 같은 일정 (제목·시작·끝이 같은 것) */
function twinEvents_(ctx, me, ev) {
  if (!canRecruitCal_(ctx, me)) return [];
  try {
    const s = ev.getStartTime(), e = ev.getEndTime();
    return getRecruitCalendar_(ctx).getEvents(s, e).filter(x => x.getTitle() === ev.getTitle()
      && x.getStartTime().getTime() === s.getTime() && x.getEndTime().getTime() === e.getTime());
  } catch (err) { return []; }
}

function findMyEvent_(id, where) {
  const ctx = sheetBase_();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'calendar');
  const cal = eventCalendar_(ctx, me, where);
  const ev = cal.getEventById(String(id || ''));
  if (!ev) throw new Error('일정을 찾을 수 없습니다. 이미 지워졌을 수 있습니다.');
  if (!ownsEvent_(me, ev, where)) throw new Error('내가 등록한 일정만 고치거나 지울 수 있습니다.');
  if (!plainEventTitle_(ev.getTitle())) throw new Error('휴가·인사현황 일정은 각 화면에서 고쳐 주세요.');
  return { ctx: ctx, me: me, ev: ev };
}

/** ev: { id, where, title, date:'yyyy-mm-dd', allDay, startTime, endTime, location, desc } */
function apiUpdateEvent(x) {
  const title = String(x.title || '').trim();
  const m = String(x.date || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!title || !m) throw new Error('제목과 날짜를 입력해 주세요.');
  const { ctx, me, ev } = findMyEvent_(x.id, x.where);
  const twins = x.where === 'team' ? twinEvents_(ctx, me, ev) : [];
  // 앞의 "이름) " 과 설명의 "등록: 이름" 은 그대로 둔다
  const prefix = (ev.getTitle().match(/^[^\s)]+\)\s*/) || [''])[0];
  const fullTitle = prefix + title.replace(/^[^\s)]+\)\s*/, '');
  const keep = htmlText_(ev.getDescription()).split('\n').filter(l => l.indexOf('등록: ') === 0);
  const desc = [String(x.desc || '').trim()].concat(keep).filter(Boolean).join('\n');
  const day = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const days = ev.isAllDayEvent() ? Math.max(1, Math.round((ev.getAllDayEndDate() - ev.getAllDayStartDate()) / 86400000)) : 1;
  const at = (t, fallback) => {
    const [h, mi] = String(t || fallback).split(':').map(Number);
    const d = new Date(day.getTime());
    d.setHours(h || 0, mi || 0, 0, 0);
    return d;
  };
  const apply = e => {
    e.setTitle(fullTitle);
    e.setLocation(String(x.location || '').trim());
    e.setDescription(desc);
    if (x.allDay) {
      if (days > 1) e.setAllDayDates(day, addDays(day, days)); else e.setAllDayDate(day);
    } else {
      const s = at(x.startTime, '09:00');
      let en = at(x.endTime, '10:00');
      if (en <= s) en = new Date(s.getTime() + 3600 * 1000);
      e.setTime(s, en);
    }
  };
  try { apply(ev); } catch (err) { throw new Error('일정을 고칠 권한이 없습니다. 캘린더 "일정 변경" 권한을 확인하세요.'); }
  let warning = '';
  twins.forEach(t => { try { apply(t); } catch (err) { warning = '팀 캘린더는 고쳤지만 채용 캘린더 일정은 권한이 없어 고치지 못했습니다.'; } });
  bumpCalendar_();
  return warning ? { warning: warning } : true;
}

function apiDeleteEvent(id, where) {
  const { ctx, me, ev } = findMyEvent_(id, where);
  const twins = where === 'team' ? twinEvents_(ctx, me, ev) : [];
  try { ev.deleteEvent(); } catch (err) { throw new Error('일정을 지울 권한이 없습니다. 캘린더 "일정 변경" 권한을 확인하세요.'); }
  twins.forEach(t => { try { t.deleteEvent(); } catch (err) { /* 권한 없음 */ } });
  bumpCalendar_();
  return true;
}

/* ---------- 내 메모 (일별, 나만 보기) ----------
 * 각자 자기 구글 드라이브의 "업무관리 - 내 메모" 파일(JSON)에 저장한다.
 *  → 웹앱이 "접속한 사용자" 권한으로 돌아서 본인 드라이브에만 생기고, 다른 사람(관리자 포함)은 볼 수 없다.
 *  → 사용자 속성(500KB 한도)과 달리 오래 많이 써도 된다. 예전에 사용자 속성에 쓴 메모는 처음 열 때 옮긴다.
 * 파일 ID는 본인 사용자 속성에 기억해 둔다.
 */
const MEMO_PREFIX = 'memo:';
const MEMO_FILE_KEY = 'memoFileId';
const MEMO_FILE_NAME = '업무관리 - 내 메모 (지우지 마세요).json';
const MEMO_MAX_CHARS = 20000;

/** 내 메모 파일 (없거나 휴지통에 있으면 새로 만든다) */
function memoFile_() {
  const props = PropertiesService.getUserProperties();
  const id = props.getProperty(MEMO_FILE_KEY);
  if (id) {
    try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return f; } catch (e) { /* 지워졌거나 권한 없음 → 새로 */ }
  }
  const f = DriveApp.createFile(MEMO_FILE_NAME, '{}', 'application/json');
  f.setDescription('업무관리 웹앱의 "내 메모"가 저장되는 파일입니다. 지우거나 내용을 고치지 마세요. (나만 볼 수 있습니다)');
  props.setProperty(MEMO_FILE_KEY, f.getId());
  return f;
}

function readMemoFile_(f) {
  try {
    const v = JSON.parse(f.getBlob().getDataAsString() || '{}');
    return v && typeof v === 'object' ? v : {};
  } catch (e) { return {}; }
}

/** 예전 버전(사용자 속성)에 쓴 메모 → 파일로 옮긴다. 옮긴 게 있으면 true */
function migrateMemoProps_(memos) {
  const props = PropertiesService.getUserProperties();
  const all = props.getProperties();
  const keys = Object.keys(all).filter(k => k.indexOf(MEMO_PREFIX) === 0);
  keys.forEach(k => { const d = k.slice(MEMO_PREFIX.length); if (!memos[d]) memos[d] = all[k]; });
  return keys;
}

function apiMemos() {
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const f = memoFile_();
    const memos = readMemoFile_(f);
    const moved = migrateMemoProps_(memos);
    if (moved.length) {
      f.setContent(JSON.stringify(memos));
      const props = PropertiesService.getUserProperties();
      moved.forEach(k => props.deleteProperty(k));
    }
    return { memos: memos, url: f.getUrl() };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveMemo(ymd, text) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(ymd))) throw new Error('날짜가 올바르지 않습니다.');
  const value = String(text || '').replace(/\s+$/, '');
  if (value.length > MEMO_MAX_CHARS) throw new Error('한 날짜 메모는 20,000자까지 쓸 수 있습니다.');
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const f = memoFile_();
    const memos = readMemoFile_(f);
    if (value.trim()) memos[ymd] = value; else delete memos[ymd];
    f.setContent(JSON.stringify(memos));
    try { PropertiesService.getUserProperties().deleteProperty(MEMO_PREFIX + ymd); } catch (e) { /* 없음 */ }
  } finally {
    lock.releaseLock();
  }
  return true;
}

// ===================================================================
// Board.gs
// ===================================================================

/**
 * 공유게시판
 *
 * [게시판]  글번호 | 작성일시 | 작성자 | 분류 | 제목 | 내용 | 링크 | 고정(Y) | 삭제(Y) | 첨부 | 수정일시
 * [댓글]    글번호 | 작성일시 | 작성자 | 내용 | 삭제(Y)
 * 글 수정·댓글 삭제는 쓴 사람·팀장·관리자. 지운 글·댓글은 시트에 삭제(Y)로 남는다.
 * 댓글은 시트 줄 번호(row)로 가리킨다 (댓글은 아래에 붙기만 하고 줄을 지우지 않으므로 바뀌지 않는다).
 */

const BOARD = {
  SHEET: '게시판',
  COMMENTS: '댓글',
  CATEGORIES: ['공지', '자료', '일반'],
};

const PCOL = { ID: 1, DATE: 2, AUTHOR: 3, CATEGORY: 4, TITLE: 5, BODY: 6, LINK: 7, PINNED: 8, DELETED: 9, FILES: 10, EDITED: 11 };
const CCOL = { POST: 1, DATE: 2, AUTHOR: 3, BODY: 4, DELETED: 5 };

function setupBoardSheets_(ss) {
  if (!ss.getSheetByName(BOARD.SHEET)) {
    const sh = ss.insertSheet(BOARD.SHEET);
    sh.getRange(1, 1, 1, 9).setValues([['글번호', '작성일시', '작성자', '분류', '제목', '내용', '링크', '고정(Y)', '삭제(Y)']]);
    styleHeader_(sh.getRange(1, 1, 1, 9));
    sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('F2:F').setWrap(true);
    [70, 130, 80, 60, 260, 420, 200, 70, 70].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
  ensureHeader_(ss.getSheetByName(BOARD.SHEET), PCOL.FILES, '첨부');
  ensureHeader_(ss.getSheetByName(BOARD.SHEET), PCOL.EDITED, '수정일시');
  if (!ss.getSheetByName(BOARD.COMMENTS)) {
    const sh = ss.insertSheet(BOARD.COMMENTS);
    sh.getRange(1, 1, 1, 4).setValues([['글번호', '작성일시', '작성자', '내용']]);
    styleHeader_(sh.getRange(1, 1, 1, 4));
    sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('D2:D').setWrap(true);
    [70, 130, 80, 480].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
  ensureHeader_(ss.getSheetByName(BOARD.COMMENTS), CCOL.DELETED, '삭제(Y)');
}

/** 고정글 먼저, 그다음 최신순 */
function readBoard_(ss) {
  const sh = ss.getSheetByName(BOARD.SHEET);
  if (!sh || sh.getLastRow() < 2) return [];

  const comments = {};
  const csh = ss.getSheetByName(BOARD.COMMENTS);
  if (csh && csh.getLastRow() >= 2) {
    csh.getRange(2, 1, csh.getLastRow() - 1, CCOL.DELETED).getValues().forEach((r, i) => {
      const id = String(r[0]);
      if (!id || String(r[CCOL.DELETED - 1]).toUpperCase() === 'Y') return;
      (comments[id] = comments[id] || []).push({
        row: i + 2,
        date: r[1] instanceof Date ? fmt(r[1], 'yyyy-MM-dd HH:mm') : String(r[1]),
        author: String(r[2]),
        body: String(r[3]),
      });
    });
  }

  return sh.getRange(2, 1, sh.getLastRow() - 1, PCOL.EDITED).getValues()
    .filter(r => String(r[0]) && String(r[PCOL.DELETED - 1]).toUpperCase() !== 'Y')
    .map(r => ({
      id: String(r[0]),
      date: r[1] instanceof Date ? fmt(r[1], 'yyyy-MM-dd HH:mm') : String(r[1]),
      author: String(r[2]),
      category: String(r[3]),
      title: String(r[4]),
      body: String(r[5]),
      link: safeUrl_(r[6]),
      pinned: String(r[7]).toUpperCase() === 'Y',
      files: filesFromCell_(r[PCOL.FILES - 1]),
      edited: r[PCOL.EDITED - 1] instanceof Date ? fmt(r[PCOL.EDITED - 1], 'yyyy-MM-dd HH:mm') : String(r[PCOL.EDITED - 1] || ''),
      comments: comments[String(r[0])] || [],
    }))
    .sort((a, b) => (b.pinned - a.pinned) || b.date.localeCompare(a.date) || (Number(b.id) - Number(a.id)) || 0);
}

function apiAddPost(post) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'board');
  if (!me.name) throw new Error('[팀원] 시트에 등록된 사람만 글을 쓸 수 있습니다.');

  const title = String(post.title || '').trim();
  const body = String(post.body || '').trim();
  const category = BOARD.CATEGORIES.indexOf(post.category) >= 0 ? post.category : '일반';
  if (!title || !body) throw new Error('제목과 내용을 입력해 주세요.');
  if (category === '공지' && !me.isLeader && !me.isAdmin) throw new Error('공지는 팀장 또는 관리자만 올릴 수 있습니다.');
  const pinned = !!post.pinned && (me.isLeader || me.isAdmin);

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  let id;
  try {
    const sh = ctx.ss.getSheetByName(BOARD.SHEET);
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(([v]) => Number(v) || 0) : [];
    id = (ids.length ? Math.max.apply(null, ids) : 0) + 1;
    sh.getRange(last + 1, 1, 1, PCOL.FILES).setValues([[id, new Date(), me.name, category, title, body, safeUrl_(post.link), pinned ? 'Y' : '', '', filesToCell_(post.files)]]);
  } finally {
    lock.releaseLock();
  }
  // 화면은 먼저 임시 글을 올려 둔다 → 새 번호를 알려 줘서 펼친 글을 이어서 보게
  return Object.assign(refreshPart_('board'), { savedId: String(id) });
}

function apiDeletePost(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'board');
  const sh = ctx.ss.getSheetByName(BOARD.SHEET);
  const rows = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 3).getValues();
  const idx = rows.findIndex(r => String(r[0]) === String(id));
  if (idx < 0) throw new Error('글을 찾을 수 없습니다.');
  if (rows[idx][2] !== me.name && !me.isLeader && !me.isAdmin) throw new Error('본인 글만 삭제할 수 있습니다.');
  sh.getRange(idx + 2, PCOL.DELETED).setValue('Y');
  return refreshPart_('board');
}

/** 글 수정: 쓴 사람·팀장·관리자. post: { id, category, title, body, link, pinned, files } (공지·상단 고정은 팀장·관리자만) */
function apiUpdatePost(post) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'board');
  const title = String(post.title || '').trim();
  const body = String(post.body || '').trim();
  if (!title || !body) throw new Error('제목과 내용을 입력해 주세요.');
  const boss = me.isLeader || me.isAdmin;
  const sh = ctx.ss.getSheetByName(BOARD.SHEET);
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const rows = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), PCOL.PINNED).getValues();
    const idx = rows.findIndex(r => String(r[0]) === String(post.id));
    if (idx < 0) throw new Error('글을 찾을 수 없습니다. 다른 사람이 지웠을 수 있습니다.');
    const old = rows[idx];
    if (old[PCOL.AUTHOR - 1] !== me.name && !boss) throw new Error('쓴 사람이나 팀장·관리자만 고칠 수 있습니다.');
    const category = BOARD.CATEGORIES.indexOf(post.category) >= 0 ? post.category : '일반';
    if (category === '공지' && !boss && String(old[PCOL.CATEGORY - 1]) !== '공지') throw new Error('공지는 팀장 또는 관리자만 올릴 수 있습니다.');
    const pinned = boss ? !!post.pinned : String(old[PCOL.PINNED - 1]).toUpperCase() === 'Y'; // 팀원은 고정 여부를 바꾸지 못한다
    const r = idx + 2;
    sh.getRange(r, PCOL.CATEGORY, 1, 5).setValues([[category, title, body, safeUrl_(post.link), pinned ? 'Y' : '']]);
    sh.getRange(r, PCOL.FILES).setValue(filesToCell_(post.files));
    ensureHeader_(sh, PCOL.EDITED, '수정일시');
    sh.getRange(r, PCOL.EDITED).setValue(new Date());
  } finally {
    lock.releaseLock();
  }
  return refreshPart_('board');
}

/** 댓글 삭제: 쓴 사람·팀장·관리자. row: 댓글 시트 줄 번호 (글번호가 맞는지 확인한다) */
function apiDeleteComment(postId, row) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'board');
  const sh = ctx.ss.getSheetByName(BOARD.COMMENTS);
  row = Number(row);
  if (!sh || !(row >= 2) || row > sh.getLastRow()) throw new Error('댓글을 찾을 수 없습니다.');
  const v = sh.getRange(row, 1, 1, CCOL.DELETED).getValues()[0];
  if (String(v[CCOL.POST - 1]) !== String(postId) || String(v[CCOL.DELETED - 1]).toUpperCase() === 'Y') throw new Error('댓글을 찾을 수 없습니다. 이미 지워졌을 수 있습니다.');
  if (v[CCOL.AUTHOR - 1] !== me.name && !me.isLeader && !me.isAdmin) throw new Error('쓴 사람이나 팀장·관리자만 지울 수 있습니다.');
  ensureHeader_(sh, CCOL.DELETED, '삭제(Y)');
  sh.getRange(row, CCOL.DELETED).setValue('Y');
  return refreshPart_('board');
}

function apiAddComment(id, body) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'board');
  if (!me.name) throw new Error('[팀원] 시트에 등록된 사람만 댓글을 쓸 수 있습니다.');
  const text = String(body || '').trim();
  if (!text) throw new Error('댓글 내용을 입력해 주세요.');
  ctx.ss.getSheetByName(BOARD.COMMENTS).appendRow([String(id), new Date(), me.name, text]);
  return refreshPart_('board');
}

// ===================================================================
// Rules.gs
// ===================================================================

/**
 * 회사 기준 (사내 규정·기준 모음)
 *
 * [회사기준]      번호 | 분류 | 제목 | 내용 | 시행일 | 담당 | 원문 링크 | 최종수정 | 수정자 | 삭제(Y)
 * [기준개정이력]  번호 | 일시 | 수정자 | 개정 내용
 *
 * 누구나 조회, [팀원] 시트에 등록된 사람은 등록/수정, 삭제는 팀장·관리자만.
 */

const RULES = {
  SHEET: '회사기준',
  HISTORY: '기준개정이력',
  CATEGORIES: ['인사·근태', '급여·수당', '복리후생', '출장·경비', '교육', '기타'],
};

const RCOL = { ID: 1, CATEGORY: 2, TITLE: 3, BODY: 4, EFFECTIVE: 5, OWNER: 6, LINK: 7, UPDATED: 8, EDITOR: 9, DELETED: 10, FILES: 11 };

function setupRuleSheets_(ss) {
  if (!ss.getSheetByName(RULES.SHEET)) {
    const sh = ss.insertSheet(RULES.SHEET);
    sh.getRange(1, 1, 1, 10).setValues([['번호', '분류', '제목', '내용', '시행일', '담당', '원문 링크', '최종수정', '수정자', '삭제(Y)']]);
    styleHeader_(sh.getRange(1, 1, 1, 10));
    sh.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(RULES.CATEGORIES).build());
    sh.getRange('E2:E').setNumberFormat('yyyy-mm-dd');
    sh.getRange('H2:H').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('D2:D').setWrap(true);
    [50, 90, 220, 480, 100, 80, 200, 130, 80, 70].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
  ensureHeader_(ss.getSheetByName(RULES.SHEET), RCOL.FILES, '첨부');
  if (!ss.getSheetByName(RULES.HISTORY)) {
    const sh = ss.insertSheet(RULES.HISTORY);
    sh.getRange(1, 1, 1, 4).setValues([['번호', '일시', '수정자', '개정 내용']]);
    styleHeader_(sh.getRange(1, 1, 1, 4));
    sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
    [50, 130, 80, 480].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
}

function readRules_(ss) {
  const sh = ss.getSheetByName(RULES.SHEET);
  if (!sh || sh.getLastRow() < 2) return [];

  const history = {};
  const hsh = ss.getSheetByName(RULES.HISTORY);
  if (hsh && hsh.getLastRow() >= 2) {
    hsh.getRange(2, 1, hsh.getLastRow() - 1, 4).getValues().forEach(r => {
      const id = String(r[0]);
      if (!id) return;
      (history[id] = history[id] || []).push({
        date: r[1] instanceof Date ? fmt(r[1], 'yyyy-MM-dd') : String(r[1]).slice(0, 10),
        editor: String(r[2]),
        note: String(r[3]),
      });
    });
  }

  return sh.getRange(2, 1, sh.getLastRow() - 1, RCOL.FILES).getValues()
    .filter(r => String(r[0]) && String(r[RCOL.DELETED - 1]).toUpperCase() !== 'Y')
    .map(r => ({
      id: String(r[0]),
      category: String(r[1]),
      title: String(r[2]),
      body: String(r[3]),
      effective: r[4] instanceof Date ? ymd(r[4]) : String(r[4] || ''),
      owner: String(r[5] || ''),
      link: safeUrl_(r[6]),
      updated: r[7] instanceof Date ? fmt(r[7], 'yyyy-MM-dd') : String(r[7] || '').slice(0, 10),
      editor: String(r[8] || ''),
      files: filesFromCell_(r[RCOL.FILES - 1]),
      history: (history[String(r[0])] || []).reverse(),
    }));
}

/**
 * 등록/수정. rule: { id?, category, title, body, effective:'yyyy-mm-dd', owner, link, changeNote }
 */
function apiSaveRule(rule) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'rules');
  if (!me.name && !me.isAdmin) throw new Error('[팀원] 시트에 등록된 사람만 회사 기준을 등록·수정할 수 있습니다.');

  const title = String(rule.title || '').trim();
  const body = String(rule.body || '').trim();
  if (!title || !body) throw new Error('제목과 내용을 입력해 주세요.');
  const category = RULES.CATEGORIES.indexOf(rule.category) >= 0 ? rule.category : '기타';
  const effective = parseDue_(rule.effective);
  const editor = me.name || me.email;
  const now = new Date();

  let id = String(rule.id || '');
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const sh = ctx.ss.getSheetByName(RULES.SHEET);
    const hsh = ctx.ss.getSheetByName(RULES.HISTORY);
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(([v]) => String(v)) : [];
    const values = [category, title, body, effective, String(rule.owner || '').trim(), safeUrl_(rule.link), now, editor];

    const idx = id ? ids.indexOf(id) : -1;
    if (idx >= 0) {
      sh.getRange(idx + 2, RCOL.CATEGORY, 1, values.length).setValues([values]);
      sh.getRange(idx + 2, RCOL.FILES).setValue(filesToCell_(rule.files));
      hsh.appendRow([id, now, editor, String(rule.changeNote || '').trim() || '내용 수정']);
    } else {
      id = String((ids.length ? Math.max.apply(null, ids.map(Number).filter(n => !isNaN(n))) : 0) + 1);
      sh.getRange(last + 1, 1, 1, RCOL.FILES).setValues([[id].concat(values, ['', filesToCell_(rule.files)])]);
      hsh.appendRow([id, now, editor, String(rule.changeNote || '').trim() || '최초 등록']);
    }
  } finally {
    lock.releaseLock();
  }
  return Object.assign(refreshPart_('rules'), { savedId: id });
}

function apiDeleteRule(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'rules');
  if (!me.isLeader && !me.isAdmin) throw new Error('팀장 또는 관리자만 삭제할 수 있습니다.');
  const sh = ctx.ss.getSheetByName(RULES.SHEET);
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(([v]) => String(v));
  const idx = ids.indexOf(String(id));
  if (idx < 0) throw new Error('기준을 찾을 수 없습니다.');
  sh.getRange(idx + 2, RCOL.DELETED).setValue('Y');
  ctx.ss.getSheetByName(RULES.HISTORY).appendRow([String(id), new Date(), me.name || me.email, '삭제']);
  return refreshPart_('rules');
}

// ===================================================================
// Personnel.gs
// ===================================================================

/**
 * 인사현황 (주간보고 아래 표)
 *
 *  구 분 | 금주: 대상 및 내용 | 일자/기간 | 차주: 대상 및 내용 | 발령일 | 비고
 *
 * [인사현황]  번호 | 등록일시 | 등록자 | 주차(월요일) | 구분 | 대상 및 내용 | 시작일 | 종료일 | 비고 | 삭제(Y) | 캘린더ID
 * 등록하면 팀 캘린더에도 "구분] 대상 및 내용" 종일 일정으로 만든다 (고치면 같이 고치고, 지우면 같이 지운다).
 * 주차는 일자(시작일)가 속한 주의 월요일로 정한다 → 날짜만 넣으면 그 주에 맞게 들어가고,
 * 다음 주가 되면 "차주"였던 항목이 자동으로 "금주"로 보인다. 더 뒤의 날짜는 미리 등록해 두면 그 주가 됐을 때 나타난다.
 */

const HR = {
  SHEET: '인사현황',
  CATEGORIES: ['입사', '휴직', '복직', '퇴사', '인터뷰', '기타'],
  MIN_ROWS: 1, // 빈 줄 없이 등록한 만큼만
};

const HCOL = { ID: 1, DATE: 2, AUTHOR: 3, WEEK: 4, CATEGORY: 5, TARGET: 6, START: 7, END: 8, MEMO: 9, DELETED: 10, EVENT: 11, REC_EVENT: 12, SOURCE: 13 };
// 채용 캘린더에도 같이 넣는 구분
const HR_RECRUIT_CATS = ['인터뷰', '입사'];
// 팀 캘린더에는 넣지 않고 채용 캘린더에만 넣는 구분
const HR_RECRUIT_ONLY = ['인터뷰'];

function setupHrSheet_(ss) {
  if (ss.getSheetByName(HR.SHEET)) return;
  const sh = ss.insertSheet(HR.SHEET);
  sh.getRange(1, 1, 1, HCOL.EVENT).setValues([['번호', '등록일시', '등록자', '주차(월요일)', '구분', '대상 및 내용', '시작일', '종료일', '비고', '삭제(Y)', '캘린더ID']]);
  styleHeader_(sh.getRange(1, 1, 1, HCOL.EVENT));
  sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange('D2:D').setNumberFormat('@');
  sh.getRange('G2:H').setNumberFormat('yyyy-mm-dd (ddd)');
  sh.getRange('E2:E').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(HR.CATEGORIES).build());
  [60, 130, 80, 100, 70, 280, 120, 120, 220, 70].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
}

/** [인사현황] 2행부터 전부 (읽기만 하는 구간에서는 한 번만 읽는다: READ_MEMO) */
function hrRows_(ctx) {
  if (READ_MEMO && READ_MEMO.hrRows) return READ_MEMO.hrRows;
  const sh = ctx.ss.getSheetByName(HR.SHEET);
  const rows = sh && sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, HCOL.SOURCE).getValues() : [];
  if (READ_MEMO) READ_MEMO.hrRows = rows;
  return rows;
}

/** 이번 주·다음 주 항목 + 그 뒤에 미리 등록한 항목(later) */
function readHr_(ctx) {
  if (READ_MEMO && READ_MEMO.hr) return READ_MEMO.hr;
  const out = { thisWeek: [], nextWeek: [], later: [] };
  if (READ_MEMO) READ_MEMO.hr = out; // 아래에서 채운다
  const thisKey = ctx.thisWeek.key, nextKey = ctx.nextWeek.key;
  hrRows_(ctx).forEach(r => {
    if (!String(r[0]) || String(r[HCOL.DELETED - 1]).toUpperCase() === 'Y') return;
    const start = r[HCOL.START - 1], end = r[HCOL.END - 1];
    // 주차: 일자가 있으면 그 날짜의 주, 없으면 (예전에 금주/차주를 골라 저장한) 주차 칸
    const week = start instanceof Date ? ymd(mondayOf(start))
      : r[HCOL.WEEK - 1] instanceof Date ? ymd(r[HCOL.WEEK - 1]) : String(r[HCOL.WEEK - 1]).trim();
    const list = week === thisKey ? out.thisWeek : week === nextKey ? out.nextWeek : week > nextKey ? out.later : null;
    if (!list) return;
    list.push(hrItem_(r, week, list === out.later ? getWeekInfo(mondayOf(start), ctx.holidays).label : ''));
  });
  const byDate = (a, b) => (a.start || '9').localeCompare(b.start || '9') || Number(a.id) - Number(b.id);
  out.thisWeek.sort(byDate);
  out.nextWeek.sort(byDate);
  out.later.sort(byDate);
  return out;
}

/** 인사현황 한 줄 → 화면용 */
function hrItem_(r, week, weekLabel) {
  const start = r[HCOL.START - 1], end = r[HCOL.END - 1];
  return {
    id: String(r[0]),
    author: String(r[HCOL.AUTHOR - 1]),
    category: String(r[HCOL.CATEGORY - 1]),
    target: String(r[HCOL.TARGET - 1]),
    start: start instanceof Date ? ymd(start) : '',
    end: end instanceof Date ? ymd(end) : '',
    when: hrPeriod_(start, end),
    memo: String(r[HCOL.MEMO - 1] || ''),
    imported: hrImported_(r), // 채용 캘린더에서 가져온 항목
    ev: String(r[HCOL.EVENT - 1] || ''), // 캘린더에서 눌러 고칠 때 찾는 용도
    rec: String(r[HCOL.REC_EVENT - 1] || ''),
    week: week,
    weekLabel: weekLabel || '',
  };
}

/**
 * 지난 내역: 그 달(yyyy-mm)의 인사현황 + 내역이 있는 달 목록. 인사현황 화면에서 누를 때만 읽는다.
 * 일자가 없는 예전 항목은 주차 칸의 달로 본다.
 */
function apiHrHistory(ym) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  ym = String(ym || '');
  if (!/^\d{4}-\d{2}$/.test(ym)) throw new Error('조회할 달을 골라 주세요.');
  const sh = ctx.ss.getSheetByName(HR.SHEET);
  const out = { ym: ym, months: [], items: [] };
  if (!sh || sh.getLastRow() < 2) return out;
  const months = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, HCOL.SOURCE).getValues().forEach(r => {
    if (!String(r[0]) || String(r[HCOL.DELETED - 1]).toUpperCase() === 'Y') return;
    const start = r[HCOL.START - 1];
    const week = start instanceof Date ? ymd(mondayOf(start))
      : r[HCOL.WEEK - 1] instanceof Date ? ymd(r[HCOL.WEEK - 1]) : String(r[HCOL.WEEK - 1]).trim();
    const m = (start instanceof Date ? ymd(start) : week).slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(m)) return;
    months[m] = (months[m] || 0) + 1;
    if (m === ym) out.items.push(hrItem_(r, week, ''));
  });
  out.months = Object.keys(months).sort().reverse().map(k => ({ ym: k, n: months[k] }));
  out.items.sort((a, b) => (a.start || '9').localeCompare(b.start || '9') || Number(a.id) - Number(b.id));
  return out;
}

/** 9/28(월) · 10/1(목)~14(수) · 9/30(수)~10/2(금) */
function hrPeriod_(start, end) {
  if (!(start instanceof Date)) return '';
  const md = d => `${d.getMonth() + 1}/${d.getDate()}(${DAY_KO[d.getDay()]})`;
  if (!(end instanceof Date) || ymd(end) === ymd(start)) return md(start);
  const tail = end.getMonth() === start.getMonth() && end.getFullYear() === start.getFullYear()
    ? `${end.getDate()}(${DAY_KO[end.getDay()]})` : md(end);
  return `${md(start)}~${tail}`;
}

/** 구분별로 금주·차주를 나란히 놓은 표 줄: [{category, rows:[{a, b}]}]. 등록한 항목이 없는 구분은 뺀다. */
function hrTable_(hr) {
  const used = HR.CATEGORIES.concat(hr.thisWeek.concat(hr.nextWeek).map(x => x.category))
    .filter((c, i, all) => all.indexOf(c) === i)
    .filter(c => hr.thisWeek.concat(hr.nextWeek).some(x => x.category === c));
  return used.map(cat => {
    const a = hr.thisWeek.filter(x => x.category === cat);
    const b = hr.nextWeek.filter(x => x.category === cat);
    const n = Math.max(HR.MIN_ROWS, a.length, b.length);
    const rows = [];
    for (let i = 0; i < n; i++) rows.push({ a: a[i] || null, b: b[i] || null });
    return { category: cat, rows: rows };
  });
}

/** 등록·수정. entry: { id?, category, target, start, end, memo } — 주차는 start 날짜로 정한다 */
function apiSaveHr(entry) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  if (!me.name) throw new Error('[팀원] 시트에 등록된 사람만 인사현황을 등록할 수 있습니다.');

  const category = HR.CATEGORIES.indexOf(entry.category) >= 0 ? entry.category : '기타';
  const target = String(entry.target || '').trim();
  if (!target) throw new Error('대상 및 내용을 입력해 주세요.');
  const start = parseDue_(entry.start);
  const end = parseDue_(entry.end);
  if (!(start instanceof Date)) throw new Error('일자를 골라 주세요. 날짜에 맞는 주에 들어갑니다.');
  if (end && !(end instanceof Date)) throw new Error('종료일 형식이 올바르지 않습니다.');
  if (start instanceof Date && end instanceof Date && end < start) throw new Error('종료일이 시작일보다 빠릅니다.');
  const week = ymd(mondayOf(start)); // 날짜가 속한 주
  const memo = String(entry.memo || '').trim();

  const sh = ctx.ss.getSheetByName(HR.SHEET) || (setupHrSheet_(ctx.ss), ctx.ss.getSheetByName(HR.SHEET));
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  let row, oldEvent = '', oldRec = '', imported = false;
  try {
    const last = sh.getLastRow();
    const all = sh.getRange(1, 1, Math.max(last, 1), HCOL.SOURCE).getValues(); // 머리글까지 한 번에
    // 예전 시트에 캘린더 ID 칸 제목이 없으면 채운다
    if (!all[0][HCOL.EVENT - 1]) ensureHeader_(sh, HCOL.EVENT, '캘린더ID');
    if (!all[0][HCOL.REC_EVENT - 1]) ensureHeader_(sh, HCOL.REC_EVENT, '채용캘린더ID');
    const ids = all.slice(1);
    if (entry.id) {
      const idx = ids.findIndex(r => String(r[0]) === String(entry.id));
      if (idx < 0) throw new Error('항목을 찾을 수 없습니다.');
      if (!canEditHrRow_(me, ids[idx])) throw new Error('본인이 등록한 항목만 고칠 수 있습니다.');
      row = idx + 2;
      oldEvent = String(ids[idx][HCOL.EVENT - 1] || '');
      oldRec = String(ids[idx][HCOL.REC_EVENT - 1] || '');
      imported = hrImported_(ids[idx]);
      if (imported && HR_RECRUIT_CATS.indexOf(category) < 0) throw new Error('채용 캘린더에서 가져온 항목은 입사·인터뷰로만 둘 수 있습니다. 구분을 바꾸려면 채용 캘린더에서 제목을 고쳐 주세요.');
      sh.getRange(row, HCOL.WEEK, 1, 6).setValues([[week, category, target, start, end, memo]]);
    } else {
      const id = ids.reduce((m, r) => Math.max(m, Number(r[0]) || 0), 0) + 1;
      row = last + 1;
      sh.getRange(row, HCOL.WEEK).setNumberFormat('@');
      sh.getRange(row, 1, 1, HCOL.DELETED).setValues([[id, new Date(), me.name, week, category, target, start, end, memo, '']]);
    }
  } finally {
    lock.releaseLock();
  }
  // 팀 캘린더에도 같은 내용으로 (권한이 없으면 인사현황에만 저장)
  // 채용 캘린더에서 가져온 항목은 팀 캘린더에 새로 만들지 않는다 (팀 캘린더에 이미 같은 일정을 넣어 두는 경우가 많아 두 번 생기지 않게)
  // 인터뷰는 채용 캘린더에만 → 팀 캘린더 일정이 있었으면(예전 등록·구분 변경) 지운다
  let ev;
  if (HR_RECRUIT_ONLY.indexOf(category) >= 0) {
    if (oldEvent) { try { const old = getTeamCalendar_().getEventById(oldEvent); if (old) { old.deleteEvent(); bumpCalendar_(); } } catch (e) { /* 권한 없음 */ } }
    ev = { id: '' };
  } else {
    ev = imported && !oldEvent ? { id: '' } : hrEvent_(me, oldEvent, category, target, start, end, memo);
  }
  if (ev.id !== oldEvent) sh.getRange(row, HCOL.EVENT).setValue(ev.id);
  // 인터뷰·입사는 채용 캘린더에도 (채용 캘린더가 정해져 있을 때만, 권한이 없으면 조용히 건너뛴다)
  const rec = hrRecruitEvent_(ctx, me, oldRec, category, target, start, end, memo, imported);
  if (rec !== oldRec) sh.getRange(row, HCOL.REC_EVENT).setValue(rec);
  const warning = [ev.warning, ctx._recWarn].filter(Boolean).join(' ');
  return Object.assign(refreshHr_(ctx), warning ? { warning: warning } : {});
}

/** 인사현황 1건 → 팀 캘린더 종일 일정 "구분] 대상 및 내용". 이미 있으면 고친다. { id, warning } */
function hrEvent_(me, eventId, category, target, start, end, memo) {
  if (allowedMenus_(me).indexOf('calendar') < 0) return { id: eventId };
  const title = hrLabel_(category, target);
  const last = end instanceof Date ? end : start;
  const desc = [memo, `인사현황 (등록 ${me.name})`].filter(Boolean).join('\n');
  try {
    const cal = getTeamCalendar_();
    const ev = eventId ? cal.getEventById(eventId) : null;
    if (ev) {
      ev.setTitle(title);
      ev.setAllDayDates(start, addDays(last, 1));
      ev.setDescription(desc);
      bumpCalendar_();
      return { id: eventId };
    }
    const created = cal.createAllDayEvent(title, start, addDays(last, 1), { description: desc });
    bumpCalendar_();
    return { id: created.getId() };
  } catch (e) {
    return { id: eventId, warning: '팀 캘린더에 일정을 만들 권한이 없어 인사현황에만 저장했습니다.' };
  }
}

/** 인사현황 → 채용 캘린더 일정 (인터뷰·입사만). 구분이 바뀌어 대상이 아니면 지운다. 새 일정 ID(없으면 '') */
function hrRecruitEvent_(ctx, me, eventId, category, target, start, end, memo, imported) {
  if (!recruitCalendarId_(ctx.cfg)) return eventId;
  try {
    const cal = getRecruitCalendar_(ctx);
    const ev = eventId ? cal.getEventById(eventId) : null;
    // 캘린더에서 가져온 일정: 원래 제목 형식("** 인터뷰] …")·시간·메모는 그대로 두고, 바뀐 내용과 날짜만 고친다
    if (ev && imported) {
      const title = recruitRetitle_(ev.getTitle(), category, target);
      if (title !== ev.getTitle()) ev.setTitle(title);
      if (ev.isAllDayEvent()) {
        ev.setAllDayDates(start, addDays(end instanceof Date ? end : start, 1));
      } else {
        const s0 = ev.getStartTime(), e0 = ev.getEndTime();
        const s1 = new Date(start.getFullYear(), start.getMonth(), start.getDate(), s0.getHours(), s0.getMinutes());
        if (s1.getTime() !== s0.getTime()) ev.setTime(s1, new Date(s1.getTime() + (e0 - s0)));
      }
      bumpCalendar_();
      return eventId;
    }
    if (HR_RECRUIT_CATS.indexOf(category) < 0) {
      if (ev) { ev.deleteEvent(); bumpCalendar_(); }
      return '';
    }
    const title = hrLabel_(category, target);
    const last = end instanceof Date ? end : start;
    const desc = [memo, `인사현황 (등록 ${me.name})`].filter(Boolean).join('\n');
    if (ev) {
      ev.setTitle(title);
      ev.setAllDayDates(start, addDays(last, 1));
      ev.setDescription(desc);
      bumpCalendar_();
      return eventId;
    }
    const created = cal.createAllDayEvent(title, start, addDays(last, 1), { description: desc });
    bumpCalendar_();
    return created.getId();
  } catch (e) {
    // 채용 캘린더 권한이 없는 사람이 등록한 경우 등 → 인사현황·팀 캘린더에는 그대로 두고 알린다
    ctx._recWarn = /찾을 수 없|접근할 수 없/.test(String(e && e.message))
      ? '채용 캘린더를 찾을 수 없어 팀 캘린더에만 넣었습니다. 관리 → 설정의 채용 캘린더 ID와 공유를 확인해 주세요.'
      : '채용 캘린더에 일정을 넣을 권한이 없어 팀 캘린더에만 넣었습니다. 채용 캘린더를 "일정 변경" 권한으로 공유받아야 합니다.';
    return eventId;
  }
}

/** 본인 등록분 · 팀장 · 관리자. 채용 캘린더에서 가져온 항목은 채용담당도 */
function canEditHrRow_(me, r) {
  return r[HCOL.AUTHOR - 1] === me.name || me.isLeader || me.isAdmin || (hrImported_(r) && !!me.recruiter);
}

/** 채용 캘린더에서 가져온 줄인지 (출처 칸, 예전에는 등록자 칸이 "채용캘린더") */
function hrImported_(r) {
  return String(r[HCOL.SOURCE - 1] || '') === RECRUIT_AUTHOR || String(r[HCOL.AUTHOR - 1] || '') === RECRUIT_AUTHOR;
}

/**
 * 일정을 만든 사람의 구글 계정 기억: 만든 사람은 바뀌지 않으므로 6시간 캐시한다 (일정마다 조회가 느리다).
 * 이름이 아니라 계정을 기억해, 채용담당을 바꾸면 바로 반영된다.
 */
function creatorMemo_() {
  let map = {};
  try { map = JSON.parse(cacheGet_('recCreators') || '{}') || {}; } catch (e) { map = {}; }
  let dirty = false;
  return {
    get: id => map[id],
    set: (id, emails) => { map[id] = emails; dirty = true; },
    save: () => { if (dirty) putCache_('recCreators', map, 21600); },
  };
}

/** 채용담당이 만든 일정이면 그 사람 이름, 아니면 ''. 만든 사람을 못 읽으면 null (지운 것으로 보지 않도록) */
function recruitCreatorOf_(ev, ctx, memo) {
  const id = ev.getId();
  let emails = memo.get(id);
  if (!emails) {
    try { emails = (ev.getCreators() || []).map(x => String(x).toLowerCase()); } catch (e) { return null; }
    memo.set(id, emails);
  }
  const m = ctx.members.find(x => x.recruit && x.email && emails.indexOf(x.email.toLowerCase()) >= 0);
  return m ? m.name : '';
}

/* ---------- 채용 캘린더 → 인사현황 ----------
 * 채용담당이 채용 캘린더에 직접 넣은 입사·인터뷰(면접) 일정을 인사현황으로 가져온다. (등록자: 그 일정을 넣은 채용담당, 출처: "채용캘린더")
 *  - 채용담당이 아닌 사람이 넣은 일정은 가져오지 않는다 (구글 캘린더의 "만든 사람" 기준)
 *  - 제목이 "[입사] …", "[인터뷰] …", "… 면접 …"처럼 입사·인터뷰·면접이 들어간 일정만
 *  - 캘린더에서 날짜·제목을 고치면 따라 바뀌고, 지우면 인사현황에서도 지워진다
 *  - 웹앱에서 등록해 채용 캘린더로 보낸 항목은 날짜가 바뀐 것만 맞춘다
 * 채용담당이 앱을 열 때와 매시간 자동 실행 때 맞춘다.
 */
const RECRUIT_AUTHOR = '채용캘린더';
const RECRUIT_SYNC_DAYS = 90; // 이번 주 월요일부터 석 달

function recruitCategory_(title) {
  const t = String(title || '').replace(/^\s*[가-힣A-Za-z]{2,10}\)\s*/, '');
  const head = (/^\s*\[([^\]]+)\]/.exec(t) || [])[1] || '';
  const pick = s => /입사(?!지원|서류)/.test(s) ? '입사' : /인터뷰|면접/.test(s) ? '인터뷰' : '';
  return pick(head) || pick(t);
}

/**
 * 제목에서 구분 표시를 뺀 나머지 → 인사현황 "대상 및 내용"
 *  "정하은) [인터뷰] 경력직 후보 A" → "경력직 후보 A"
 *  "** 인터뷰] 경력직 후보 A" → "경력직 후보 A"  ( ']'만 붙인 형식, 앞의 기호는 버린다)
 *  "홍길동 입사] 재무팀" → "홍길동 재무팀"
 */
function recruitTarget_(title) {
  const t = String(title || '').trim();
  let s = t.replace(/^\s*[가-힣A-Za-z]{2,10}\)\s*/, '').replace(/^\s*\[[^\]]*\]\s*/, '');
  const m = /^([^\[\]]*?)\s*(?:입사|인터뷰|면접)\s*\]\s*(.*)$/.exec(s);
  if (m) s = [m[1].replace(/^[^0-9A-Za-z가-힣]+/, '').trim(), m[2].trim()].filter(Boolean).join(' ');
  return s.trim() || t;
}

function syncRecruitHr_(ctx) {
  if (!recruitCalendarId_(ctx.cfg)) return false;
  const from = ctx.thisWeek.monday, to = addDays(from, RECRUIT_SYNC_DAYS);
  let events;
  try { events = getRecruitCalendar_(ctx).getEvents(from, to); } catch (e) { return false; }
  const sh = ctx.ss.getSheetByName(HR.SHEET);
  const memo = creatorMemo_();
  const read = () => (sh && sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, HCOL.SOURCE).getValues() : []);
  // 잠그지 않고 먼저 따져 본다 (만든 사람 조회가 느려서) → 바뀐 게 없으면 시트를 잠그지 않는다
  const first = recruitHrPlan_(ctx, events, read(), from, to, memo);
  memo.save();
  if (!first.ops.length && !first.add.length) return false;

  const target = sh || (setupHrSheet_(ctx.ss), ctx.ss.getSheetByName(HR.SHEET));
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    ensureHeader_(target, HCOL.EVENT, '캘린더ID');
    ensureHeader_(target, HCOL.REC_EVENT, '채용캘린더ID');
    ensureHeader_(target, HCOL.SOURCE, '출처');
    // 그 사이 다른 사람이 고쳤을 수 있으니 잠근 뒤 다시 읽어 따진다 (만든 사람은 기억해 둔 것을 쓴다)
    const last = target.getLastRow();
    const plan = recruitHrPlan_(ctx, events, last >= 2 ? target.getRange(2, 1, last - 1, HCOL.SOURCE).getValues() : [], from, to, memo);
    plan.ops.forEach(op => target.getRange(op.row, op.col, 1, op.values.length).setValues([op.values]));
    if (plan.add.length) {
      target.getRange(last + 1, HCOL.WEEK, plan.add.length, 1).setNumberFormat('@');
      target.getRange(last + 1, 1, plan.add.length, HCOL.SOURCE).setValues(plan.add);
    }
    if (!plan.ops.length && !plan.add.length) return false;
  } finally {
    lock.releaseLock();
  }
  refreshHr_(ctx);
  return true;
}

/**
 * 채용 캘린더 일정 ↔ 인사현황 줄 비교 → 고칠 칸(ops: {row, col, values})과 새 줄(add)
 *  - 채용담당이 넣은 입사·인터뷰 일정만 (만든 사람을 못 읽은 일정은 이번엔 건드리지 않는다)
 *  - 캘린더에서 가져온 줄: 캘린더가 기준 / 웹앱에서 등록한 줄: 캘린더에서 날짜를 옮긴 것만 따라간다
 *  - 캘린더에서 지운 일정 → 가져온 줄도 지운다 (맞추는 기간 안의 것만)
 */
function recruitHrPlan_(ctx, events, rows, from, to, memo) {
  const day = d => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const hm = d => `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  const key = v => (v instanceof Date ? ymd(v) : '');
  const linked = {};
  rows.forEach((r, i) => {
    const id = String(r[HCOL.REC_EVENT - 1] || '');
    if (id && String(r[HCOL.DELETED - 1]).toUpperCase() !== 'Y') linked[id] = i;
  });
  let nextId = rows.reduce((m, r) => Math.max(m, Number(r[0]) || 0), 0);
  const seen = {};
  const ops = [], add = [];
  events.forEach(e => {
    const cat = recruitCategory_(e.getTitle());
    const id = e.getId();
    if (!cat || seen[id]) return; // 반복 일정은 첫 번만
    const i = linked[id];
    const r = i == null ? null : rows[i];
    const start = day(e.getStartTime());
    let end = e.isAllDayEvent() ? addDays(day(e.getEndTime()), -1) : day(e.getEndTime());
    if (end <= start) end = '';
    const week = ymd(mondayOf(start));
    const row = i + 2;
    if (r && !hrImported_(r)) {
      // 웹앱에서 등록한 항목: 캘린더에서 날짜를 옮긴 것만 따라간다 (만든 사람은 따지지 않는다)
      seen[id] = true;
      if (key(r[HCOL.START - 1]) !== ymd(start)) {
        ops.push({ row: row, col: HCOL.WEEK, values: [week] }, { row: row, col: HCOL.START, values: [start, end] });
      }
      return;
    }
    const creator = recruitCreatorOf_(e, ctx, memo);
    if (creator === null) { seen[id] = true; return; } // 못 읽음 → 이번엔 그대로 둔다
    if (!creator) return; // 채용담당이 넣은 일정만 (다른 사람이 넣은 것은 가져오지 않는다)
    seen[id] = true;
    const memoText = [e.isAllDayEvent() ? '' : `${hm(e.getStartTime())}~${hm(e.getEndTime())}`, e.getLocation()].filter(Boolean).join(' · ');
    const target = recruitTarget_(e.getTitle());
    if (!r) {
      add.push([String(++nextId), new Date(), creator, week, cat, target, start, end, memoText, '', '', id, RECRUIT_AUTHOR]);
      return;
    }
    // 캘린더에서 가져온 항목: 캘린더가 기준 (등록자 = 그 일정을 넣은 채용담당)
    if (r[HCOL.AUTHOR - 1] !== creator || String(r[HCOL.SOURCE - 1] || '') !== RECRUIT_AUTHOR) {
      ops.push({ row: row, col: HCOL.AUTHOR, values: [creator] }, { row: row, col: HCOL.SOURCE, values: [RECRUIT_AUTHOR] });
    }
    if (r[HCOL.CATEGORY - 1] !== cat || r[HCOL.TARGET - 1] !== target || key(r[HCOL.START - 1]) !== ymd(start)
      || key(r[HCOL.END - 1]) !== key(end) || String(r[HCOL.MEMO - 1] || '') !== memoText) {
      ops.push({ row: row, col: HCOL.WEEK, values: [week, cat, target, start, end, memoText] });
    }
  });
  rows.forEach((r, i) => {
    const id = String(r[HCOL.REC_EVENT - 1] || '');
    const st = r[HCOL.START - 1];
    if (!id || seen[id] || !hrImported_(r) || String(r[HCOL.DELETED - 1]).toUpperCase() === 'Y') return;
    if (!(st instanceof Date) || st < from || st >= to) return;
    ops.push({ row: i + 2, col: HCOL.DELETED, values: ['Y'] });
  });
  return { ops: ops, add: add };
}

/** 가져온 일정의 제목에서 "대상" 부분만 바꾼다. 형식을 알아볼 수 없으면 "구분] 대상" */
function recruitRetitle_(old, category, target) {
  const cur = recruitTarget_(old);
  if (cur === target) return old;
  const keep = old.lastIndexOf(cur) >= 0 && old.endsWith(cur) ? old.slice(0, old.length - cur.length) : '';
  const next = keep && /\S/.test(keep) ? (keep.endsWith(' ') || keep.endsWith(']') ? keep : keep + ' ') + target : '';
  // 새 제목에서도 같은 구분으로 읽혀야 다음 맞추기에서 사라지지 않는다
  return next && recruitCategory_(next) === category ? next.replace(/\]\S/, m => m[0] + ' ' + m[1]) : hrLabel_(category, target);
}

/* ---------- 팀 캘린더 → 인사현황 ----------
 * 웹앱 인사현황이 팀 캘린더에 만든 "구분] 대상" 일정을 구글 캘린더에서 고치면(제목·날짜) 인사현황도 따라간다.
 * 캘린더에서 지우면 인사현황에서도 지운다. 이번 주 월요일부터 석 달을 맞춘다.
 */
/** cal, events: 이미 읽은 팀 캘린더와 이번 주 월요일부터 석 달 일정 (없으면 여기서 읽는다) */
function syncTeamHr_(ctx, cal, events) {
  if (!teamCalendarSet_(ctx)) return false;
  const sh = ctx.ss.getSheetByName(HR.SHEET);
  if (!sh || sh.getLastRow() < 2) return false;
  const from = ctx.thisWeek.monday, to = addDays(from, RECRUIT_SYNC_DAYS);
  if (!cal || !events) {
    try { cal = getTeamCalendar_(); events = cal.getEvents(from, to); } catch (e) { return false; }
  }
  const byId = {};
  events.forEach(e => { byId[e.getId()] = e; });
  const key = v => (v instanceof Date ? ymd(v) : '');
  const width = Math.max(HCOL.EVENT, Math.min(HCOL.SOURCE, sh.getLastColumn()));
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  const changes = [];
  rows.forEach((r, i) => {
    const id = String(r[HCOL.EVENT - 1] || '');
    if (!id || String(r[HCOL.DELETED - 1]).toUpperCase() === 'Y') return;
    const st = r[HCOL.START - 1];
    // 예전에 팀 캘린더에도 넣었던 인터뷰 → 팀 캘린더에서 빼고 채용 캘린더에만 둔다
    if (HR_RECRUIT_ONLY.indexOf(String(r[HCOL.CATEGORY - 1])) >= 0) { changes.push({ row: i + 2, r: r, teamOff: id }); return; }
    let ev = byId[id];
    if (!ev) {
      if (!(st instanceof Date) || st < from || st >= to) return; // 읽은 범위 밖은 건드리지 않는다
      try { ev = cal.getEventById(id); } catch (e) { ev = null; } // 범위 밖으로 옮겼는지 확인
      // 읽은 범위 안에 있다면 getEvents에 나왔어야 한다 → 안 나왔으면 지운 일정으로 본다
      try { if (ev && ev.getStartTime() >= from && ev.getStartTime() < to) ev = null; } catch (e) { ev = null; }
      if (!ev) { changes.push({ row: i + 2, del: true, r: r }); return; }
    }
    const title = String(ev.getTitle() || '').trim();
    const m = /^\s*\[?\s*([가-힣]+)\s*\]\s*(.*)$/.exec(title); // "입사] 대상" · 예전 "[입사] 대상"
    const category = m && HR.CATEGORIES.indexOf(m[1].trim()) >= 0 ? m[1].trim() : String(r[HCOL.CATEGORY - 1]);
    const target = (m ? m[2] : title).trim() || String(r[HCOL.TARGET - 1]);
    const allDay = ev.isAllDayEvent();
    const start = allDay ? ev.getAllDayStartDate() : startOfDay_(ev.getStartTime());
    let end = allDay ? addDays(ev.getAllDayEndDate(), -1) : startOfDay_(ev.getEndTime());
    if (end <= start) end = '';
    if (String(r[HCOL.CATEGORY - 1]) !== category || String(r[HCOL.TARGET - 1]) !== target
      || key(st) !== ymd(start) || key(r[HCOL.END - 1]) !== key(end)) {
      changes.push({ row: i + 2, r: r, category: category, target: target, start: start, end: end });
    }
  });
  if (!changes.length) return false;

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    changes.forEach(c => {
      const rec = String(c.r[HCOL.REC_EVENT - 1] || '');
      const author = String(c.r[HCOL.AUTHOR - 1] || '');
      if (c.teamOff) {
        try { const ev = byId[c.teamOff] || cal.getEventById(c.teamOff); if (ev) ev.deleteEvent(); } catch (e) { return; } // 권한 없으면 다음에
        sh.getRange(c.row, HCOL.EVENT).setValue('');
        if (!rec) {
          const st = c.r[HCOL.START - 1], en = c.r[HCOL.END - 1];
          const next = hrRecruitEvent_(ctx, { name: author }, '', String(c.r[HCOL.CATEGORY - 1]), String(c.r[HCOL.TARGET - 1]), st, en instanceof Date ? en : '', String(c.r[HCOL.MEMO - 1] || ''), false);
          if (next) sh.getRange(c.row, HCOL.REC_EVENT).setValue(next);
        }
        return;
      }
      if (c.del) {
        sh.getRange(c.row, HCOL.DELETED).setValue('Y');
        if (rec && recruitCalendarId_(ctx.cfg)) {
          try { const ev = getRecruitCalendar_(ctx).getEventById(rec); if (ev) ev.deleteEvent(); } catch (e) { /* 권한 없음 */ }
        }
        return;
      }
      sh.getRange(c.row, HCOL.WEEK, 1, 5).setValues([[ymd(mondayOf(c.start)), c.category, c.target, c.start, c.end]]);
      // 채용 캘린더에도 같이 걸려 있으면 그쪽도 맞춘다 (서로 되돌리지 않도록)
      if (rec || HR_RECRUIT_CATS.indexOf(c.category) >= 0) {
        const next = hrRecruitEvent_(ctx, { name: author }, rec, c.category, c.target, c.start, c.end instanceof Date ? c.end : '', String(c.r[HCOL.MEMO - 1] || ''), hrImported_(c.r));
        if (next !== rec && sh.getLastColumn() >= HCOL.EVENT) sh.getRange(c.row, HCOL.REC_EVENT).setValue(next);
      }
    });
  } finally {
    lock.releaseLock();
  }
  bumpCalendar_();
  refreshHr_(ctx);
  return true;
}

/** 인사현황 일정 제목 — 팀 양식 "입사] 대상" */
function hrLabel_(category, target) {
  return `${category}] ${target}`;
}

function apiDeleteHr(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  const sh = ctx.ss.getSheetByName(HR.SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('항목을 찾을 수 없습니다.');
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, HCOL.SOURCE).getValues();
  const idx = rows.findIndex(r => String(r[0]) === String(id));
  if (idx < 0) throw new Error('항목을 찾을 수 없습니다.');
  if (!canEditHrRow_(me, rows[idx])) throw new Error('본인이 등록한 항목만 삭제할 수 있습니다.');
  sh.getRange(idx + 2, HCOL.DELETED).setValue('Y');
  // 팀 캘린더 일정도 지운다 (일정 ID는 위에서 읽은 줄에 있다)
  const eventId = String(rows[idx][HCOL.EVENT - 1] || '');
  if (eventId) {
    try {
      const ev = getTeamCalendar_().getEventById(eventId);
      if (ev) { ev.deleteEvent(); bumpCalendar_(); }
    } catch (e) { /* 캘린더 권한이 없으면 인사현황에서만 지운다 */ }
  }
  const recId = String(rows[idx][HCOL.REC_EVENT - 1] || '');
  if (recId && recruitCalendarId_(ctx.cfg)) {
    try {
      const ev = getRecruitCalendar_(ctx).getEventById(recId);
      if (ev) { ev.deleteEvent(); bumpCalendar_(); }
    } catch (e) { /* 권한 없음 */ }
  }
  return refreshHr_(ctx);
}

function refreshHr_(ctx) {
  const hr = readHr_(ctx);
  putCache_(CK.hr(ctx), hr);
  return { hr: hr };
}

/** 주간보고 시트 아래에 인사현황 표를 붙인다. 표가 끝난 다음 행 번호를 돌려준다. */
function writeHrTable_(sh, ctx, top, table) {
  table = table || hrTable_(readHr_(ctx));
  sh.getRange(top, 1).setValue('■ 인사 현황').setFontSize(12).setFontWeight('bold');
  const h = top + 1;
  sh.getRange(h, 1, 2, 6).setValues([
    ['구 분', ctx.thisWeek.label, '', ctx.nextWeek.label, '', '비고'],
    ['', '대상 및 내용', '일자/기간', '대상 및 내용', '발령일', ''],
  ]);
  ['A', 'F'].forEach(c => sh.getRange(`${c}${h}:${c}${h + 1}`).merge());
  sh.getRange(h, 2, 1, 2).merge();
  sh.getRange(h, 4, 1, 2).merge();
  sh.getRange(h, 1, 2, 6).setBackground('#efefef').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  const values = [];
  const blocks = [];
  let row = h + 2;
  table.forEach(t => {
    t.rows.forEach((r, i) => values.push([
      i === 0 ? t.category : '',
      r.a ? r.a.target : '', r.a ? r.a.when : '',
      r.b ? r.b.target : '', r.b ? r.b.when : '',
      [r.a && r.a.memo, r.b && r.b.memo].filter(Boolean).join(' / '),
    ]));
    blocks.push({ row: row, n: t.rows.length });
    row += t.rows.length;
  });
  if (!values.length) {
    values.push(['', '이번 주·다음 주에 등록된 인사현황이 없습니다.', '', '', '', '']);
    row++;
  }
  sh.getRange(h + 2, 1, values.length, 6).setNumberFormat('@').setValues(values)
    .setVerticalAlignment('middle').setWrap(true);
  [3, 5].forEach(c => sh.getRange(h + 2, c, values.length, 1).setHorizontalAlignment('center'));
  blocks.forEach(b => sh.getRange(b.row, 1, b.n, 1).merge().setHorizontalAlignment('center').setFontWeight('bold'));
  sh.getRange(h, 1, 2 + values.length, 6)
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  blocks.forEach(b => sh.getRange(b.row, 1, b.n, 6)
    .setBorder(true, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM));
  return row;
}

/* ---------- 채용 담당자 안내 메일 (매시간 자동 실행에서) ----------
 *  - 입사: 입사일 + 70일이 되는 날 → 수습평가 안내
 *  - 인터뷰: 인터뷰 전날 → 내일 인터뷰 안내
 * 받는 사람: [팀원] 시트 "채용담당(Y)" — 알림메일(회사 메일) 칸이 있으면 그 주소로.
 * 같은 항목·같은 날짜로는 한 번만 보낸다 (날짜를 고치면 새 날짜 기준으로 다시 보낸다).
 */
const HR_MAIL = {
  PROBATION_DAYS: 70,
  HOUR: 9,      // 오전 9시 이후 첫 자동 실행 때 보낸다
  LATE_DAYS: 3, // 그날 못 보냈으면 3일 안에는 보낸다 (기능을 켜기 전 지난 입사자에게 한꺼번에 가지 않도록)
};

function hrMailCheck_(ctx, now) {
  now = now || new Date();
  if (now.getHours() < HR_MAIL.HOUR) return [];
  const off = mailOffMap_();
  const to = ctx.members.filter(m => m.recruit && wantsMail_(m, 'recruit', off)).map(mailTo_).filter(Boolean);
  if (!to.length) return [];
  const rows = hrRows_(ctx);
  if (!rows.length) return [];
  const today = startOfDay_(now);
  const props = PropertiesService.getDocumentProperties();
  const team = ctx.cfg[CFG.TEAM] || '';
  const url = ScriptApp.getService().getUrl() || ctx.ss.getUrl();
  const md = d => `${d.getMonth() + 1}/${d.getDate()}(${DAY_KO[d.getDay()]})`;
  const sent = [];

  rows.forEach(r => {
    const id = String(r[0]).trim();
    const cat = String(r[HCOL.CATEGORY - 1]).trim();
    const start = r[HCOL.START - 1];
    if (!id || String(r[HCOL.DELETED - 1]).toUpperCase() === 'Y' || !(start instanceof Date)) return;
    const target = String(r[HCOL.TARGET - 1]).trim();
    const memo = String(r[HCOL.MEMO - 1] || '').trim();
    const t = htmlEsc_(target), m = htmlEsc_(memo); // 메일 본문(HTML)에 그대로 넣지 않는다
    const day = startOfDay_(start);

    let due = null, mail = null;
    if (cat === '입사') {
      due = addDays(day, HR_MAIL.PROBATION_DAYS);
      mail = {
        subject: `[${team}] 수습평가 안내 - ${target} (입사 ${HR_MAIL.PROBATION_DAYS}일)`,
        htmlBody: `채용 담당자님, 아래 입사자가 입사 ${HR_MAIL.PROBATION_DAYS}일이 되었습니다. 수습평가 진행을 준비해 주세요.<br><br>` +
          `· 대상: <b>${t}</b><br>· 입사일: ${md(day)}<br>· 입사 ${HR_MAIL.PROBATION_DAYS}일: ${md(due)}<br>` +
          (memo ? `· 비고: ${m}<br>` : '') + `<br><a href="${url}">업무관리 열기</a>`,
      };
    } else if (cat === '인터뷰') {
      due = addDays(day, -1);
      mail = {
        subject: `[${team}] 내일 인터뷰 안내 - ${target} (${md(day)})`,
        htmlBody: `채용 담당자님, 내일 인터뷰 일정이 있습니다.<br><br>` +
          `· 내용: <b>${t}</b><br>· 일자: ${hrPeriod_(start, r[HCOL.END - 1])}<br>` +
          (memo ? `· 비고: ${m}<br>` : '') + `<br><a href="${url}">업무관리 열기</a>`,
      };
    } else return;

    if (today < due || today > addDays(due, cat === '인터뷰' ? 0 : HR_MAIL.LATE_DAYS)) return; // 인터뷰는 전날에만
    const key = `HRMAIL:${cat}:${id}:${ymd(day)}`;
    if (props.getProperty(key)) return;
    try {
      MailApp.sendEmail(Object.assign({ to: to.join(',') }, mail));
      props.setProperty(key, ymd(today));
      sent.push(`${cat} ${target}`);
    } catch (e) { /* 메일 한도 등 → 다음 실행 때 다시 */ }
  });
  return sent;
}

// ===================================================================
// Minutes.gs
// ===================================================================

/**
 * 회의록 (주간업무보고 > 회의록 탭)
 *
 * [회의록]  번호 | 일자 | 시간 | 장소 | 참석자 | 방향성 | 항목(JSON) | 수정자 | 수정일시 | 삭제(Y)
 * 항목: [{ cat: 구분, sub: 세부, content: 내용, owner: 담당(여러 명은 쉼표), due: 기한(yyyy-mm-dd / - / 직접 입력), status: 진행상태 }]
 * 새 회의록은 지난 회의록을 이어받아 시작한다 (완료한 항목은 빼고).
 */

const MINUTES = {
  SHEET: '회의록',
  STATUS: ['진행예정', '진행중', '완료', '보류', '-'],
  MAX_JSON: 45000, // 시트 한 칸은 5만 자까지
};

const MCOL = { ID: 1, DATE: 2, TIME: 3, PLACE: 4, ATTEND: 5, VISION: 6, ITEMS: 7, EDITOR: 8, UPDATED: 9, DELETED: 10 };

function setupMinutesSheet_(ss) {
  if (ss.getSheetByName(MINUTES.SHEET)) return ss.getSheetByName(MINUTES.SHEET);
  const sh = ss.insertSheet(MINUTES.SHEET);
  sh.getRange(1, 1, 1, MCOL.DELETED).setValues([['번호', '일자', '시간', '장소', '참석자', '방향성', '항목(JSON)', '수정자', '수정일시', '삭제(Y)']]);
  styleHeader_(sh.getRange(1, 1, 1, MCOL.DELETED));
  sh.getRange('B2:C').setNumberFormat('@');
  sh.getRange('I2:I').setNumberFormat('yyyy-mm-dd hh:mm');
  [60, 100, 70, 140, 200, 300, 400, 80, 130, 70].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  return sh;
}

const minutesOrder_ = (a, b) => b.date.localeCompare(a.date) || Number(b.id) - Number(a.id) || 0;

/** 회의록 목록 (최근 회의가 앞) */
function readMinutes_(ss) {
  const sh = ss.getSheetByName(MINUTES.SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, MCOL.DELETED).getValues()
    .filter(r => String(r[0]).trim() && String(r[MCOL.DELETED - 1]).toUpperCase() !== 'Y')
    .map(r => {
      let items = [];
      try { items = JSON.parse(String(r[MCOL.ITEMS - 1] || '[]')); } catch (e) { items = []; }
      const d = r[MCOL.DATE - 1];
      return {
        id: String(r[0]),
        date: d instanceof Date ? ymd(d) : String(d),
        time: String(r[MCOL.TIME - 1] || ''),
        place: String(r[MCOL.PLACE - 1] || ''),
        attendees: String(r[MCOL.ATTEND - 1] || ''),
        vision: String(r[MCOL.VISION - 1] || ''),
        items: Array.isArray(items) ? items : [],
        editor: String(r[MCOL.EDITOR - 1] || ''),
        updated: r[MCOL.UPDATED - 1] instanceof Date ? fmt(r[MCOL.UPDATED - 1], 'yyyy-MM-dd HH:mm') : '',
      };
    })
    .sort(minutesOrder_);
}

/** 저장(새로 만들기·고치기). m: { id?, date, time, place, attendees, vision, items } */
function apiSaveMinutes(m) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  if (!me.name) throw new Error('[팀원] 시트에 등록된 사람만 회의록을 쓸 수 있습니다.');
  const date = String(m.date || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('회의 일자를 골라 주세요.');
  const clean = v => String(v == null ? '' : v).trim();
  const items = (m.items || []).map(x => ({
    cat: clean(x.cat), sub: clean(x.sub), content: clean(x.content), owner: clean(x.owner), due: clean(x.due),
    status: MINUTES.STATUS.indexOf(clean(x.status)) >= 0 ? clean(x.status) : '진행중',
  })).filter(x => x.cat || x.sub || x.content);
  const json = JSON.stringify(items);
  if (json.length > MINUTES.MAX_JSON) throw new Error('항목이 너무 많습니다. 끝난 항목을 정리하거나 회의록을 나눠 주세요.');
  const now = new Date();
  const row = [date, clean(m.time), clean(m.place), clean(m.attendees), clean(m.vision), json, me.name, now, ''];

  const sh = setupMinutesSheet_(ctx.ss);
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  let id = clean(m.id);
  try {
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const idx = id ? ids.indexOf(id) : -1;
    if (id && idx < 0) throw new Error('회의록을 찾을 수 없습니다. 다른 사람이 지웠을 수 있습니다.');
    if (idx >= 0) {
      sh.getRange(idx + 2, MCOL.DATE, 1, row.length).setValues([row]);
    } else {
      id = String(ids.reduce((mx, v) => Math.max(mx, Number(v) || 0), 0) + 1);
      sh.getRange(last + 1, MCOL.DATE, 1, 2).setNumberFormat('@');
      sh.getRange(last + 1, 1, 1, row.length + 1).setValues([[id].concat(row)]);
    }
    // 시트 전체를 다시 읽지 않고 캐시의 한 건만 고친다 (readMinutes_ 와 같은 모양으로)
    const saved = { id: id, date: date, time: row[1], place: row[2], attendees: row[3], vision: row[4], items: items, editor: me.name, updated: fmt(now, 'yyyy-MM-dd HH:mm') };
    return Object.assign(patchMinutes_(ctx.ss, saved, null), { savedId: id });
  } finally {
    lock.releaseLock();
  }
}

/** 삭제: 쓴 사람(마지막 수정자)·팀장·관리자 */
function apiDeleteMinutes(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  const sh = ctx.ss.getSheetByName(MINUTES.SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('회의록을 찾을 수 없습니다.');
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, MCOL.EDITOR).getValues();
  const idx = rows.findIndex(r => String(r[0]) === String(id));
  if (idx < 0) throw new Error('회의록을 찾을 수 없습니다.');
  if (rows[idx][MCOL.EDITOR - 1] !== me.name && !me.isLeader && !me.isAdmin) throw new Error('쓴 사람이나 팀장·관리자만 지울 수 있습니다.');
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    sh.getRange(idx + 2, MCOL.DELETED).setValue('Y');
    return patchMinutes_(ctx.ss, null, String(id));
  } finally {
    lock.releaseLock();
  }
}

/**
 * 저장·삭제한 한 건만 캐시 목록에 고쳐 넣는다 (잠금 안에서 부른다. 캐시가 비었으면 시트를 새로 읽는다).
 * 화면에는 바뀐 한 건과 캐시 지문(고치기 전·후)만 보낸다 → 화면이 가진 지문이 '전'과 같으면 '후'로 맞춰
 * 다음 자동 갱신 때 회의록 전체를 다시 받지 않는다.
 */
function patchMinutes_(ss, put, removeId) {
  let text = null, list = null;
  try { text = cacheGet_(CK.minutes); list = text ? JSON.parse(text) : null; } catch (e) { list = null; }
  const before = list ? digest_(text) : '';
  if (list) {
    const id = put ? put.id : removeId;
    list = list.filter(x => x.id !== id);
    if (put) list.push(put);
    list.sort(minutesOrder_);
  } else {
    list = readMinutes_(ss);
  }
  putCache_(CK.minutes, list);
  return { minutesPatch: put ? { put: put } : { remove: removeId }, minutesVer: { before: before, after: cacheVer_(CK.minutes) } };
}

/**
 * 주차를 넘길 때(월요일 아침 자동 실행): 가장 최근 회의록을 이어받아 새 주 회의록을 만든다.
 *  - 완료한 항목은 빼고 진행중·진행예정·보류 등은 그대로 넘긴다 (일시·장소·참석자·방향성도 이어받는다)
 *  - 회의 요일은 지난 회의록과 같게 (지난 회의가 화요일이면 새 주 화요일)
 *  - 그 주 회의록이 이미 있으면(직접 만들었거나 다시 실행) 만들지 않는다
 * 주차 넘기기가 이미 잠금을 잡고 부르므로 여기서는 잠그지 않는다.
 */
function carryMinutes_(ctx) {
  const ss = ctx.ss;
  const list = readMinutes_(ss);
  if (!list.length) return null;
  const mon = ctx.thisWeek.monday, to = ymd(addDays(mon, 6));
  const last = list[0];
  const ld = dateOfKey_(last.date);
  if (!ld) return null;
  // 다음 회의 날: 이번 주의 같은 요일, 이미 지났으면(회의 다음 날 주차를 넘긴 경우) 그다음 주
  let md = addDays(mon, (ld.getDay() + 6) % 7);
  const today = new Date(); today.setHours(0, 0, 0, 0);
  if (md < today) md = addDays(md, 7);
  const date = ymd(md);
  if (last.date >= date) return null; // 그 회의(또는 그 뒤) 회의록이 이미 있다
  const items = (last.items || []).filter(x => x.status !== '완료');
  const json = JSON.stringify(items);
  if (json.length > MINUTES.MAX_JSON) return null;
  const sh = setupMinutesSheet_(ss);
  const lastRow = sh.getLastRow();
  const ids = lastRow >= 2 ? sh.getRange(2, 1, lastRow - 1, 1).getValues().map(r => Number(r[0]) || 0) : [];
  const id = String(ids.reduce((mx, v) => Math.max(mx, v), 0) + 1);
  sh.getRange(lastRow + 1, MCOL.DATE, 1, 2).setNumberFormat('@');
  sh.getRange(lastRow + 1, 1, 1, MCOL.DELETED).setValues([[id, date, last.time, last.place, last.attendees, last.vision, json, '자동 이월', new Date(), '']]);
  refreshMinutes_(ss);
  return { id: id, date: date, items: items.length, from: last.date, to: to };
}

/** 가장 최근 회의록의 날짜가 지났으면 다음 회의 회의록을 만든다 (회의 다음 날 아침, 매시간 점검에서) */
function carryMinutesIfDue_(now) {
  const ctx = getContext();
  const list = cached_(CK.minutes, () => readMinutes_(ctx.ss)); // 매시간 점검: 캐시로 보고, 만들 때만 시트를 읽는다
  if (!list.length || list[0].date >= ymd(now)) return null; // 아직 회의 전(오늘 회의 포함)이거나 다음 회의록이 이미 있다
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    return carryMinutes_(ctx);
  } finally {
    lock.releaseLock();
  }
}

function refreshMinutes_(ss) {
  const list = readMinutes_(ss);
  putCache_(CK.minutes, list);
  return { minutes: list };
}

// ===================================================================
// Leave.gs
// ===================================================================

/**
 * 휴가·근태 → 주간보고 "휴무계획/특이사항" 자동 반영
 *
 * [휴가]  번호 | 등록일시 | 이름 | 종류 | 시작일 | 종료일 | 메모 | 캘린더 일정ID | 출처(웹앱/캘린더) | 삭제(Y)
 *
 * - 웹앱 일정 메뉴에서 휴가를 등록하면 이 시트에 기록하고 팀 캘린더에도 "[연차] 이름" 일정을 만든다.
 * - 구글 캘린더에 직접 "김민지 연차"처럼 넣은 일정도 (제목에 팀원 이름 + 휴가 단어) 자동으로 가져온다.
 *   일정 메뉴를 열 때와 매시간 자동 실행 때 맞춘다.
 * - 이번 주·다음 주에 걸친 휴가는 그 팀원의 휴무계획/특이사항에 "10/2(금) 연차"처럼 자동으로 붙는다.
 */

const LEAVE = {
  SHEET: '휴가',
  TYPES: ['연차', '오전반차', '오후반차', '오전반반차', '오후반반차', '정기휴가', '경조휴가', '대체휴무', '출장', '교육', '기타'],
  // 캘린더 일정 제목에서 휴가로 볼 단어 (긴 것부터)
  WORDS: /(오전반반차|오후반반차|반반차|오전반차|오후반차|반차|정기휴가|경조휴가|하계휴가|여름휴가|대체휴무|연차|휴가|휴무)/,
  // 이 단어들은 제목 맨 앞 "출장] 정호"처럼 태그로 쓸 때만 휴가로 본다 (본문에 흔히 나오는 말이라)
  TAG_ONLY: ['출장', '교육', '기타'],
};

/** 기타 휴무는 제목에 사유를 붙인다: "기타] 정호 (UFO 대체)" — 메모 첫 줄 */
function leaveReason_(type, memo) {
  if (type !== '기타') return '';
  return String(memo || '').split('\n')[0].replace(/[()]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 30);
}

/** 기타] 제목의 괄호 사유는 이름 찾기에서 뺀다 ("기타] 정호 (하은 대신 근무)" → 하은은 휴가 아님) */
function leaveNameZone_(title) {
  const t = String(title || '');
  return /^\s*\[?\s*기타\s*\]/.test(t) ? t.replace(/\([^)]*\)\s*$/, '') : t;
}

/** 웹앱에서 등록·수정한 휴가 일정은 토마토색 (구글 캘린더 색 11) */
function tomato_(ev) {
  try { ev.setColor(CalendarApp.EventColor.RED); } catch (e) { /* 색은 못 바꿔도 일정은 그대로 */ }
}

/** 제목에서 휴가 종류 단어 → match 결과처럼 [전체, 단어] (없으면 null) */
function leaveWord_(title) {
  const t = String(title || '');
  const w = t.match(LEAVE.WORDS);
  if (w) return w;
  const tag = t.match(/^\s*\[?\s*([가-힣]+)\s*\]/);
  return tag && LEAVE.TAG_ONLY.indexOf(tag[1]) >= 0 ? [tag[1], tag[1]] : null;
}

const LCOL = { ID: 1, DATE: 2, NAME: 3, TYPE: 4, START: 5, END: 6, MEMO: 7, EVENT: 8, SOURCE: 9, DELETED: 10, REC_EVENT: 11 };

function setupLeaveSheet_(ss) {
  if (ss.getSheetByName(LEAVE.SHEET)) return ss.getSheetByName(LEAVE.SHEET);
  const sh = ss.insertSheet(LEAVE.SHEET);
  sh.getRange(1, 1, 1, LCOL.DELETED).setValues([['번호', '등록일시', '이름', '종류', '시작일', '종료일', '메모', '캘린더 일정ID', '출처', '삭제(Y)']]);
  styleHeader_(sh.getRange(1, 1, 1, LCOL.DELETED));
  sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange('E2:F').setNumberFormat('yyyy-mm-dd (ddd)');
  [60, 130, 80, 80, 120, 120, 200, 160, 70, 70].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  return sh;
}

function leaveRows_(sh) {
  return sh && sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, LCOL.REC_EVENT).getValues() : [];
}

/** 이번 주 월요일 ~ 다다음 주 일요일에 걸친 휴가 (요청 안에서 한 번만 읽는다) */
function leavesOf_(ctx) {
  if (ctx._leaves) return ctx._leaves;
  const from = ctx.thisWeek.monday, to = addDays(ctx.afterWeek.monday, 6);
  ctx._leaves = leaveRows_(ctx.ss.getSheetByName(LEAVE.SHEET))
    .filter(r => String(r[0]) && String(r[LCOL.DELETED - 1]).toUpperCase() !== 'Y'
      && r[LCOL.START - 1] instanceof Date)
    .map(r => {
      const start = r[LCOL.START - 1];
      const end = r[LCOL.END - 1] instanceof Date && r[LCOL.END - 1] >= start ? r[LCOL.END - 1] : start;
      return {
        id: String(r[0]),
        name: String(r[LCOL.NAME - 1]).trim(),
        type: String(r[LCOL.TYPE - 1]).trim(),
        start: start,
        end: end,
        memo: String(r[LCOL.MEMO - 1] || '').trim(),
        source: String(r[LCOL.SOURCE - 1] || ''),
      };
    })
    .filter(l => l.end >= from && l.start <= to)
    .sort((a, b) => a.start - b.start);
  return ctx._leaves;
}

/** 그 사람의 휴가 중 monday 주 ~ (monday+weeks주) 에 걸친 것 → 화면용 */
function memberLeaves_(ctx, name, monday, weeks) {
  const to = addDays(monday, 7 * weeks - 1);
  return leavesOf_(ctx)
    .filter(l => l.name === name && l.end >= monday && l.start <= to)
    .map(l => ({
      id: l.id,
      type: l.type,
      start: ymd(l.start),
      end: ymd(l.end),
      source: l.source,
      text: leaveText_(l),
    }));
}

/** "10/2(금) 연차" · "9/30(수)~10/7(수) 정기휴가" */
function leaveText_(l) {
  return `${hrPeriod_(l.start, l.end)} ${l.type}${l.memo ? `(${l.memo})` : ''}`;
}

/** 자동 휴가 문구 + 직접 쓴 특이사항 (같은 내용을 이미 적었으면 한 번만) */
function combineNote_(leaves, note) {
  const n = String(note || '').trim();
  const auto = (leaves || []).map(l => l.text).filter(t => n.indexOf(t) < 0);
  // 휴무 일정(쉼표로 이어서) 한 줄, 직접 쓴 특이사항은 다음 줄에
  return [auto.join(', '), n].filter(Boolean).join('\n');
}

/* ---------- 등록 / 삭제 ---------- */

/** leave: { type, start:'yyyy-mm-dd', end, memo } */
function apiAddLeave(leave) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  if (!me.name) throw new Error('[팀원] 시트에 등록된 사람만 휴가를 등록할 수 있습니다.');

  const type = LEAVE.TYPES.indexOf(leave.type) >= 0 ? leave.type : '기타';
  const start = parseDue_(leave.start);
  const end = leave.end ? parseDue_(leave.end) : start;
  if (!(start instanceof Date)) throw new Error('시작일을 골라 주세요.');
  if (!(end instanceof Date)) throw new Error('종료일 형식이 올바르지 않습니다.');
  if (end < start) throw new Error('종료일이 시작일보다 빠릅니다.');
  const memo = String(leave.memo || '').trim();

  // 팀 캘린더에도 종일 일정으로 만든다 (권한이 없으면 주간보고에만 반영)
  let eventId = '', warning = '';
  if (allowedMenus_(me).indexOf('calendar') >= 0) {
    try {
      const ev = getTeamCalendar_().createAllDayEvent(leaveEventTitle_(type, shortName_(me.name, ctx.members.map(m => m.name)), memo), start, addDays(end, 1),
        { description: [memo, `등록: ${me.name} (업무관리 웹앱)`].filter(Boolean).join('\n') });
      eventId = ev.getId();
      tomato_(ev);
    } catch (e) {
      warning = '팀 캘린더에 일정을 만들 권한이 없어 주간보고에만 반영했습니다.';
    }
  }
  // 채용담당은 채용 캘린더에도 같이 넣는다
  let recEventId = '';
  if (me.recruiter && canRecruitCal_(ctx, me)) { // 채용담당 본인 휴가만 (팀장 휴가는 팀 캘린더에만)
    try {
      recEventId = getRecruitCalendar_(ctx).createAllDayEvent(leaveEventTitle_(type, shortName_(me.name, ctx.members.map(m => m.name)), memo), start, addDays(end, 1),
        { description: [memo, `등록: ${me.name} (업무관리 웹앱)`].filter(Boolean).join('\n') });
      tomato_(recEventId);
      recEventId = recEventId.getId();
    } catch (e) {
      warning = warning || '팀 캘린더에는 넣었지만 채용 캘린더에는 권한이 없어 넣지 못했습니다.';
    }
  }

  const sh = setupLeaveSheet_(ctx.ss);
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    if (recEventId) ensureHeader_(sh, LCOL.REC_EVENT, '채용캘린더 일정ID');
    sh.getRange(sh.getLastRow() + 1, 1, 1, LCOL.REC_EVENT)
      .setValues([[nextLeaveId_(sh), new Date(), me.name, type, start, end, memo, eventId, '웹앱', '', recEventId]]);
  } finally {
    lock.releaseLock();
  }
  ctx._leaves = null;
  if (eventId) bumpCalendar_();
  return Object.assign(leavePatch_(ctx, me.name), { warning: warning });
}

function apiDeleteLeave(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  const sh = ctx.ss.getSheetByName(LEAVE.SHEET);
  const rows = leaveRows_(sh);
  const idx = rows.findIndex(r => String(r[0]) === String(id));
  if (idx < 0) throw new Error('휴가를 찾을 수 없습니다.');
  const name = String(rows[idx][LCOL.NAME - 1]).trim();
  if (name !== me.name && !me.isAdmin) throw new Error('본인 휴가만 지울 수 있습니다.'); // 다른 사람 휴가는 관리자만 (팀장도 본인 것만)

  sh.getRange(idx + 2, LCOL.DELETED).setValue('Y');
  const eventId = String(rows[idx][LCOL.EVENT - 1] || '');
  // 여러 명이 같이 적힌 일정("…#이름")은 이 사람 휴가만 지우고 캘린더 일정은 그대로 둔다
  if (eventId && eventId.indexOf('#') < 0) {
    try {
      const fromRecruit = String(rows[idx][LCOL.SOURCE - 1]) === RECRUIT_LEAVE_SOURCE;
      const ev = (fromRecruit ? getRecruitCalendar_(ctx) : getTeamCalendar_()).getEventById(eventId);
      if (ev) { ev.deleteEvent(); bumpCalendar_(); }
    } catch (e) { /* 캘린더 권한이 없으면 시트에서만 지운다 */ }
  }
  dropRecruitLeaveEvent_(ctx, rows[idx][LCOL.REC_EVENT - 1]);
  ctx._leaves = null;
  return leavePatch_(ctx, name);
}

/**
 * 일정 화면에서 휴가 일정을 지운다. [휴가]에 그 일정으로 등록된 휴가가 있으면 휴가째 지우고(주간보고에서도 빠짐),
 * 캘린더에만 있던 휴가 일정이면 캘린더에서 지운다. 본인 휴가만 (관리자는 모두).
 */
function apiDeleteLeaveEvent(eventId) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'calendar');
  eventId = String(eventId || '');
  const sh = ctx.ss.getSheetByName(LEAVE.SHEET);
  const rows = leaveRows_(sh);
  const live = r => String(r[LCOL.DELETED - 1]).toUpperCase() !== 'Y';
  let idx = rows.findIndex(r => String(r[LCOL.EVENT - 1]) === eventId && live(r));
  if (idx < 0) idx = rows.findIndex(r => String(r[LCOL.EVENT - 1]) === `${eventId}#${me.name}` && live(r)); // 여러 명 일정 중 내 것
  if (idx >= 0) return apiDeleteLeave(rows[idx][0]);

  const ev = getTeamCalendar_().getEventById(eventId);
  if (!ev) throw new Error('일정을 찾을 수 없습니다. 이미 지워졌을 수 있습니다.');
  const title = ev.getTitle();
  if (!isLeaveTitle_(title, ctx.members.map(m => m.name))) throw new Error('휴가 일정만 여기서 지울 수 있습니다.');
  const who = leaveNames_(title, ctx.members.map(m => m.name));
  if (!me.isAdmin && (who.length !== 1 || who[0] !== me.name)) throw new Error(who.length > 1 ? '여러 명이 함께 적힌 휴가 일정은 관리자만 지울 수 있습니다.' : '본인 휴가만 지울 수 있습니다.');
  try { ev.deleteEvent(); } catch (e) { throw new Error('캘린더에서 지울 권한이 없습니다. 팀 캘린더 "일정 변경" 권한을 확인하세요.'); }
  bumpCalendar_();
  return {};
}

/**
 * 일정 화면에서 휴가 고치기: 종류·기간·메모. [휴가] 시트·팀 캘린더·채용 캘린더를 같이 고친다.
 * 본인 휴가만 (관리자는 모두). 여러 명이 함께 적힌 일정은 골라서 고친다.
 */
function apiUpdateLeaveEvent(eventId, leave) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'calendar');
  eventId = String(eventId || '');
  const type = LEAVE.TYPES.indexOf(leave.type) >= 0 ? leave.type : '기타';
  const start = parseDue_(leave.start);
  const end = leave.end ? parseDue_(leave.end) : start;
  if (!(start instanceof Date)) throw new Error('시작일을 골라 주세요.');
  if (!(end instanceof Date)) throw new Error('종료일 형식이 올바르지 않습니다.');
  if (end < start) throw new Error('종료일이 시작일보다 빠릅니다.');
  const memo = String(leave.memo || '').trim();
  const names = ctx.members.map(m => m.name);

  const sh = ctx.ss.getSheetByName(LEAVE.SHEET);
  const rows = leaveRows_(sh);
  const live = r => String(r[LCOL.DELETED - 1]).toUpperCase() !== 'Y';
  // 이 일정으로 등록된 휴가 줄: 한 명이면 "일정ID", 여러 명이면 "일정ID#이름" 이 사람 수만큼
  const idxs = [];
  rows.forEach((r, i) => { const e = String(r[LCOL.EVENT - 1]); if (live(r) && (e === eventId || e.indexOf(eventId + '#') === 0)) idxs.push(i); });
  const fromRecruit = idxs.length > 0 && String(rows[idxs[0]][LCOL.SOURCE - 1]) === RECRUIT_LEAVE_SOURCE;
  const cal = fromRecruit ? getRecruitCalendar_(ctx) : getTeamCalendar_();
  const ev = cal.getEventById(eventId);
  let who;
  if (idxs.length) {
    who = idxs.map(i => String(rows[i][LCOL.NAME - 1]).trim());
  } else {
    if (!ev) throw new Error('일정을 찾을 수 없습니다. 이미 지워졌을 수 있습니다.');
    who = leaveNames_(leaveNameZone_(ev.getTitle()), names);
    if (!who.length) throw new Error('휴가 일정에서 팀원 이름을 찾지 못했습니다.');
  }
  // 여러 명 중 일부만 고르면 그 사람들만 새 일정으로 떼어 낸다
  let sel = Array.isArray(leave.who) && leave.who.length ? leaveNames_(leave.who.join(', '), who) : who.slice();
  if (!sel.length) sel = who.slice();
  if (!me.isAdmin) { // 다른 사람 휴가는 관리자만 (팀장도 본인 것만)
    if (sel.length !== 1 || sel[0] !== me.name) throw new Error(who.length > 1 ? '여러 명이 함께 적힌 휴가는 본인 것만 고칠 수 있습니다.' : '본인 휴가만 고칠 수 있습니다.');
  }
  if (sel.length < who.length) return splitLeave_(ctx, me, { sh, rows, idxs, ev, cal, who, sel, type, start, end, memo, names });

  const title = leaveEventTitle_(type, who.map(n => shortName_(n, names)).join(', '), memo);
  const fix = e => {
    tomato_(e);
    e.setTitle(title);
    e.setAllDayDates(start, addDays(end, 1));
    const keep = htmlText_(e.getDescription()).split('\n').filter(l => l.indexOf('등록: ') === 0);
    e.setDescription([memo].concat(keep).filter(Boolean).join('\n'));
  };
  if (ev) {
    try { fix(ev); } catch (e) { throw new Error('캘린더 일정을 고칠 권한이 없습니다. 팀 캘린더 "일정 변경" 권한을 확인하세요.'); }
  }
  idxs.forEach(i => {
    const r = i + 2;
    sh.getRange(r, LCOL.TYPE).setValue(type);
    sh.getRange(r, LCOL.START, 1, 3).setValues([[start, end, memo]]);
    const rec = rows[i][LCOL.REC_EVENT - 1];
    if (rec && recruitCalendarId_(ctx.cfg)) {
      try { const re = getRecruitCalendar_(ctx).getEventById(String(rec)); if (re) fix(re); } catch (e) { /* 권한 없음 */ }
    }
  });
  bumpCalendar_();
  ctx._leaves = null;
  if (who.length === 1) return leavePatch_(ctx, who[0]);
  // 여러 명: 주간보고 휴무계획을 통째로 다시 읽는다
  cacheRemove_(CK.members(ctx));
  return { members: cached_(CK.members(ctx), () => readMembers_(ctx)) };
}

/**
 * 여러 명 휴가에서 고른 사람만 바꾸기: 고른 사람은 새 일정("오전반차] 지애"), 나머지는 원래 일정에 남긴다("연차] 소영").
 * [휴가] 줄의 일정ID 칸도 새 일정에 맞춘다 (한 명이면 "일정ID", 여러 명이면 "일정ID#이름").
 */
function splitLeave_(ctx, me, o) {
  if (!o.ev) throw new Error('캘린더 일정을 찾을 수 없어 일부만 바꿀 수 없습니다. 새로고침 후 다시 시도하세요.');
  const rest = o.who.filter(n => o.sel.indexOf(n) < 0);
  const short = list => list.map(n => o.names.indexOf(n) >= 0 ? shortName_(n, o.names) : n).join(', ');
  const rowOf = n => o.idxs.find(i => String(o.rows[i][LCOL.NAME - 1]).trim() === n);
  // 남는 사람: 원래 종류·메모 그대로
  const restRow = rowOf(rest[0]);
  const oldTitle = o.ev.getTitle();
  const word = leaveWord_(oldTitle);
  const tagged = String(oldTitle).match(/^\s*\[?\s*([가-힣]+)\s*\]/);
  const oldType = restRow !== undefined ? String(o.rows[restRow][LCOL.TYPE - 1])
    : tagged && LEAVE.TYPES.indexOf(tagged[1]) >= 0 ? tagged[1] : word ? leaveType_(word[1], oldTitle) : '기타';
  const oldMemo = restRow !== undefined ? String(o.rows[restRow][LCOL.MEMO - 1] || '') : '';
  let made;
  try {
    made = o.cal.createAllDayEvent(leaveEventTitle_(o.type, short(o.sel), o.memo), o.start, addDays(o.end, 1),
      { description: [o.memo, `등록: ${me.name} (업무관리 웹앱)`].filter(Boolean).join('\n') });
    tomato_(made);
    o.ev.setTitle(leaveEventTitle_(oldType, short(rest), oldMemo));
  } catch (e) {
    throw new Error('캘린더 일정을 고칠 권한이 없습니다. 팀 캘린더 "일정 변경" 권한을 확인하세요.');
  }
  const idOf = (id, list, n) => list.length > 1 ? `${id}#${n}` : id;
  o.idxs.forEach(i => {
    const n = String(o.rows[i][LCOL.NAME - 1]).trim();
    const r = i + 2;
    if (o.sel.indexOf(n) >= 0) {
      o.sh.getRange(r, LCOL.TYPE).setValue(o.type);
      o.sh.getRange(r, LCOL.START, 1, 4).setValues([[o.start, o.end, o.memo, idOf(made.getId(), o.sel, n)]]);
    } else {
      o.sh.getRange(r, LCOL.EVENT).setValue(idOf(o.ev.getId(), rest, n));
    }
  });
  bumpCalendar_();
  ctx._leaves = null;
  cacheRemove_(CK.members(ctx));
  return { members: cached_(CK.members(ctx), () => readMembers_(ctx)) };
}

/** 웹앱 휴가와 같이 만든 채용 캘린더 일정 지우기 */
function dropRecruitLeaveEvent_(ctx, id) {
  if (!id || !recruitCalendarId_(ctx.cfg)) return;
  try { const ev = getRecruitCalendar_(ctx).getEventById(String(id)); if (ev) { ev.deleteEvent(); bumpCalendar_(); } } catch (e) { /* 권한 없음 */ }
}

/** 웹앱 휴가와 같이 만든 채용 캘린더 일정 날짜 맞추기 */
function moveRecruitLeaveEvent_(ctx, id, start, end) {
  if (!id || !recruitCalendarId_(ctx.cfg)) return;
  try { const ev = getRecruitCalendar_(ctx).getEventById(String(id)); if (ev) ev.setAllDayDates(start, addDays(end, 1)); } catch (e) { /* 권한 없음 */ }
}

/** 주간보고 작성 대상이면 그 사람 조각만 돌려준다 (팀장 등은 주간보고에 없으므로 생략) */
function leavePatch_(ctx, name) {
  return ctx.members.some(m => m.name === name && m.write) ? memberPatch_(ctx, name) : {};
}

function nextLeaveId_(sh) {
  return leaveRows_(sh).reduce((m, r) => Math.max(m, Number(r[0]) || 0), 0) + 1;
}

/* ---------- 캘린더 → [휴가] 맞추기 ---------- */

/**
 * 캘린더 일정 중 제목에 팀원 이름과 휴가 단어가 있는 것을 [휴가]에 넣고,
 * 캘린더에서 지워진 일정은 [휴가]에서도 지운다 (캘린더에서 넣은 것, 웹앱에서 넣은 것 모두).
 * events: CalendarEvent[] (from~to 사이를 모두 읽은 것). 바뀐 게 있으면 true.
 * opt.source: '캘린더'(팀 캘린더, 기본) | '채용캘린더'(채용 캘린더 — 채용담당 본인 휴가만)
 * 각 캘린더는 자기가 넣은 [휴가] 줄만 고치고 지운다.
 */
function syncLeaveEvents_(ctx, events, from, to, cal, opt) {
  const source = (opt && opt.source) || '캘린더';
  const fromRecruit = source === RECRUIT_LEAVE_SOURCE;
  const lo = ctx.thisWeek.monday > from ? ctx.thisWeek.monday : from;
  const afterEnd = addDays(ctx.afterWeek.monday, 7);
  const hi = afterEnd < to ? afterEnd : to;
  if (lo >= hi) return false;

  const names = ((opt && opt.names) || ctx.members.map(m => m.name)).filter(Boolean).sort((a, b) => b.length - a.length);
  if (!names.length) return false;
  const found = {};
  const present = {}; // 캘린더에 아직 있는 일정 (제목을 바꿨어도 지운 것으로 보지 않도록 전부)
  // 일정 하나 → { 키: 휴가 } (여러 명이면 사람마다 한 줄씩, [휴가] 캘린더 일정ID 칸: "일정ID#이름")
  const leavesOfEvent = ev => {
    const out = {};
    const title = ev.getTitle();
    const word = leaveWord_(title);
    if (!word) return out;
    const who = leaveNames_(leaveNameZone_(title), names);
    const allDay = ev.isAllDayEvent();
    const start = allDay ? ev.getAllDayStartDate() : startOfDay_(ev.getStartTime());
    const end = allDay ? addDays(ev.getAllDayEndDate(), -1) : startOfDay_(ev.getEndTime());
    who.forEach(name => {
      out[who.length > 1 ? `${ev.getId()}#${name}` : ev.getId()] = { name: name, type: leaveType_(word[1], title), start: start, end: end < start ? start : end };
    });
    return out;
  };
  events.forEach(ev => {
    present[ev.getId()] = true;
    const one = leavesOfEvent(ev);
    Object.keys(one).forEach(k => { if (one[k].start < hi && one[k].end >= lo) found[k] = one[k]; });
  });
  // 읽은 범위 밖으로 옮겨진 일정은 하나씩 찾아본다 (지운 것과 구분)
  const lookup = {};
  const moved = key => {
    const id = key.split('#')[0];
    if (!(id in lookup)) {
      let one = null;
      try {
        const ev = cal ? cal.getEventById(id) : null;
        one = ev ? leavesOfEvent(ev) : null;
      } catch (e) { one = null; }
      lookup[id] = one;
    }
    const f = lookup[id] ? lookup[id][key] || null : null;
    // 읽은 범위 안에 있다면 getEvents에 나왔어야 한다 → 안 나왔으면 지운 일정으로 본다
    return f && (f.start >= hi || f.end < lo) ? f : null;
  };
  const day = d => (d instanceof Date ? ymd(d) : '');

  const sh = ctx.ss.getSheetByName(LEAVE.SHEET);
  const rows = leaveRows_(sh);
  const known = {};
  rows.forEach(r => {
    if (r[LCOL.EVENT - 1]) known[String(r[LCOL.EVENT - 1])] = true;
    if (r[LCOL.REC_EVENT - 1]) known[String(r[LCOL.REC_EVENT - 1])] = true; // 웹앱 휴가와 같이 만든 채용 캘린더 일정
  });
  const mine = r => (String(r[LCOL.SOURCE - 1]) === RECRUIT_LEAVE_SOURCE) === fromRecruit; // 이 캘린더가 맡은 줄
  // 다른 캘린더(또는 웹앱)에 같은 사람·같은 날짜·같은 종류 휴가가 이미 있으면 또 넣지 않는다
  const same = {};
  rows.forEach(r => {
    if (String(r[LCOL.DELETED - 1]).toUpperCase() === 'Y' || !(r[LCOL.START - 1] instanceof Date)) return;
    const e = r[LCOL.END - 1] instanceof Date ? r[LCOL.END - 1] : r[LCOL.START - 1];
    same[[String(r[LCOL.NAME - 1]).trim(), ymd(r[LCOL.START - 1]), ymd(e), String(r[LCOL.TYPE - 1]).trim()].join('|')] = true;
  });

  const add = Object.keys(found).filter(id => !known[id] && !same[[found[id].name, ymd(found[id].start), ymd(found[id].end), found[id].type].join('|')]);
  const gone = [];
  const update = []; // 캘린더에서 날짜·종류를 바꾼 휴가 [행, 휴가]
  rows.forEach((r, i) => {
    const eid = String(r[LCOL.EVENT - 1] || '');
    if (!eid || String(r[LCOL.DELETED - 1]).toUpperCase() === 'Y' || !mine(r)) return; // 캘린더 일정이 없는 휴가는 그대로
    const s = r[LCOL.START - 1];
    const inRange = s instanceof Date && s >= lo && s < hi;
    let f = found[eid];
    if (!f && inRange) {
      const fromCal = String(r[LCOL.SOURCE - 1]) === source;
      // 캘린더에서 넣은 것: 휴가 일정이 아니게 됐거나 지워지면 / 웹앱에서 넣은 것: 캘린더에서 지워지면
      // (단, 날짜를 읽은 범위 밖으로 옮긴 것이면 지우지 않고 날짜를 따라간다)
      const gonePlain = fromCal ? true : !present[eid.split('#')[0]];
      if (gonePlain) {
        f = moved(eid);
        if (!f) { gone.push(i + 2); return; }
      }
    }
    if (!f) return;
    const e0 = r[LCOL.END - 1] instanceof Date ? r[LCOL.END - 1] : s;
    if (day(s) !== ymd(f.start) || day(e0) !== ymd(f.end) || String(r[LCOL.TYPE - 1]).trim() !== f.type) update.push([i + 2, f]);
  });
  if (!add.length && !gone.length && !update.length) return false;

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const target = sh || setupLeaveSheet_(ctx.ss);
    gone.forEach(row => {
      target.getRange(row, LCOL.DELETED).setValue('Y');
      if (!fromRecruit) dropRecruitLeaveEvent_(ctx, rows[row - 2][LCOL.REC_EVENT - 1]);
    });
    update.forEach(([row, f]) => {
      target.getRange(row, LCOL.TYPE).setValue(f.type);
      target.getRange(row, LCOL.START, 1, 2).setValues([[f.start, f.end]]);
      if (!fromRecruit) moveRecruitLeaveEvent_(ctx, rows[row - 2][LCOL.REC_EVENT - 1], f.start, f.end);
    });
    if (add.length) {
      let id = nextLeaveId_(target);
      const now = new Date();
      const values = add.map(eid => {
        const f = found[eid];
        return [id++, now, f.name, f.type, f.start, f.end, '', eid, source, ''];
      });
      target.getRange(target.getLastRow() + 1, 1, values.length, LCOL.DELETED).setValues(values);
    }
  } finally {
    lock.releaseLock();
  }
  ctx._leaves = null;
  cacheRemove_(CK.members(ctx));
  return true;
}

/**
 * 팀 캘린더를 안 정했을 때: 웹앱에서 등록한 내 휴가는 내 기본 캘린더에 만들어진다.
 * 그 일정을 내가 캘린더에서 지웠으면 [휴가]에서도 지운다. (남의 기본 캘린더는 볼 수 없으므로 본인 것만)
 */
function syncMyLeaves_(ctx, me) {
  const sh = ctx.ss.getSheetByName(LEAVE.SHEET);
  if (!sh || !me.name) return false;
  const lo = ctx.thisWeek.monday, hi = addDays(ctx.afterWeek.monday, 7);
  const present = {};
  CalendarApp.getDefaultCalendar().getEvents(lo, hi).forEach(e => { present[e.getId()] = true; });
  const gone = [];
  leaveRows_(sh).forEach((r, i) => {
    const eid = String(r[LCOL.EVENT - 1] || '');
    const s = r[LCOL.START - 1];
    if (!eid || String(r[LCOL.NAME - 1]).trim() !== me.name || (String(r[LCOL.SOURCE - 1]) === '캘린더' || String(r[LCOL.SOURCE - 1]) === RECRUIT_LEAVE_SOURCE)
      || String(r[LCOL.DELETED - 1]).toUpperCase() === 'Y' || !(s instanceof Date) || s < lo || s >= hi) return;
    if (!present[eid]) gone.push(i + 2);
  });
  if (!gone.length) return false;
  gone.forEach(row => sh.getRange(row, LCOL.DELETED).setValue('Y'));
  ctx._leaves = null;
  cacheRemove_(CK.members(ctx));
  return true;
}

/**
 * 팀 캘린더를 한 번만 읽어(이번 주 월요일부터 석 달) 휴가(이번 주~다다음 주)와 인사현황을 같이 맞춘다.
 * 결과: { leave: [휴가]가 바뀜, hr: 인사현황이 바뀜 }
 */
function syncTeamCalendar_(ctx) {
  const from = ctx.thisWeek.monday, end = addDays(ctx.afterWeek.monday, 7);
  const cal = getTeamCalendar_();
  const events = cal.getEvents(from, addDays(from, RECRUIT_SYNC_DAYS));
  const near = events.filter(e => e.getStartTime() < end && e.getEndTime() > from); // 휴가는 주간보고에 나오는 3주만
  const out = { leave: syncLeaveEvents_(ctx, near, from, end, cal), hr: false };
  try { out.hr = syncTeamHr_(ctx, cal, events); } catch (e) { /* 다음에 다시 */ }
  return out;
}

/** 매시간 자동 실행: 팀 캘린더(휴가·인사현황)와 채용 캘린더(채용담당 휴가·입사·인터뷰)를 맞춘다 */
function syncAllCalendars_(ctx) {
  if (teamCalendarSet_(ctx)) { try { syncTeamCalendar_(ctx); } catch (e) { /* 캘린더 권한 없음 */ } }
  try { syncRecruitLeaves_(ctx); } catch (e) { /* 채용 캘린더 권한 없음 */ }
  try { syncRecruitHr_(ctx); } catch (e) { /* 채용 캘린더 권한 없음 */ }
  // 방금 맞췄으니 곧바로 달력을 여는 사람은 다시 맞추지 않는다
  cachePutRaw_(SYNC_KEY.team, String(Date.now()), SYNC_GAP);
  cachePutRaw_(SYNC_KEY.rec, String(Date.now()), SYNC_GAP);
}

/**
 * 채용 캘린더에 적힌 연차·반차·휴가 → [휴가] (채용담당이 넣은 일정 중 채용담당 본인 휴가만, 출처 "채용캘린더")
 * 팀 캘린더에 같은 휴가가 이미 있으면 한 번만 들어간다.
 */
const RECRUIT_LEAVE_SOURCE = '채용캘린더';
function syncRecruitLeaves_(ctx) {
  if (!recruitCalendarId_(ctx.cfg)) return false;
  const names = ctx.members.filter(m => m.recruit && m.name).map(m => m.name);
  if (!names.length) return false;
  const from = ctx.thisWeek.monday;
  const to = addDays(ctx.afterWeek.monday, 7);
  try {
    const cal = getRecruitCalendar_(ctx);
    // 휴가 제목인 일정 중 채용담당이 넣은 것만 (만든 사람 조회가 느려서 제목부터 거른다)
    const memo = creatorMemo_();
    let unknown = false;
    const events = cal.getEvents(from, to).filter(e => {
      if (!leaveWord_(e.getTitle())) return false;
      const who = recruitCreatorOf_(e, ctx, memo);
      if (who === null) unknown = true;
      return !!who;
    });
    memo.save();
    if (unknown) return false; // 만든 사람을 못 읽은 일정이 있으면 다음에 (지운 휴가로 잘못 보지 않게)
    return syncLeaveEvents_(ctx, events, from, to, cal, { source: RECRUIT_LEAVE_SOURCE, names: names });
  } catch (e) {
    return false; // 채용 캘린더 권한 없음
  }
}

/**
 * 팀 캘린더 ID가 있을 때만 맞춘다. 비어 있으면 사람마다 자기 기본 캘린더를 보게 되어
 * 다른 사람의 휴가 일정이 "지워진 것"처럼 보일 수 있기 때문이다.
 */
function teamCalendarSet_(ctx) {
  return !!String(ctx.cfg[CFG.CALENDAR] || '').trim();
}

/**
 * 휴가 일정 제목을 팀 양식 "연차] 지선" 으로 맞춘다 (화면 표시용, 캘린더 원본은 그대로).
 * 이름은 성을 뺀 이름 (같은 이름이 둘이면 성까지). 휴가 일정이 아니면 '' 를 돌려준다.
 */
function leaveTitle_(title, names) {
  const word = leaveWord_(title);
  const who = leaveNames_(leaveNameZone_(title), names);
  if (!word || !who.length) return '';
  const type = leaveType_(word[1], title);
  // "[정기휴가] 윤수아", "출장] 수아"처럼 앞에 종류를 적어 두었으면 그 종류를 쓴다
  const tagged = String(title).match(/^\s*\[?\s*([가-힣]+)\s*\]/);
  const tag = tagged && LEAVE.TYPES.concat(['반차', '반반차', '휴가', '휴무']).indexOf(tagged[1]) >= 0 ? tagged[1] : type;
  const label = leaveLabel_(tag, who.map(n => shortName_(n, names)).join(', '));
  if (tag !== '기타') return label;
  // 기타: 사유도 보여준다 — 괄호 안, 없으면 이름 뒤에 적힌 말
  const paren = String(title).match(/\(([^)]*)\)\s*$/);
  let reason = paren ? paren[1] : String(title).replace(/^\s*\[?\s*기타\s*\]/, '');
  if (!paren) who.forEach(n => { reason = reason.split(n).join(' ').split(shortName_(n, names)).join(' '); });
  reason = reason.replace(/^[\s,·/-]+|[\s,·/-]+$/g, '').trim();
  return reason ? `${label} (${reason})` : label;
}

/** 캘린더에 만드는 휴가 일정 제목 ("기타"는 사유를 괄호로) */
function leaveEventTitle_(type, who, memo) {
  const r = leaveReason_(type, memo);
  return leaveLabel_(type, who) + (r ? ` (${r})` : '');
}

/** 팀 양식: "연차] 지선" */
function leaveLabel_(type, who) {
  return `${type}] ${who}`;
}

/** 성을 뺀 이름 ("안지선" → "지선"). 같은 이름을 쓰는 팀원이 또 있거나 형식이 다르면 그대로 */
function shortName_(name, names) {
  const ok = n => /^[가-힣]{3,4}$/.test(n);
  if (!ok(name)) return name;
  const g = name.slice(1);
  return (names || []).filter(n => ok(n) && n.slice(1) === g).length <= 1 ? g : name;
}

/** 캘린더 화면에서 휴가 일정을 다른 색으로 보여주기 위한 판별 */
function isLeaveTitle_(title, names) {
  return !!leaveWord_(title) && !!leaveName_(leaveNameZone_(title), names);
}

/**
 * 일정 제목에서 팀원 찾기 → [팀원] 시트의 이름(성 포함)
 *  1) "김정호 연차"처럼 이름 전체가 있으면 그 사람
 *  2) "연차] 정호"처럼 성을 뺀 이름만 있어도, 그 이름을 쓰는 팀원이 한 명뿐이면 그 사람
 *     (앞에 다른 한글이 붙은 "박정호"는 다른 사람으로 보고 건너뛴다)
 */
function leaveName_(title, names) {
  return leaveNames_(title, names)[0] || '';
}

/** "오전반차] 지애, 소영, 은지"처럼 여러 명이면 모두 (제목에 나온 순서대로) */
function leaveNames_(title, names) {
  const t = String(title || '');
  const list = names.filter(Boolean).slice().sort((a, b) => b.length - a.length);
  const hits = []; // [위치, 이름]
  const taken = [];
  const free = (at, len) => !taken.some(([a, b]) => at < b && at + len > a);
  list.forEach(n => {
    let at = t.indexOf(n);
    while (at >= 0) {
      if (free(at, n.length)) { hits.push([at, n]); taken.push([at, at + n.length]); }
      at = t.indexOf(n, at + 1);
    }
  });
  const given = {};
  list.forEach(n => {
    if (!/^[가-힣]{3,4}$/.test(n)) return;
    const g = n.slice(1);
    given[g] = given[g] ? '!' : n; // 같은 이름이 둘이면 누군지 모르므로 쓰지 않는다
  });
  Object.keys(given).filter(g => given[g] !== '!').forEach(g => {
    const re = new RegExp('(^|[^가-힣])' + g, 'g');
    let m;
    while ((m = re.exec(t))) {
      const at = m.index + m[1].length;
      if (free(at, g.length)) { hits.push([at, given[g]]); taken.push([at, at + g.length]); }
    }
  });
  return hits.sort((a, b) => a[0] - b[0]).map(h => h[1]).filter((n, i, a) => a.indexOf(n) === i);
}

function leaveType_(word, title) {
  // "오후 반차", "오전 반반차"처럼 띄어 쓴 것도 오전/오후로
  if (word === '반반차') return /오전/.test(title) ? '오전반반차' : /오후/.test(title) ? '오후반반차' : '반반차';
  if (word === '반차') return /오전/.test(title) ? '오전반차' : /오후/.test(title) ? '오후반차' : '반차';
  if (word === '하계휴가' || word === '여름휴가') return '정기휴가';
  return word;
}

function startOfDay_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/* ---------- 연차 사용 현황 ----------
 * [휴가] 시트로 사람별·연도별 사용 일수를 센다 (근무일만: 주말·[공휴일] 제외).
 *  - 연차 1일 · 반차 0.5일 · 반반차 0.25일 → "사용" (남은 연차에서 뺀다)
 *  - 정기휴가·경조휴가·대체휴무·기타 → "그 밖의 휴가"로 따로 (연차에서 빼지 않는다). 출장·교육은 휴가가 아니라 세지 않는다.
 * [연차] 시트 (연도 | 이름 | 부여일수 | 메모): 팀장·관리자가 웹앱에서 부여 일수를 넣으면 남은 연차가 나온다.
 * 팀장·관리자는 전체, 팀원은 본인 것만 본다.
 */
const GRANT = { SHEET: '연차', HEADER: ['연도', '이름', '부여일수', '메모'] };
const LEAVE_WEIGHT = { '연차': 1, '오전반차': 0.5, '오후반차': 0.5, '반차': 0.5, '오전반반차': 0.25, '오후반반차': 0.25, '반반차': 0.25 };
const LEAVE_OTHER = ['정기휴가', '경조휴가', '대체휴무', '기타'];

/** s~e(그날 0시) 사이 근무일 수 (주말·공휴일 제외) */
function workDays_(s, e, holidays) {
  let n = 0;
  for (let d = new Date(s.getFullYear(), s.getMonth(), s.getDate()); d <= e; d.setDate(d.getDate() + 1)) {
    const w = d.getDay();
    if (w !== 0 && w !== 6 && !holidays.has(ymd(d))) n++;
  }
  return n;
}

function readGrants_(ss, year) {
  const sh = ss.getSheetByName(GRANT.SHEET);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
    const name = String(r[1]).trim();
    if (Number(r[0]) === year && name && String(r[2]).trim() !== '' && !isNaN(Number(r[2]))) out[name] = Number(r[2]);
  });
  return out;
}

function setupGrantSheet_(ss) {
  const sh = ss.getSheetByName(GRANT.SHEET) || ss.insertSheet(GRANT.SHEET);
  if (String(sh.getRange(1, 1).getValue()) !== GRANT.HEADER[0]) {
    sh.getRange(1, 1, 1, GRANT.HEADER.length).setValues([GRANT.HEADER]);
    styleHeader_(sh.getRange(1, 1, 1, GRANT.HEADER.length));
    [70, 100, 90, 240].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
    sh.getRange('A1').setNote('그해 부여한 연차 일수 (이월분 포함해 적어도 됩니다). 웹앱 [일정 → 연차 현황]에서 팀장·관리자가 입력합니다.');
  }
  return sh;
}

/** year 의 연차 사용 현황. 결과: { year, years, rows: [{name, granted, used, remain, full, half, quarter, other, items}], all, canEdit } */
function apiLeaveStats(year) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'calendar');
  const all = !!(me.isLeader || me.isAdmin);
  const thisYear = new Date().getFullYear();
  const y = Number(year) || thisYear;
  const rows = leaveRows_(ctx.ss.getSheetByName(LEAVE.SHEET))
    .filter(r => String(r[0]) && String(r[LCOL.DELETED - 1]).toUpperCase() !== 'Y' && r[LCOL.START - 1] instanceof Date);
  const years = {};
  years[thisYear] = true;
  rows.forEach(r => { years[r[LCOL.START - 1].getFullYear()] = true; });
  const from = new Date(y, 0, 1), to = new Date(y, 11, 31);
  const grants = readGrants_(ctx.ss, y);
  const names = ctx.members.filter(m => m.name).map(m => m.name);
  const people = {};
  const person = name => people[name] || (people[name] = {
    name: name, granted: name in grants ? grants[name] : null, used: 0, full: 0, half: 0, quarter: 0, other: {}, items: [],
  });
  names.forEach(person); // [팀원] 순서대로
  rows.forEach(r => {
    const name = String(r[LCOL.NAME - 1]).trim();
    const type = String(r[LCOL.TYPE - 1]).trim();
    const s = r[LCOL.START - 1];
    const e = r[LCOL.END - 1] instanceof Date && r[LCOL.END - 1] >= s ? r[LCOL.END - 1] : s;
    if (!name || e < from || s > to) return;
    const w = LEAVE_WEIGHT[type];
    if (w == null && LEAVE_OTHER.indexOf(type) < 0) return; // 출장·교육
    const days = workDays_(s < from ? from : s, e > to ? to : e, ctx.holidays);
    const p = person(name);
    if (w != null) {
      p.used += w * days;
      if (w === 1) p.full += days; else if (w === 0.5) p.half += days; else p.quarter += days;
    } else {
      p.other[type] = (p.other[type] || 0) + days;
    }
    p.items.push({ start: ymd(s), end: ymd(e), type: type, days: w != null ? w * days : days, counted: w != null, memo: String(r[LCOL.MEMO - 1] || '').trim() });
  });
  const r2 = x => Math.round(x * 100) / 100;
  let list = Object.keys(people).map(k => people[k])
    .filter(p => names.indexOf(p.name) >= 0 || p.items.length); // 예전 팀원은 휴가가 있을 때만
  if (!all) list = list.filter(p => p.name === me.name);
  list.forEach(p => {
    p.used = r2(p.used);
    p.remain = p.granted == null ? null : r2(p.granted - p.used);
    p.items.sort((a, b) => a.start.localeCompare(b.start));
  });
  return { year: y, years: Object.keys(years).map(Number).sort((a, b) => b - a), rows: list, all: all, canEdit: all };
}

/** 부여 일수 저장 (팀장·관리자). list: [{ name, days }] — days 가 비어 있으면 지운다 */
function apiSaveLeaveGrants(year, list) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'calendar');
  if (!me.isLeader && !me.isAdmin) throw new Error('팀장·관리자만 부여 일수를 입력할 수 있습니다.');
  const y = Number(year);
  if (!(y >= 2000 && y <= 2100)) throw new Error('연도를 확인해 주세요.');
  const clean = {};
  (list || []).forEach(x => {
    const name = String((x && x.name) || '').trim();
    const v = String(x && x.days != null ? x.days : '').trim();
    if (!name) return;
    if (v === '') { clean[name] = ''; return; }
    const n = Number(v);
    if (!(n >= 0 && n <= 100)) throw new Error(`${name}: 부여 일수는 0~100 사이 숫자로 입력해 주세요.`);
    clean[name] = Math.round(n * 100) / 100;
  });
  const sh = setupGrantSheet_(ctx.ss);
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const last = sh.getLastRow();
    const rows = last >= 2 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    const add = [];
    Object.keys(clean).forEach(name => {
      const i = rows.findIndex(r => Number(r[0]) === y && String(r[1]).trim() === name);
      if (i >= 0) { if (String(rows[i][2]) !== String(clean[name])) sh.getRange(i + 2, 3).setValue(clean[name]); }
      else if (clean[name] !== '') add.push([y, name, clean[name], '']);
    });
    if (add.length) sh.getRange(last + 1, 1, add.length, GRANT.HEADER.length).setValues(add);
  } finally {
    lock.releaseLock();
  }
  return apiLeaveStats(y);
}

// ===================================================================
// Files.gs
// ===================================================================

/**
 * 파일 첨부 (구글 드라이브)
 *
 * [설정] > "첨부 폴더 ID" 의 드라이브 폴더 아래에 메뉴별 하위 폴더(게시판/회사기준/예산전용)를 만들어 저장한다.
 * 폴더 ID: 드라이브에서 폴더를 열었을 때 주소 .../folders/<여기> 부분
 * 팀원이 올리려면 그 폴더가 팀원에게 "편집자"로 공유되어 있어야 한다.
 *
 * 글/기준/신청에는 첨부 목록을 JSON 문자열로 한 칸에 저장한다: [{id, name, url, size, mime}]
 */

const FILES = {
  MAX_BYTES: 10 * 1024 * 1024,
  AREAS: { board: '게시판', rules: '회사기준', budget: '예산전용' },
};

/** file: { name, mimeType, data(base64), area } → 첨부 정보 */
function apiUploadFile(file) {
  const me = currentMember_(sheetBase_().members); // 팀원·설정은 캐시에서
  if (!me.name && !me.isAdmin) throw new Error('[팀원] 시트에 등록된 사람만 파일을 올릴 수 있습니다.');
  requireMenu_(me, { board: 'board', rules: 'rules', budget: 'budget' }[file.area] || 'board');

  const name = String(file.name || '').trim() || '첨부파일';
  const bytes = Utilities.base64Decode(String(file.data || ''));
  if (!bytes.length) throw new Error('빈 파일은 올릴 수 없습니다.');
  if (bytes.length > FILES.MAX_BYTES) throw new Error('10MB 이하 파일만 올릴 수 있습니다. 큰 파일은 드라이브에 직접 올리고 링크를 붙여주세요.');

  const folder = areaFolder_(FILES.AREAS[file.area] || '기타');
  const created = folder.createFile(Utilities.newBlob(bytes, file.mimeType || 'application/octet-stream', name));
  if (me.name) created.setDescription(`올린 사람: ${me.name}`);
  return {
    id: created.getId(),
    name: created.getName(),
    url: created.getUrl(),
    size: bytes.length,
    mime: created.getMimeType(),
  };
}

function areaFolder_(areaName) {
  const id = String(sheetBase_().cfg[CFG.DRIVE_FOLDER] || '').trim();
  if (!id) throw new Error('첨부 폴더가 설정되지 않았습니다. 관리자에게 [설정] > "첨부 폴더 ID" 입력을 요청하세요.');
  let root;
  try {
    root = DriveApp.getFolderById(id);
  } catch (e) {
    throw new Error('첨부 폴더에 접근할 수 없습니다. 폴더가 "편집자"로 공유되어 있는지 관리자에게 확인하세요.');
  }
  const it = root.getFoldersByName(areaName);
  return it.hasNext() ? it.next() : root.createFolder(areaName);
}

/** 화면에서 넘어온 첨부 목록을 검증해 시트에 저장할 JSON 문자열로 만든다 */
function filesToCell_(files) {
  const list = (files || [])
    .filter(f => f && f.id && f.name)
    .slice(0, 20)
    .map(f => ({ id: String(f.id), name: String(f.name), url: safeUrl_(f.url), size: Number(f.size) || 0, mime: String(f.mime || '') }));
  return list.length ? JSON.stringify(list) : '';
}

function filesFromCell_(v) {
  if (!v) return [];
  try {
    const list = JSON.parse(String(v));
    return Array.isArray(list) ? list.map(f => Object.assign({}, f, { url: safeUrl_(f && f.url) })) : [];
  } catch (e) {
    return [];
  }
}

/** 예전에 만든 시트에 첨부 열 제목이 없으면 채운다 */
function ensureHeader_(sh, col, title) {
  const cell = sh.getRange(1, col);
  if (!cell.getValue()) {
    cell.setValue(title);
    styleHeader_(cell);
    sh.setColumnWidth(col, 220);
  }
}

// ===================================================================
// Admin.gs
// ===================================================================

/**
 * 관리 메뉴 (관리자 전용): 팀원 관리, 권한 한 번에 적용, 메뉴 권한, 설정
 *
 * 관리자 = 스프레드시트 소유자 + [팀원] 시트에서 관리자(Y)인 사람
 *
 * 권한 적용이 하는 일
 *  1. 스프레드시트를 팀원에게 편집자로 공유
 *  2. 첨부 폴더를 편집자로 공유
 *  3. 팀 캘린더를 "일정 변경" 권한으로 공유 (고급 서비스 Calendar 필요)
 *  4. 입력시트 생성 + 시트 보호 (본인/팀장/관리자 구분)
 */

const MENUS = [
  { key: 'dash', label: '대시보드' },
  { key: 'weekly', label: '주간업무보고' },
  { key: 'budget', label: '예산전용' },
  { key: 'calendar', label: '일정' },
  { key: 'board', label: '공유게시판' },
  { key: 'rules', label: '회사 기준' },
];
const ROLES = ['팀원', '팀장'];
const MENU_SHEET = '메뉴권한';

/* ---------- 메뉴 권한 ---------- */

function setupMenuSheet_(ss) {
  if (ss.getSheetByName(MENU_SHEET)) return;
  const sh = ss.insertSheet(MENU_SHEET);
  const rows = [['메뉴', '키'].concat(ROLES)].concat(MENUS.map(m => [m.label, m.key].concat(ROLES.map(() => 'Y'))));
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  styleHeader_(sh.getRange(1, 1, 1, rows[0].length));
  sh.getRange(2, 3, MENUS.length, ROLES.length).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N']).build());
  sh.hideColumns(2);
  sh.setFrozenRows(1);
  sh.getRange('A1').setNote('역할별로 볼 수 있는 메뉴 (Y/N). 관리자는 항상 모든 메뉴를 봅니다.');
}

/** { 팀원: {dash:true, ...}, 팀장: {...} } */
function getMenuAccess_() {
  return cached_('menus', readMenuAccess_);
}
function readMenuAccess_() {
  const access = {};
  ROLES.forEach(r => { access[r] = {}; MENUS.forEach(m => { access[r][m.key] = true; }); });
  const sh = SpreadsheetApp.getActive().getSheetByName(MENU_SHEET);
  if (!sh || sh.getLastRow() < 2) return access;
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const header = v[0].map(String);
  v.slice(1).forEach(row => {
    const key = String(row[1]);
    ROLES.forEach(r => {
      const c = header.indexOf(r);
      if (c >= 0 && key) access[r][key] = String(row[c]).toUpperCase() !== 'N';
    });
  });
  return access;
}

/** 접속자가 볼 수 있는 메뉴 키 목록 */
function allowedMenus_(me) {
  if (me.isAdmin) return MENUS.map(m => m.key).concat('admin');
  const access = me.role ? getMenuAccess_()[me.role] || {} : null;
  const keys = access ? MENUS.map(m => m.key).filter(k => access[k] !== false) : [];
  // 예산 담당자는 역할 메뉴 권한과 상관없이 예산전용 메뉴를 쓴다 (관리 메뉴·다른 권한은 늘지 않음)
  if (me.budgetManager && keys.indexOf('budget') < 0) keys.push('budget');
  return keys;
}

function requireMenu_(me, key) {
  if ((me.menus || allowedMenus_(me)).indexOf(key) < 0) { // currentMember_ 가 이미 계산해 둔 메뉴
    const label = (MENUS.find(m => m.key === key) || { label: key }).label;
    throw new Error(`[${label}] 메뉴를 사용할 권한이 없습니다. 관리자에게 문의하세요.`);
  }
}

function requireAdmin_(ctx) {
  const me = currentMember_(ctx.members);
  if (!me.isAdmin) throw new Error('관리자만 사용할 수 있습니다.');
  return me;
}

/* ---------- 조회 ---------- */

/** force=true면 공유 상태를 새로 확인 (상태 새로고침 버튼) */
function apiAdminData(force) {
  cachePrefetch_([CTX_KEY, CK.owner, 'menus', 'access']);
  const ctx = getContext();
  requireAdmin_(ctx);
  return adminData_(ctx, !force);
}

/** 공유 상태만 (화면이 먼저 뜬 뒤 따로 부른다). force면 캐시를 무시하고 다시 확인한다. */
function apiAdminStatus(force) {
  cachePrefetch_([CTX_KEY, CK.owner, 'menus', 'access']);
  const ctx = getContext();
  requireAdmin_(ctx);
  return force ? freshStatus_(ctx) : cached_('access', () => accessStatus_(ctx), ACCESS_TTL);
}

const ACCESS_TTL = 1800; // 공유 상태 캐시 30분 (권한 적용·팀원 저장 때는 바로 다시 확인)

/**
 * useCache=true면 공유 상태(시트·폴더·캘린더 확인, 가장 느린 부분)는 캐시에 있을 때만 싣고,
 * 없으면 null → 화면이 먼저 뜨고 apiAdminStatus 로 따로 받는다.
 */
function adminData_(ctx, useCache) {
  const cfg = ctx.cfg;
  return {
    members: ctx.members.map(m => ({ order: m.order, name: m.name, email: m.email, role: m.role, write: m.write, admin: m.admin, budget: m.budget, notify: m.notify, recruit: m.recruit })),
    menus: MENUS,
    roles: ROLES,
    menuAccess: getMenuAccess_(),
    settings: {
      team: String(cfg[CFG.TEAM] || ''),
      deadlineHour: Number(cfg[CFG.DEADLINE_HOUR]) || 14,
      remindHours: Number(cfg[CFG.REMIND_HOURS]) || 3,
      calendarId: String(cfg[CFG.CALENDAR] || ''),
      extraCalendars: extraCalendarIds_(cfg).join('\n'),
      recruitCalendarId: recruitCalendarId_(cfg),
      folderId: String(cfg[CFG.DRIVE_FOLDER] || ''),
      meetingDay: meetingDayIdx_(cfg), // 0=없음, 1=월 … 5=금
    },
    webAppUrl: ScriptApp.getService().getUrl() || '',
    mailPrefs: adminMailPrefs_(ctx),
    status: useCache ? cachedOnly_('access') : freshStatus_(ctx),
  };
}

/** 팀원별 알림 메일 설정 (관리자 보기용): 해당 종류, 끈 종류, 받는 주소, 직접 바꿨는지 */
function adminMailPrefs_(ctx) {
  const pref = mailPrefMap_();
  return ctx.members.filter(m => m.name).map(m => {
    const key = String(m.email || '').toLowerCase();
    const p = pref[key] || null;
    const kinds = [];
    if (m.write) kinds.push('remind');
    if (m.role === '팀장') kinds.push('close');
    if (m.recruit) kinds.push('recruit');
    return { name: m.name, kinds: kinds, off: p ? p.off || [] : [], to: mailTo_(m), custom: !!(p && p.to && p.to.length) };
  });
}

function freshStatus_(ctx) {
  const status = accessStatus_(ctx);
  putCache_('access', status, ACCESS_TTL);
  return status;
}

function cachedOnly_(key) {
  try { const hit = cacheGet_(key); return hit ? JSON.parse(hit) : null; } catch (e) { return null; }
}

/**
 * 팀원별 접근 상태
 * sheet/folder: 'editor' | 'viewer' | 'none' | 'owner'   calendar: 'writer' | 'reader' | 'none' | 'owner'
 * 설정이 없거나 확인할 수 없으면 resources[].ok=false
 */
function accessStatus_(ctx) {
  const lower = list => list.map(u => u.getEmail().toLowerCase());
  const res = { sheet: { ok: true, name: ctx.ss.getName() }, folder: { ok: false }, calendar: { ok: false } };

  const file = DriveApp.getFileById(ctx.ss.getId());
  const fileOwner = file.getOwner() ? file.getOwner().getEmail().toLowerCase() : '';
  const fileEditors = lower(file.getEditors());
  const fileViewers = lower(file.getViewers());

  let folderEditors = [], folderViewers = [], folderOwner = '';
  const folderId = String(ctx.cfg[CFG.DRIVE_FOLDER] || '').trim();
  if (folderId) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      folderOwner = folder.getOwner() ? folder.getOwner().getEmail().toLowerCase() : '';
      folderEditors = lower(folder.getEditors());
      folderViewers = lower(folder.getViewers());
      res.folder = { ok: true, name: folder.getName() };
    } catch (e) {
      res.folder = { ok: false, error: '폴더를 찾을 수 없거나 접근 권한이 없습니다.' };
    }
  } else {
    res.folder = { ok: false, error: '첨부 폴더 ID가 비어 있습니다.' };
  }

  let acl = {};
  const calId = String(ctx.cfg[CFG.CALENDAR] || '').trim();
  if (calId) {
    try {
      const cal = CalendarApp.getCalendarById(calId);
      if (!cal) throw new Error('not found');
      res.calendar = { ok: true, name: cal.getName() };
      (Calendar.Acl.list(calId).items || []).forEach(rule => {
        if (rule.scope && rule.scope.type === 'user') acl[String(rule.scope.value).toLowerCase()] = rule.role;
      });
    } catch (e) {
      res.calendar = {
        ok: false,
        error: /Calendar is not defined/.test(String(e))
          ? 'Apps Script에서 고급 서비스 "Google Calendar API"를 켜야 합니다.'
          : '캘린더를 찾을 수 없거나 공유 설정을 볼 권한이 없습니다.',
      };
    }
  } else {
    res.calendar = { ok: false, error: '팀 캘린더 ID가 비어 있습니다.' };
  }

  const level = (email, owner, editors, viewers) =>
    email === owner ? 'owner' : editors.indexOf(email) >= 0 ? 'editor' : viewers.indexOf(email) >= 0 ? 'viewer' : 'none';

  // 시트 보호는 한 번에 읽는다 (팀원마다 따로 읽으면 느림)
  const protectedFor = {};
  ctx.ss.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => {
    const name = p.getRange().getSheet().getName();
    if (name.indexOf(SHEET.INPUT_PREFIX) === 0) protectedFor[name] = lower(p.getEditors());
  });

  const people = {};
  ctx.members.filter(m => m.email).forEach(m => {
    const e = m.email.toLowerCase();
    const title = SHEET.INPUT_PREFIX + m.name;
    const sh = m.write ? ctx.ss.getSheetByName(title) : null;
    const inputProtected = !!sh && (protectedFor[title] || []).indexOf(e) >= 0;
    people[m.name] = {
      sheet: level(e, fileOwner, fileEditors, fileViewers),
      input: !m.write ? 'n/a' : !sh ? 'missing' : inputProtected ? 'ok' : 'unprotected',
      folder: res.folder.ok ? level(e, folderOwner, folderEditors, folderViewers) : 'n/a',
      calendar: res.calendar.ok ? (acl[e] || 'none') : 'n/a',
    };
  });
  // 함께 볼 캘린더: 관리자 계정으로 열리는지 (팀원도 각자 볼 권한이 있어야 보인다)
  res.extra = extraCalendarIds_(ctx.cfg).map(id => {
    try { const c = CalendarApp.getCalendarById(id); return c ? { id: id, ok: true, name: c.getName() } : { id: id, ok: false, error: '캘린더를 찾을 수 없거나 볼 권한이 없습니다.' }; }
    catch (e) { return { id: id, ok: false, error: '캘린더를 찾을 수 없거나 볼 권한이 없습니다.' }; }
  });
  const recId = recruitCalendarId_(ctx.cfg);
  if (recId) {
    try { const c = CalendarApp.getCalendarById(recId); res.recruit = c ? { ok: true, name: c.getName() } : { ok: false, error: '캘린더를 찾을 수 없거나 볼 권한이 없습니다.' }; }
    catch (e) { res.recruit = { ok: false, error: '캘린더를 찾을 수 없거나 볼 권한이 없습니다.' }; }
  }
  return { resources: res, people: people };
}

/* ---------- 저장 ---------- */

/** 팀원 목록 전체 저장. list: [{order, name, email, role, write, admin, budget, notify}] */
function apiSaveMembers(list) {
  const ctx = getContext();
  requireAdmin_(ctx);
  ensureHeader_(ctx.ss.getSheetByName(SHEET.MEMBERS), 6, '관리자(Y/N)');
  ensureHeader_(ctx.ss.getSheetByName(SHEET.MEMBERS), 7, '예산담당(Y/N)');
  ensureHeader_(ctx.ss.getSheetByName(SHEET.MEMBERS), 8, '알림메일');
  ensureHeader_(ctx.ss.getSheetByName(SHEET.MEMBERS), 9, '채용담당(Y/N)');

  const rows = (list || []).map((m, i) => ({
    order: Number(m.order) || i + 1,
    name: String(m.name || '').trim(),
    email: String(m.email || '').trim().toLowerCase(),
    role: ROLES.indexOf(m.role) >= 0 ? m.role : '팀원',
    write: !!m.write,
    admin: !!m.admin,
    budget: !!m.budget,
    notify: String(m.notify || '').trim().toLowerCase(),
    recruit: !!m.recruit,
  })).filter(m => m.name);

  const names = {};
  rows.forEach(m => {
    if (names[m.name]) throw new Error(`이름이 겹칩니다: ${m.name}. 동명이인은 "김민지A"처럼 구분해 주세요.`);
    names[m.name] = true;
    if (m.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m.email)) throw new Error(`이메일 형식을 확인해 주세요: ${m.name} (${m.email})`);
    if (m.notify && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m.notify)) throw new Error(`알림메일 형식을 확인해 주세요: ${m.name} (${m.notify})`);
  });

  const sh = ctx.ss.getSheetByName(SHEET.MEMBERS);
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 9).clearContent();
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 9).setValues(rows.map(m => [m.order, m.name, m.email, m.role, m.write ? 'Y' : 'N', m.admin ? 'Y' : 'N', m.budget ? 'Y' : 'N', m.notify, m.recruit ? 'Y' : 'N']));
  }
  clearCaches_(ctx);
  // 저장만 하고 공유 상태는 다시 확인하지 않는다 (확인은 "권한 한 번에 적용"이나 "상태 새로고침"에서)
  return adminData_(getContext(), true);
}

function apiSaveMenuAccess(access) {
  const ctx = getContext();
  requireAdmin_(ctx);
  setupMenuSheet_(ctx.ss);
  const sh = ctx.ss.getSheetByName(MENU_SHEET);
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const header = v[0].map(String);
  const out = v.slice(1).map(row => ROLES.map(r => {
    const allowed = access && access[r] ? access[r][String(row[1])] !== false : true;
    return allowed ? 'Y' : 'N';
  }));
  const firstRoleCol = header.indexOf(ROLES[0]) + 1;
  sh.getRange(2, firstRoleCol, out.length, ROLES.length).setValues(out);
  cacheRemove_('menus');
  return { menuAccess: getMenuAccess_() };
}

function apiSaveSettings(s) {
  const ctx = getContext();
  requireAdmin_(ctx);
  const hour = Math.round(Number(s.deadlineHour));
  const remind = Math.round(Number(s.remindHours));
  if (!(hour >= 6 && hour <= 22)) throw new Error('마감 시각은 6~22시 사이로 입력해 주세요.');
  if (!(remind >= 0 && remind <= 48)) throw new Error('미작성 알림은 0~48시간 전으로 입력해 주세요.');
  const extra = String(s.extraCalendars || '').split(/[\s,;]+/).map(x => x.trim()).filter(Boolean);
  if (extra.length > EXTRA_CAL_MAX) throw new Error(`함께 볼 캘린더는 ${EXTRA_CAL_MAX}개까지 넣을 수 있습니다.`);
  // 항목 7개를 시트에 한 번에 쓴다 (예전: 항목마다 읽고 쓰기 7번)
  setConfigValues_({
    [CFG.TEAM]: String(s.team || '').trim(),
    [CFG.DEADLINE_HOUR]: hour,
    [CFG.REMIND_HOURS]: remind,
    [CFG.CALENDAR]: String(s.calendarId || '').trim(),
    [CFG.EXTRA_CAL]: extra.filter((v, i, a) => a.indexOf(v) === i).join(', '),
    [CFG.RECRUIT_CAL]: String(s.recruitCalendarId || '').trim(),
    [CFG.DRIVE_FOLDER]: String(s.folderId || '').trim().replace(/^.*\/folders\//, '').replace(/[?#].*$/, ''),
  });
  // 회의 요일: 화면에서 보낸 경우에만 바꾼다 (예전 화면이 보낸 저장은 그대로 둔다)
  if (s.meetingDay !== undefined && s.meetingDay !== null && s.meetingDay !== '') setConfigValues_({ [CFG.MEETING_DAY]: MEET_DAY_NAMES[Number(s.meetingDay) - 1] || '없음' });
  bumpCalendar_(); // 달력을 새로 읽게
  clearCaches_(ctx);
  return adminData_(getContext(), false);
}

function clearCaches_(ctx) {
  cacheRemove_([CK.members(ctx), CK.hr(ctx), CK.budget, CK.board, CK.rules, CK.minutes, 'menus', CTX_KEY]);
}

/* ---------- 권한 한 번에 적용 ---------- */

/** 결과: { log: [{ok, text}], data } */
function apiApplyPermissions() {
  const ctx = getContext();
  requireAdmin_(ctx);
  const log = [];
  const ok = text => log.push({ ok: true, text: text });
  const warn = text => log.push({ ok: false, text: text });
  const people = ctx.members.filter(m => m.email);
  ctx.members.filter(m => !m.email).forEach(m => warn(`${m.name}: 이메일이 없어 건너뛰었습니다.`));

  // 1. 스프레드시트
  const file = DriveApp.getFileById(ctx.ss.getId());
  const fileOwner = file.getOwner() ? file.getOwner().getEmail().toLowerCase() : '';
  const fileEditors = file.getEditors().map(u => u.getEmail().toLowerCase());
  people.forEach(m => {
    const e = m.email.toLowerCase();
    if (e === fileOwner || fileEditors.indexOf(e) >= 0) return;
    try { file.addEditor(e); ok(`${m.name}: 스프레드시트 편집 권한을 줬습니다.`); }
    catch (err) { warn(`${m.name}: 스프레드시트 공유 실패 (${err.message})`); }
  });

  // 2. 첨부 폴더
  const folderId = String(ctx.cfg[CFG.DRIVE_FOLDER] || '').trim();
  if (!folderId) {
    warn('첨부 폴더 ID가 비어 있어 폴더 공유를 건너뛰었습니다.');
  } else {
    try {
      const folder = DriveApp.getFolderById(folderId);
      const owner = folder.getOwner() ? folder.getOwner().getEmail().toLowerCase() : '';
      const editors = folder.getEditors().map(u => u.getEmail().toLowerCase());
      people.forEach(m => {
        const e = m.email.toLowerCase();
        if (e === owner || editors.indexOf(e) >= 0) return;
        try { folder.addEditor(e); ok(`${m.name}: 첨부 폴더 편집 권한을 줬습니다.`); }
        catch (err) { warn(`${m.name}: 첨부 폴더 공유 실패 (${err.message})`); }
      });
    } catch (err) {
      warn('첨부 폴더에 접근할 수 없어 폴더 공유를 건너뛰었습니다.');
    }
  }

  // 3. 팀 캘린더
  const calId = String(ctx.cfg[CFG.CALENDAR] || '').trim();
  if (!calId) {
    warn('팀 캘린더 ID가 비어 있어 캘린더 공유를 건너뛰었습니다.');
  } else {
    try {
      const acl = {};
      (Calendar.Acl.list(calId).items || []).forEach(r => {
        if (r.scope && r.scope.type === 'user') acl[String(r.scope.value).toLowerCase()] = r.role;
      });
      people.forEach(m => {
        const e = m.email.toLowerCase();
        if (acl[e] === 'owner' || acl[e] === 'writer') return;
        try {
          Calendar.Acl.insert({ role: 'writer', scope: { type: 'user', value: e } }, calId, { sendNotifications: false });
          ok(`${m.name}: 팀 캘린더 "일정 변경" 권한을 줬습니다.`);
        } catch (err) {
          warn(`${m.name}: 캘린더 공유 실패 (${err.message})`);
        }
      });
    } catch (err) {
      warn(/Calendar is not defined/.test(String(err))
        ? '캘린더 공유를 하려면 Apps Script에서 고급 서비스 "Google Calendar API"를 켜야 합니다.'
        : '팀 캘린더 공유 설정을 바꿀 수 없습니다. 캘린더 소유자가 실행해 주세요.');
    }
  }

  // 4. 입력시트 + 시트 보호
  try {
    const missing = applyProtections_(ctx);
    ok('입력시트와 시트 보호를 적용했습니다.');
    missing.forEach(n => warn(`${n}: 이메일이 없어 입력시트를 본인 전용으로 잠그지 못했습니다.`));
  } catch (err) {
    warn(`시트 보호 적용 실패 (${err.message})`);
  }

  clearCaches_(ctx);
  if (!log.some(l => l.ok && /권한을 줬습니다/.test(l.text))) ok('새로 줄 공유 권한은 없었습니다. 모두 이미 공유되어 있습니다.');
  return { log: log, data: adminData_(getContext(), false) };
}

/** 팀원을 뺄 때 시트·폴더·캘린더 접근 해제 (소유자와 본인은 건드리지 않는다) */
function apiRevokeAccess(email) {
  const ctx = getContext();
  const me = requireAdmin_(ctx);
  const e = String(email || '').trim().toLowerCase();
  if (!e) throw new Error('이메일이 없습니다.');
  if (e === me.email) throw new Error('본인의 접근은 해제할 수 없습니다.');
  const log = [];

  const file = DriveApp.getFileById(ctx.ss.getId());
  if (file.getOwner() && file.getOwner().getEmail().toLowerCase() === e) throw new Error('스프레드시트 소유자의 접근은 해제할 수 없습니다.');
  try { file.removeEditor(e); } catch (err) { /* 편집자가 아님 */ }
  try { file.removeViewer(e); } catch (err) { /* 뷰어가 아님 */ }
  log.push({ ok: true, text: '스프레드시트 접근을 해제했습니다.' });

  const folderId = String(ctx.cfg[CFG.DRIVE_FOLDER] || '').trim();
  if (folderId) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      try { folder.removeEditor(e); } catch (err) { /* 편집자가 아님 */ }
      try { folder.removeViewer(e); } catch (err) { /* 뷰어가 아님 */ }
      log.push({ ok: true, text: '첨부 폴더 접근을 해제했습니다.' });
    } catch (err) {
      log.push({ ok: false, text: '첨부 폴더 접근 해제 실패' });
    }
  }

  const calId = String(ctx.cfg[CFG.CALENDAR] || '').trim();
  if (calId) {
    try {
      Calendar.Acl.remove(calId, 'user:' + e);
      log.push({ ok: true, text: '팀 캘린더 공유를 해제했습니다.' });
    } catch (err) {
      log.push({ ok: false, text: '팀 캘린더 공유 해제 실패 (이미 해제되었거나 권한 없음)' });
    }
  }
  return { log: log, data: adminData_(getContext(), false) };
}

// ===================================================================
// WebApp.gs
// ===================================================================

/**
 * 웹앱 (대시보드 화면)
 *
 * 배포: Apps Script 편집기 > 배포 > 새 배포 > 웹 앱
 *   - 다음 사용자 인증 정보로 실행: "웹 앱에 액세스하는 사용자"
 *   - 액세스 권한: 조직 내 모든 사용자 또는 "Google 계정이 있는 모든 사용자"
 * 접속한 사람의 이메일로 [팀원] 시트에서 이름/역할을 찾고, 시트 보호 권한도 그대로 적용된다.
 */

function doGet() {
  // 첫 화면 데이터를 페이지에 같이 실어 보낸다 (화면이 뜬 뒤 서버를 한 번 더 부르지 않도록).
  // 단, 캐시가 비어 시트를 여러 번 읽어야 하면 기다리지 않고 페이지부터 보낸다 →
  // 화면은 이 기기에 남겨 둔 마지막 화면(같은 계정일 때만)을 먼저 보여주고, 최신 데이터는 따로 받는다
  let boot = 'null', who = '';
  try { who = (Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { /* 모르면 마지막 화면을 쓰지 않는다 */ }
  try {
    if (bootReady_()) boot = inlineJson_(apiBootstrap());
  } catch (e) { /* 실패하면 화면이 열린 뒤 다시 불러온다 */ }
  const html = HtmlService.createHtmlOutputFromFile('App').getContent()
    .replace('/*BOOT*/null', () => boot)
    .replace("/*WHO*/''", () => inlineJson_(who));
  return HtmlService.createHtmlOutput(html)
    .setTitle('인사팀 업무관리')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    // 휴대폰 홈 화면에 추가했을 때 앱처럼 보이게
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes');
}

/** <script> 안에 그대로 넣어도 안전한 JSON */
function inlineJson_(value) {
  return JSON.stringify(value).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
}

/**
 * 첫 화면에 필요한 캐시가 (거의) 다 있는지. 접속자 확인용 값(설정·팀원·메뉴 권한·소유자)이 비었거나
 * 화면 데이터가 두 부분 넘게 비었으면 false → 페이지부터 보낸다 (한두 부분은 그냥 읽는 편이 빠르다)
 */
function bootReady_() {
  cachePrefetch_([CTX_KEY, CK.owner, 'menus', CK.budget, CK.board, CK.rules, CK.minutes, CK.pastWeeks]);
  if (!cacheGet_(CTX_KEY) || !cacheGet_('menus') || !cacheGet_(CK.owner)) return false;
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  const can = k => me.menus.indexOf(k) >= 0;
  const keys = [];
  if (can('weekly')) keys.push(CK.members(ctx), CK.hr(ctx), CK.minutes, CK.pastWeeks);
  if (can('budget')) keys.push(CK.budget);
  if (can('board')) keys.push(CK.board);
  if (can('rules')) keys.push(CK.rules);
  cachePrefetch_(keys);
  return keys.filter(k => !cacheGet_(k)).length <= 1;
}

/* ---------- 캐시 ----------
 * 화면을 열 때마다 시트 전체를 다시 읽지 않도록 캐시한다 (팀 전체가 공유). 첫 화면에 쓰는 값은 2시간, 나머지는 30분.
 * 웹앱에서 저장하면 해당 부분 캐시를 바로 갱신하고, 시트를 직접 고친 내용은 매시간 자동 실행 때(최대 1시간 뒤) 반영된다.
 * (매시간 자동 실행이 캐시를 미리 채워 두어, 낮에는 첫 접속도 시트를 읽지 않는다)
 * 캐시 한 칸은 100KB까지라, 팀원·게시글·예산 내역이 쌓여 커지면 여러 칸에 나눠 담는다.
 * 한 번 실행하는 동안 읽은 값은 CACHE_MEMO 에 기억하고, 여러 칸은 cachePrefetch_ 로 한 번에 읽는다 (캐시 왕복을 줄인다).
 */

const CACHE_TTL = 1800; // 30분. 웹앱에서 저장하면 바로 고치므로, 시트를 직접 고친 내용만 늦게 보인다
// 첫 화면에 쓰는 값은 2시간 담아 두고 매시간 자동 실행이 새로 읽어 다시 넣는다 → 낮에는 첫 접속도 시트를 읽지 않는다
// (시트를 직접 고친 내용은 다음 매시간 실행 때, 최대 1시간 안에 반영된다)
const WARM_TTL = 7200;
const CACHE_CHUNK = 30000; // 글자 수 (한글 3바이트 기준 90KB)
const CK = {
  members: ctx => 'members:' + ctx.thisWeek.key,
  hr: ctx => 'hr:' + ctx.thisWeek.key,
  budget: 'budget',
  board: 'board',
  rules: 'rules',
  minutes: 'minutes',
  owner: 'owner',
  pastWeeks: 'pastWeeks', // 보관된 주간보고 목록 (Report.gs)
};
const CACHE_MEMO = {}; // 키 → 캐시 문자열 (없으면 null). 이번 실행 동안만

function cached_(key, build, ttl) {
  try {
    const hit = cacheGet_(key);
    if (hit) return JSON.parse(hit);
  } catch (e) { /* 캐시 오류는 무시하고 새로 읽는다 */ }
  const value = build();
  putCache_(key, value, ttl);
  return value;
}

function putCache_(key, value, ttl) {
  try {
    const text = JSON.stringify(value);
    CACHE_MEMO[key] = text;
    const cache = CacheService.getDocumentCache();
    ttl = ttl || ttlOf_(key);
    if (text.length <= CACHE_CHUNK) return cache.put(key, text, ttl);
    // 큰 값: key#0, key#1 … 에 나눠 담고 key 에는 조각 수만 적는다
    const parts = {};
    let n = 0;
    for (let i = 0; i < text.length; i += CACHE_CHUNK) parts[key + '#' + n++] = text.slice(i, i + CACHE_CHUNK);
    parts[key] = '#chunks:' + n;
    cache.putAll(parts, ttl);
  } catch (e) { /* 캐시할 수 없으면 건너뛴다 */ }
}

/** 첫 화면에 쓰는 키(매시간 다시 채움)는 2시간, 나머지는 30분 */
function ttlOf_(key) {
  return key === CTX_KEY || key === 'menus' || [CK.budget, CK.board, CK.rules, CK.minutes].indexOf(key) >= 0 || /^(members|hr):/.test(key)
    ? WARM_TTL : CACHE_TTL;
}

/** 나눠 담은 값의 조각 키 목록 (나눠 담지 않았으면 null) */
function chunkKeys_(key, head) {
  if (!head || head.indexOf('#chunks:') !== 0) return null;
  const keys = [];
  for (let i = 0, n = Number(head.slice(8)); i < n; i++) keys.push(key + '#' + i);
  return keys;
}

/** 캐시 문자열 (나눠 담은 값은 다시 잇는다). 없거나 조각이 빠졌으면 null */
function cacheGet_(key) {
  if (key in CACHE_MEMO) return CACHE_MEMO[key];
  const cache = CacheService.getDocumentCache();
  const head = cache.get(key);
  const keys = chunkKeys_(key, head);
  let text = head;
  if (keys) {
    const got = cache.getAll(keys);
    text = keys.every(k => got[k] != null) ? keys.map(k => got[k]).join('') : null;
  }
  CACHE_MEMO[key] = text;
  return text;
}

/** 여러 키를 한 번에 읽어 둔다 (나눠 담은 값은 조각도 한 번 더 모아서) */
function cachePrefetch_(keys) {
  const want = keys.filter(k => !(k in CACHE_MEMO));
  if (!want.length) return;
  try {
    const cache = CacheService.getDocumentCache();
    const got = cache.getAll(want);
    const split = {};
    want.forEach(k => {
      const ks = chunkKeys_(k, got[k]);
      if (ks) split[k] = ks; else CACHE_MEMO[k] = got[k] != null ? got[k] : null;
    });
    const all = [].concat.apply([], Object.keys(split).map(k => split[k]));
    if (!all.length) return;
    const more = cache.getAll(all);
    Object.keys(split).forEach(k => {
      CACHE_MEMO[k] = split[k].every(x => more[x] != null) ? split[k].map(x => more[x]).join('') : null;
    });
  } catch (e) { /* 못 읽은 키는 쓸 때 하나씩 읽는다 */ }
}

/** 캐시 지우기 (이번 실행에서 기억한 값도 같이) */
function cacheRemove_(keys) {
  keys = [].concat(keys);
  keys.forEach(k => { delete CACHE_MEMO[k]; if (k === CTX_KEY) BASE_MEMO = null; });
  try { CacheService.getDocumentCache().removeAll(keys); } catch (e) { /* 캐시 없음 */ }
}

/** 짧은 표시값(달력 버전, 맞춘 시각 등)을 그대로 넣는다 */
function cachePutRaw_(key, text, ttl) {
  CACHE_MEMO[key] = text;
  try { CacheService.getDocumentCache().put(key, text, ttl); } catch (e) { /* 캐시 없음 */ }
}

/** 캐시에 든 값의 지문 → 자동 갱신 때 바뀐 부분만 보낸다 */
function cacheVer_(key) {
  const text = CACHE_MEMO[key];
  return text ? digest_(text) : 'n' + Date.now(); // 캐시에 못 넣은 값은 늘 새로 보낸다
}

function digest_(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8)).slice(0, 16);
}

/** 첫 화면·자동 갱신에서 쓰는 캐시 키를 한 번에 읽어 두고 컨텍스트를 돌려준다 */
function warmContext_() {
  cachePrefetch_([CTX_KEY, CK.owner, 'menus', CK.budget, CK.board, CK.rules, CK.minutes, CK.pastWeeks]);
  const ctx = getContext();
  cachePrefetch_([CK.members(ctx), CK.hr(ctx)]);
  return ctx;
}

/** 매시간 자동 실행 때 화면 데이터를 미리 읽어 캐시에 넣는다 → 아침 첫 접속도 시트를 읽지 않고 바로 뜬다 */
function warmCaches_(ctx) {
  const ttl = WARM_TTL;
  // 접속자 확인에 쓰는 값(설정·공휴일·팀원, 메뉴 권한, 소유자)도 새로 읽어 다시 넣는다 (30분 뒤 비는 일이 없게)
  try {
    const base = { cfg: getConfig(), holidays: Array.from(getHolidaySet()), members: getMembers() };
    putCache_(CTX_KEY, base, ttl);
    BASE_MEMO = base;
    ctx = getContext();
  } catch (e) { /* 다음 시간에 다시 */ }
  try { putCache_('menus', readMenuAccess_(), ttl); } catch (e) { /* 다음 시간에 다시 */ }
  try { putCache_(CK.owner, readOwnerEmail_(), 21600); } catch (e) { /* 다음 시간에 다시 */ }
  const ss = ctx.ss;
  [
    [CK.members(ctx), () => readMembers_(ctx)],
    [CK.hr(ctx), () => readHr_(ctx)],
    [CK.budget, () => readBudget_(ss)],
    [CK.board, () => readBoard_(ss)],
    [CK.rules, () => readRules_(ss)],
    [CK.minutes, () => readMinutes_(ss)],
  ].forEach(([key, read]) => {
    try { putCache_(key, read(), ttl); } catch (e) { /* 한 부분이 실패해도 나머지는 채운다 */ }
  });
  try { putCache_(CK.pastWeeks, listPastWeeks_(ctx), PAST_TTL); } catch (e) { /* 다음 시간에 다시 */ }
}

/* ---------- 조회 ---------- */

/**
 * 메뉴별 화면 데이터 (권한 있는 것만). have: 화면이 가진 지문 — 같은 부분은 빼고 보낸다.
 * 돌려주는 ver 에 각 부분의 지문이 들어 있다.
 */
function screenParts_(ctx, me, have) {
  const can = k => me.menus.indexOf(k) >= 0;
  const ss = ctx.ss;
  const out = { ver: {} };
  const part = (name, key, build) => {
    // 화면이 가진 것과 같으면 캐시 글자를 풀지도 않고 지문만 돌려준다
    let text = null;
    try { text = cacheGet_(key); } catch (e) { /* 캐시 오류 → 아래에서 새로 읽는다 */ }
    if (text && have && have[name] && have[name] === digest_(text)) { out.ver[name] = have[name]; return; }
    const value = cached_(key, build);
    out.ver[name] = cacheVer_(key);
    if (!have || have[name] !== out.ver[name]) {
      const t = trimPart_(name, value); // 회의록·게시판·예산 내역은 최근 것만
      out[name] = t.value;
      (out.more = out.more || {})[name] = t.more;
    }
  };
  if (can('weekly')) {
    part('members', CK.members(ctx), () => readMembers_(ctx));
    part('hr', CK.hr(ctx), () => readHr_(ctx));
    part('minutes', CK.minutes, () => readMinutes_(ss));
  }
  if (can('budget')) part('budget', CK.budget, () => readBudget_(ss));
  if (can('board')) part('board', CK.board, () => readBoard_(ss));
  if (can('rules')) part('rules', CK.rules, () => readRules_(ss));
  return out;
}

/** 화면 전체 데이터. google.script.run 은 Date를 넘길 수 없어 문자열로 변환한다. */
function apiBootstrap() {
  const ctx = warmContext_();
  const base = baseData_(ctx);
  const can = k => base.me.menus.indexOf(k) >= 0;
  // 권한 없는 메뉴의 데이터는 아예 보내지 않는다
  return Object.assign(base, {
    members: [], hr: { thisWeek: [], nextWeek: [] }, budget: { accounts: [], requests: [] }, board: [], rules: [], minutes: [],
    people: can('weekly') ? ctx.members.filter(m => m.name).map(m => m.name) : [], // 회의록 담당 고르기용 (주간보고를 안 쓰는 팀장도 포함)
    pastWeeks: can('weekly') ? cached_(CK.pastWeeks, () => listPastWeeks_(ctx), PAST_TTL) : [], // 지난 주간보고 고르기
    dash: readDashPrefs_(), // 내 대시보드 꾸미기 (사람마다)
  }, screenParts_(ctx, base.me, null));
}

/* ---------- 내 대시보드 꾸미기: 보일 칸·순서 (접속한 사람의 사용자 속성에 저장 → PC·휴대폰 같이) ---------- */
const DASH_KEY = 'dashPrefs';
function readDashPrefs_() {
  try {
    const v = JSON.parse(PropertiesService.getUserProperties().getProperty(DASH_KEY) || 'null');
    return v && typeof v === 'object' ? v : null;
  } catch (e) { return null; }
}
function apiSaveDash(prefs) {
  const ids = a => (Array.isArray(a) ? a : []).map(String).filter(x => /^[a-z0-9-]{1,20}$/.test(x)).slice(0, 30);
  const props = PropertiesService.getUserProperties();
  if (!prefs) { props.deleteProperty(DASH_KEY); return null; } // 기본으로
  const size = {};
  Object.keys(prefs.size || {}).slice(0, 30).forEach(k => { const v = Number(prefs.size[k]); if (/^[a-z0-9-]{1,20}$/.test(k) && [4, 6, 8, 12].indexOf(v) >= 0) size[k] = v; }); // 1/3 · 1/2 · 2/3 · 전체
  const h = {};
  Object.keys(prefs.h || {}).slice(0, 30).forEach(k => { const v = Number(prefs.h[k]); if (/^[a-z0-9-]{1,20}$/.test(k) && v === Math.round(v) && v >= 2 && v <= 5) h[k] = v; }); // 높이(칸 2~5)
  const clean = { order: ids(prefs.order), hide: ids(prefs.hide), size: size, h: h };
  props.setProperty(DASH_KEY, JSON.stringify(clean));
  return clean;
}

/** 화면을 열어 둔 동안 1분마다: 다른 사람이 저장해 지문이 바뀐 부분만 보낸다 (안 바뀌면 지문만) */
function apiRefresh(have) {
  const ctx = warmContext_();
  return screenParts_(ctx, currentMember_(ctx.members), have || {});
}

/** 매번 계산해도 가벼운 부분 (접속자, 주차) */
function baseData_(ctx) {
  const me = currentMember_(ctx.members);
  return {
    team: ctx.cfg[CFG.TEAM] || '',
    // 스프레드시트 바로가기는 관리자에게만
    sheetUrl: me.isAdmin ? ctx.ss.getUrl() : '',
    me: me,
    week: {
      key: ctx.thisWeek.key,
      thisLabel: ctx.thisWeek.label,
      nextLabel: ctx.nextWeek.label,
      deadlineIso: ctx.deadline.toISOString(),
      deadlineText: `${fmt(ctx.deadline, 'M/dd')} (${DAY_KO[ctx.deadline.getDay()]}) ${hourKo(ctx.deadline.getHours())}`,
      title: `${ctx.cfg[CFG.TEAM] || ''} 주간업무 ${deadlineText(ctx)}`,
      thisStart: ymd(ctx.thisWeek.start),
      thisEnd: ymd(ctx.thisWeek.end),
      afterLabel: ctx.afterWeek.label,
    },
    ruleCategories: RULES.CATEGORIES,
    hrCategories: HR.CATEGORIES,
    // 팀 캘린더가 따로 있으면 일정 추가 때 "팀 / 내 캘린더(나만 보기)"를 고른다
    teamCalendar: teamCalendarSet_(ctx),
    // 채용담당이고 채용 캘린더가 정해져 있으면 [일정]에서 채용 캘린더를 보고 쓸 수 있다
    recruitCalendar: canRecruitCal_(ctx, me),
    mail: mailPrefs_(ctx, me),
  };
}

/** 내 알림 메일: 나에게 해당하는 종류 + 끈 종류 + 받을 주소 (고를 수 있는 주소 목록 포함) */
function mailPrefs_(ctx, me) {
  const m = ctx.members.find(x => x.email && x.email.toLowerCase() === me.email) || {};
  const kinds = [];
  if (me.writer) kinds.push('remind');
  if (me.isLeader) kinds.push('close');
  if (me.recruiter) kinds.push('recruit');
  const p = mailPrefMap_()[me.email] || parseMailPref_('', '');
  const base = [m.email, m.notify].map(x => String(x || '').toLowerCase()).filter(Boolean);
  const choices = base.concat(p.extra || []).filter((v, i, a) => a.indexOf(v) === i);
  return {
    kinds: kinds.map(k => ({ key: k, label: MAIL_KINDS[k] })),
    off: p.off || [],
    to: (p.to && p.to.length ? p.to : [String(m.notify || m.email || '').toLowerCase()]).filter(Boolean),
    choices: choices.map(a => ({ address: a, label: a === String(m.email || '').toLowerCase() ? '구글 계정' : a === String(m.notify || '').toLowerCase() ? '회사 메일 (관리자 등록)' : '직접 추가' })),
  };
}

/** 내 알림 메일 저장. off: 끌 종류, to: 받을 주소, extra: 직접 추가한 주소 */
function apiSaveMailPrefs(off, to, extra) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  if (!me.email || !me.name) throw new Error('[팀원] 시트에 등록된 사람만 설정할 수 있습니다.');
  const ok = a => /^[^@\s,]+@[^@\s,]+\.[^@\s,]+$/.test(a);
  const clean = list => (list || []).map(x => String(x || '').trim().toLowerCase()).filter((v, i, a) => v && a.indexOf(v) === i);
  const keys = clean(off).filter(k => MAIL_KINDS[k]);
  const ex = clean(extra);
  const bad = ex.concat(clean(to)).find(a => !ok(a));
  if (bad) throw new Error(`메일 주소 형식을 확인해 주세요: ${bad}`);
  if (ex.length > MAIL_MAX_ADDR) throw new Error(`직접 추가하는 주소는 ${MAIL_MAX_ADDR}개까지입니다.`);
  const m = ctx.members.find(x => x.email && x.email.toLowerCase() === me.email) || {};
  const allowed = [m.email, m.notify].map(x => String(x || '').toLowerCase()).filter(Boolean).concat(ex);
  const dest = clean(to).filter(a => allowed.indexOf(a) >= 0);
  if (!dest.length) throw new Error('받을 주소를 하나 이상 골라 주세요.');
  const props = PropertiesService.getDocumentProperties();
  props.setProperty(MAIL_PREF_PREFIX + me.email, JSON.stringify({ off: keys, to: dest, extra: ex }));
  props.deleteProperty(MAIL_OFF_PREFIX + me.email); // 예전 형식 정리
  MAIL_PREF_CACHE = null;
  return { mail: mailPrefs_(ctx, me) };
}

function readMembers_(ctx) {
  return ctx.members.filter(m => m.write).map(m => readMember_(ctx, m.name));
}

/** keep: 휴가·강조를 다시 읽지 않고 그대로 쓸 예전 값 (입력시트만 바뀐 저장일 때) */
function readMember_(ctx, name, keep) {
  const input = readInput(ctx.ss, name);
  return {
    name: name,
    hasSheet: input.exists,
    done: input.done,
    note: input.note,
    thisWeek: input.thisWeek.map(toClientItem_),
    nextWeek: input.nextWeek.map(toClientItem_),
    // 캘린더·휴가 등록에서 자동으로 붙는 휴무 (이번 주~다음 주 / 미리 쓰기는 다음 주~다다음 주)
    leaves: keep ? keep.leaves : memberLeaves_(ctx, name, ctx.thisWeek.monday, 2),
    preLeaves: keep ? keep.preLeaves : memberLeaves_(ctx, name, ctx.nextWeek.monday, 2),
    // 팀장이 굵게 표시한 업무
    marks: keep ? keep.marks : (marksOf_(ctx)[name] || { thisWeek: [], nextWeek: [] }),
    pre: {
      exists: input.pre.exists,
      note: input.pre.note,
      thisWeek: input.pre.thisWeek.map(toClientItem_),
      nextWeek: input.pre.nextWeek.map(toClientItem_),
    },
  };
}

/**
 * 팀원 한 명만 다시 읽어 캐시를 고치고, 화면에 돌려줄 조각을 만든다.
 * inputOnly: 입력시트만 바뀐 저장(내 주간업무·미리 쓰기) → 휴가·강조 시트는 다시 읽지 않는다
 */
function memberPatch_(ctx, name, inputOnly) {
  const key = CK.members(ctx);
  let built = false;
  const list = cached_(key, () => { built = true; return readMembers_(ctx); });
  const i = list.findIndex(m => m.name === name);
  if (built && i >= 0) return { memberPatch: list[i] }; // 방금 전부 새로 읽었다
  const patch = readMember_(ctx, name, inputOnly && i >= 0 ? list[i] : null);
  if (i >= 0) list[i] = patch; else list.push(patch);
  putCache_(key, list);
  return { memberPatch: patch };
}

/** 저장 후 바뀐 부분만 새로 읽어 캐시에 넣고 화면에 돌려준다 */
function refreshPart_(part) {
  const ss = SpreadsheetApp.getActive();
  const readers = { budget: readBudget_, board: readBoard_, rules: readRules_ };
  const value = readers[part](ss);
  putCache_(CK[part], value);
  const t = trimPart_(part, value);
  const out = { more: {}, ver: {} };
  out[part] = t.value;
  out.more[part] = t.more;
  out.ver[part] = cacheVer_(CK[part]); // 방금 읽은 최신 → 화면은 다음 자동 갱신 때 이 부분을 다시 받지 않는다
  return out;
}

/* ---------- 첫 화면에는 최근 것만 ----------
 * 회의록·게시판·예산 신청 내역은 쓸수록 쌓인다. 첫 화면·자동 갱신·저장 결과에는 최근 것만 보내고
 * (more: 덜 보낸 개수 등), 화면에서 [더 보기]·검색·이전 달을 고르면 apiOlder 로 전체를 받는다.
 *  - 회의록: 최근 12개  - 게시판: 상단 고정 글 + 최근 40개  - 예산: 최근 6개월(이번 달 포함)과 그 뒤 달
 */
const TRIM = { minutes: 12, board: 40, budgetMonths: 6 };
function trimPart_(name, value) {
  if (name === 'minutes' && value.length > TRIM.minutes) {
    return { value: value.slice(0, TRIM.minutes), more: { n: value.length - TRIM.minutes } };
  }
  if (name === 'board') {
    let n = 0;
    const keep = value.filter(p => p.pinned || n++ < TRIM.board);
    if (keep.length === value.length) return { value: value, more: null };
    const kept = {};
    keep.forEach(p => { kept[p.id] = true; });
    const by = {}; // 분류별로 덜 보낸 개수 (분류 단추의 숫자용)
    value.forEach(p => { if (!kept[p.id]) by[p.category] = (by[p.category] || 0) + 1; });
    return { value: keep, more: { n: value.length - keep.length, by: by } };
  }
  if (name === 'budget') {
    const now = new Date();
    const cut = fmt(new Date(now.getFullYear(), now.getMonth() - (TRIM.budgetMonths - 1), 1), 'yyyy-MM');
    const reqs = value.requests || [];
    const keep = reqs.filter(r => !r.month || r.month >= cut);
    if (keep.length === reqs.length) return { value: value, more: null };
    const months = {}; // 덜 보낸 달별 건수 (달 고르기 목록용)
    reqs.forEach(r => { if (r.month && r.month < cut) months[r.month] = (months[r.month] || 0) + 1; });
    return { value: Object.assign({}, value, { requests: keep }), more: { n: reqs.length - keep.length, months: months, cut: cut } };
  }
  return { value: value, more: null };
}

/** [더 보기]·검색·이전 달: 첫 화면에서 뺀 이전 것까지 전부 (minutes | board | budget) */
function apiOlder(part) {
  const menu = { minutes: 'weekly', board: 'board', budget: 'budget' }[part];
  if (!menu) throw new Error('알 수 없는 목록입니다.');
  const ctx = warmContext_();
  requireMenu_(currentMember_(ctx.members), menu);
  const ss = ctx.ss;
  const read = { minutes: () => readMinutes_(ss), board: () => readBoard_(ss), budget: () => readBudget_(ss) }[part];
  const out = { ver: {} };
  out[part] = cached_(CK[part], read);
  out.ver[part] = cacheVer_(CK[part]);
  return out;
}

function toClientItem_(item) {
  const due = item.due;
  return {
    task: item.task,
    due: formatDue(due),
    dueIso: due instanceof Date ? ymd(due) : '',
    imp: !!item.imp, // 담당자가 표시한 중요 업무 → 팀 주간보고에서 굵게
  };
}

/** 접속자 → 팀원 정보 (같은 실행에서 같은 팀원 목록이면 한 번만 계산한다) */
let ME_MEMO = null;
function currentMember_(members) {
  if (ME_MEMO && ME_MEMO.list === members) return ME_MEMO.me;
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  const m = members.find(x => x.email && x.email.toLowerCase() === email);
  const owner = ownerEmail_();
  const isAdmin = (!!owner && owner === email) || !!(m && m.admin);
  const me = {
    email: email,
    name: m ? m.name : '',
    role: m ? m.role : '',
    writer: !!(m && m.write),
    isLeader: !!(m && m.role === '팀장'),
    isAdmin: isAdmin,
    // 예산담당자: 예산 메뉴 + [월별 정리]·[예산 설정] 탭 (관리 메뉴·스프레드시트 바로가기는 관리자만)
    budgetManager: !!(m && m.budget),
    recruiter: !!(m && m.recruit),
  };
  me.menus = allowedMenus_(me);
  ME_MEMO = { list: members, me: me };
  return me;
}

function readBudget_(ss) {
  // 예전 양식이면 코스트 + 계정코드 + 계정과목 양식으로 바꾼다 (권한이 없으면 관리자가 "권한 한 번에 적용" 때 바뀐다)
  try { migrateBudgetOnce_(ss); } catch (e) { /* 권한 없음 */ }
  const reqSh = ss.getSheetByName(BUDGET.SHEET);
  const reqRows = reqSh && reqSh.getLastRow() >= 2
    ? reqSh.getRange(2, 1, reqSh.getLastRow() - 1, BCOL.MONTH).getValues()
    : [];

  const lists = readBudgetLists_(ss);
  const accounts = getAccounts_(lists); // 신청할 수 있는 코스트 × 계정과목 (편성 예산 없이)
  // 계정코드가 비어 있는 예전 신청은 계정과목 목록의 코드로 보여준다
  const codeOf = (cost, name, v) => String(v || '').trim()
    || (lists.acctList.find(a => a.name === String(name).trim()) || {}).code || '';
  return {
    accounts: accounts,
    costs: lists.costs,       // 코스트센터 목록 [{code, name}]
    acctList: lists.acctList, // 계정과목 목록 [{code, name}]
    requests: reqRows
      .map((r, i) => ({ r: r, row: i + 2 }))
      .filter(x => String(x.r[0]).trim() && String(x.r[BCOL.CANCELED - 1]).toUpperCase() !== 'Y')
      .map(x => ({
        row: x.row,
        id: String(x.r[0]),
        date: x.r[1] instanceof Date ? fmt(x.r[1], 'yyyy-MM-dd HH:mm') : String(x.r[1]),
        req: String(x.r[2]),
        fromCost: String(x.r[BCOL.FROM_COST - 1]).trim(),
        fromCode: codeOf(x.r[BCOL.FROM_COST - 1], x.r[BCOL.FROM - 1], x.r[BCOL.FROM_CODE - 1]),
        from: String(x.r[BCOL.FROM - 1]).trim(),
        toCost: String(x.r[BCOL.TO_COST - 1]).trim(),
        toCode: codeOf(x.r[BCOL.TO_COST - 1], x.r[BCOL.TO - 1], x.r[BCOL.TO_CODE - 1]),
        to: String(x.r[BCOL.TO - 1]).trim(),
        amount: Number(x.r[BCOL.AMOUNT - 1]) || 0,
        reason: String(x.r[BCOL.REASON - 1]),
        month: monthOfRow_(x.r),
      }))
      .reverse(),
    months: budgetMonths_(new Date()),
  };
}

/* ---------- 내 주간업무 저장 ---------- */

/**
 * payload: { thisWeek:[{task, due}], nextWeek:[...], note, done }
 * due: 'yyyy-mm-dd' | '지속' | ''
 */
function apiSaveMyWeek(payload) {
  const ctx = getContext();
  const me = writerFor_(ctx, payload && payload.as);

  const sh = ctx.ss.getSheetByName(SHEET.INPUT_PREFIX + me.name) || createMyInputSheet_(ctx, me);

  const toRows = list => (list || [])
    .filter(x => String(x.task || '').trim())
    .slice(0, INPUT.ROWS)
    .map(x => [String(x.task).trim(), parseDue_(x.due), x.imp ? INPUT.IMP_MARK : '']);

  const thisRows = padRows_(toRows(payload.thisWeek));
  const nextRows = padRows_(toRows(payload.nextWeek));

  // 지우기+쓰기를 한 번에: 빈 줄까지 채워 금주(A:C)·차주(D:F)를 통째로 덮어쓰고, 작성완료(B2)·특이사항(B3)도 한 번에
  sh.getRange(INPUT.FIRST_ROW, 1, INPUT.ROWS, 6).setValues(thisRows.map((r, i) => r.concat(nextRows[i])));
  sh.getRange(`${INPUT.DONE_CELL}:${INPUT.NOTE_CELL}`).setValues([[!!payload.done], [String(payload.note || '').trim()]]);
  return memberPatch_(ctx, me.name, true);
}

/**
 * 누구의 주간업무를 저장하나: 보통은 본인, 관리자는 다른 팀원 것을 대신 쓸 수 있다 (as = 팀원 이름).
 * 입력시트는 본인 + 관리자만 편집할 수 있게 잠겨 있으므로 대신 쓰기도 관리자만.
 */
function writerFor_(ctx, as) {
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  const name = String(as || '').trim();
  if (name && name !== me.name) {
    if (!me.isAdmin) throw new Error('다른 사람의 주간업무는 관리자만 대신 작성할 수 있습니다.');
    const m = ctx.members.find(x => x.name === name);
    if (!m || !m.write) throw new Error(`${name}님은 작성 대상 팀원이 아닙니다.`);
    return { email: m.email || '', name: m.name, writer: true, isAdmin: false, proxy: me.name };
  }
  if (!me.writer) throw new Error('작성 대상 팀원으로 등록되어 있지 않습니다. 관리자에게 [팀원] 시트 등록을 요청하세요.');
  return me;
}

/**
 * 팀원 목록에는 있는데 입력시트가 아직 없으면(권한 적용 전) 저장할 때 바로 만든다.
 * 본인과 관리자만 편집할 수 있게 잠그고, 다음 보고서 갱신 때 주간보고에 들어간다.
 */
function createMyInputSheet_(ctx, me) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const existing = ctx.ss.getSheetByName(SHEET.INPUT_PREFIX + me.name);
    if (existing) return existing;
    const sh = setupInputSheet_(ctx.ss, me.name, ctx);
    const admins = ctx.members.filter(m => m.admin && m.email).map(m => m.email);
    try {
      protectSheet_(sh, [me.email].concat(admins));
    } catch (e) {
      // 잠금은 관리자가 "권한 한 번에 적용"을 누르면 다시 걸린다
    }
    cacheRemove_(CK.members(ctx));
    return sh;
  } catch (e) {
    throw new Error('입력시트를 만들 수 없습니다. 스프레드시트 편집 권한이 있는지 관리자에게 확인하세요. (관리 → 권한 한 번에 적용)');
  } finally {
    lock.releaseLock();
  }
}

/**
 * 다음 주 보고 미리 쓰기. payload: { thisWeek, nextWeek, note } (clear:true면 지우기)
 * 월요일 자동 이월 때 이 내용이 금주·차주로 옮겨지고 작성완료로 표시된다.
 */
function apiSavePreWeek(payload) {
  const ctx = getContext();
  const me = writerFor_(ctx, payload && payload.as);
  const sh = ctx.ss.getSheetByName(SHEET.INPUT_PREFIX + me.name) || createMyInputSheet_(ctx, me);
  ensurePreArea_(sh, ctx);

  const toRows = list => payload.clear ? [] : (list || [])
    .filter(x => String(x.task || '').trim())
    .slice(0, INPUT.ROWS)
    .map(x => [String(x.task).trim(), parseDue_(x.due), x.imp ? INPUT.IMP_MARK : '']);
  // 지우기도 같은 경로: 빈 줄로 통째로 덮어쓴다 (G:I 금주 · J:L 차주를 한 번에, 표시(H2)·특이사항(H3)도 한 번에)
  const thisRows = padRows_(toRows(payload.thisWeek)), nextRows = padRows_(toRows(payload.nextWeek));
  sh.getRange(INPUT.FIRST_ROW, INPUT.PRE_THIS_COL, INPUT.ROWS, 6).setValues(thisRows.map((r, i) => r.concat(nextRows[i])));
  sh.getRange(`${INPUT.PRE_FLAG}:${INPUT.PRE_NOTE}`).setValues([[payload.clear ? '' : 'Y'], [payload.clear ? '' : String(payload.note || '').trim()]]);
  return memberPatch_(ctx, me.name, true);
}

/** 입력 칸 수(INPUT.ROWS)만큼 빈 줄을 채운다 */
function padRows_(rows) {
  const out = rows.slice(0, INPUT.ROWS);
  while (out.length < INPUT.ROWS) out.push(['', '', '']); // 업무 | 기한 | 중요(★)
  return out;
}

function parseDue_(v) {
  const s = String(v || '').trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return s;
}

/* ---------- 팀장 강조(굵게) ---------- */

/**
 * 팀장이 팀 주간보고에서 업무를 눌러 굵게 표시한다.
 * [강조]  주차(월요일) | 이름 | 구분(금주/차주) | 업무 | 표시자 | 일시
 * 업무 내용으로 찾기 때문에 팀원이 내용을 고치면 강조가 풀린다. 다음 주차가 되면 새로 시작한다.
 */
const MARK = { SHEET: '강조' };

function markSheet_(ss) {
  let sh = ss.getSheetByName(MARK.SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(MARK.SHEET);
  sh.getRange(1, 1, 1, 6).setValues([['주차(월요일)', '이름', '구분', '업무', '표시자', '일시']]);
  styleHeader_(sh.getRange(1, 1, 1, 6));
  sh.getRange('A2:A').setNumberFormat('@');
  sh.getRange('F2:F').setNumberFormat('yyyy-mm-dd hh:mm');
  [100, 80, 60, 360, 80, 130].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  return sh;
}

/** 이번 주 강조: { 이름: { thisWeek: [업무], nextWeek: [업무] } } (요청 안에서 한 번만 읽는다) */
function marksOf_(ctx) {
  if (ctx._marks) return ctx._marks;
  const out = {};
  const sh = ctx.ss.getSheetByName(MARK.SHEET);
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
      const week = r[0] instanceof Date ? ymd(r[0]) : String(r[0]).trim();
      if (week !== ctx.thisWeek.key || !String(r[3]).trim()) return;
      const m = out[String(r[1]).trim()] = out[String(r[1]).trim()] || { thisWeek: [], nextWeek: [] };
      (String(r[2]).trim() === '차주' ? m.nextWeek : m.thisWeek).push(String(r[3]).trim());
    });
  }
  ctx._marks = out;
  return out;
}

/** 팀장: 업무 강조 켜기/끄기. which: 'this' | 'next' */
function apiToggleMark(name, which, task) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'weekly');
  if (!me.isLeader) throw new Error('팀장만 굵게 표시할 수 있습니다.');
  const label = which === 'next' ? '차주' : '금주';
  const text = String(task || '').trim();
  if (!text) throw new Error('업무를 찾을 수 없습니다.');

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const sh = markSheet_(ctx.ss);
    const rows = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
    const idx = rows.findIndex(r => (r[0] instanceof Date ? ymd(r[0]) : String(r[0]).trim()) === ctx.thisWeek.key
      && String(r[1]).trim() === name && String(r[2]).trim() === label && String(r[3]).trim() === text);
    if (idx >= 0) sh.deleteRow(idx + 2);
    else {
      sh.getRange(sh.getLastRow() + 1, 1).setNumberFormat('@');
      sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([[ctx.thisWeek.key, name, label, text, me.name, new Date()]]);
    }
  } finally {
    lock.releaseLock();
  }
  ctx._marks = null;
  return memberPatch_(ctx, name);
}

/* ---------- 예산전용 ---------- */

function apiSubmitBudget(form) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'budget');
  const requester = me.name || String(form.requester || '').trim();
  const id = submitBudgetTransfer(Object.assign({}, form, { requester: requester }));
  return Object.assign(refreshPart_('budget'), { newId: id });
}

/** 신청 취소: 신청자 본인 또는 팀장·관리자. 취소한 건은 예산에서 빠진다. */
function apiCancelBudget(row, id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'budget');
  const sh = ctx.ss.getSheetByName(BUDGET.SHEET);
  const v = sh.getRange(row, 1, 1, BCOL.MONTH).getValues()[0];
  if (String(v[BCOL.ID - 1]) !== id) throw new Error('신청 내역이 바뀌었습니다. 새로고침 후 다시 시도하세요.');
  if (String(v[BCOL.REQUESTER - 1]) !== me.name && !me.isLeader && !me.isAdmin) throw new Error('본인이 신청한 건만 취소할 수 있습니다.');
  sh.getRange(row, BCOL.CANCELED).setValue('Y');
  return refreshPart_('budget');
}

/* ---------- 알림 ---------- */

function apiRemind() {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  if (!me.isLeader && !me.isAdmin) throw new Error('팀장 또는 관리자만 알림을 보낼 수 있습니다.');
  return sendReminder_(ctx);
}

// ===================================================================
// BudgetForm.html (스프레드시트 메뉴의 예산전용 신청 화면)
// ===================================================================

const BUDGET_FORM_HTML = "<!DOCTYPE html>\n<html>\n<head>\n  <base target=\"_top\">\n  <style>\n    body { font-family: 'Malgun Gothic', sans-serif; font-size: 13px; color: #222; margin: 0; padding: 4px 8px; }\n    label { display: block; font-weight: bold; margin: 12px 0 4px; }\n    select, input, textarea { width: 100%; box-sizing: border-box; padding: 7px; font-size: 13px; border: 1px solid #bbb; border-radius: 4px; }\n    textarea { height: 90px; resize: vertical; }\n    .hint { color: #666; font-size: 12px; margin-top: 4px; min-height: 16px; }\n    .row { display: flex; gap: 10px; }\n    .row > div { flex: 1; }\n    .actions { margin-top: 18px; display: flex; gap: 8px; justify-content: flex-end; }\n    button { padding: 8px 18px; font-size: 13px; border-radius: 4px; border: 1px solid #bbb; background: #fff; cursor: pointer; }\n    button.primary { background: #1a73e8; border-color: #1a73e8; color: #fff; }\n    button:disabled { opacity: .5; cursor: default; }\n    #msg { margin-top: 12px; padding: 8px; border-radius: 4px; display: none; }\n    #msg.err { display: block; background: #fde2e2; color: #a11; }\n    #msg.ok { display: block; background: #e3f4e1; color: #1b5e20; }\n    h4 { margin: 16px 0 0; font-size: 13px; color: #1a73e8; border-top: 1px solid #eee; padding-top: 10px; }\n    .hint { margin-top: 6px; }\n  </style>\n</head>\n<body>\n  <form id=\"f\" onsubmit=\"submitForm(event)\">\n    <div class=\"row\">\n      <div>\n        <label>신청자</label>\n        <select name=\"requester\" id=\"requester\" required></select>\n      </div>\n      <div>\n        <label>적용월</label>\n        <select name=\"month\" id=\"month\" required></select>\n      </div>\n    </div>\n\n    <h4>변경전 (감액)</h4>\n    <div class=\"row\">\n      <div>\n        <label>변경전 코스트</label>\n        <select name=\"fromCost\" id=\"fromCost\" onchange=\"fillAccounts('from')\"></select>\n      </div>\n      <div>\n        <label>변경전 계정과목</label>\n        <select name=\"from\" id=\"from\" required onchange=\"showAvailable()\"></select>\n      </div>\n    </div>\n    <div class=\"hint\" id=\"fromHint\"></div>\n\n    <h4>변경후 (증액)</h4>\n    <div class=\"row\">\n      <div>\n        <label>변경후 코스트</label>\n        <select name=\"toCost\" id=\"toCost\" onchange=\"fillAccounts('to')\"></select>\n      </div>\n      <div>\n        <label>변경후 계정과목</label>\n        <select name=\"to\" id=\"to\" required></select>\n      </div>\n    </div>\n\n    <label>금액 (원)</label>\n    <input name=\"amount\" id=\"amount\" inputmode=\"numeric\" placeholder=\"예) 500,000\" required oninput=\"formatAmount(this)\">\n\n    <label>사유</label>\n    <textarea name=\"reason\" required placeholder=\"전용이 필요한 사유를 적어주세요\"></textarea>\n\n    <div id=\"msg\"></div>\n\n    <div class=\"actions\">\n      <button type=\"button\" onclick=\"google.script.host.close()\">닫기</button>\n      <button type=\"submit\" class=\"primary\" id=\"submitBtn\">신청</button>\n    </div>\n  </form>\n\n  <script>\n    let accounts = [];\n    const $ = id => document.getElementById(id);\n\n    function option(value, text) {\n      const o = document.createElement('option');\n      o.value = value;\n      o.textContent = text;\n      return o;\n    }\n\n    google.script.run.withSuccessHandler(data => {\n      accounts = data.accounts;\n      const req = $('requester');\n      req.appendChild(option('', '선택'));\n      data.members.forEach(n => req.appendChild(option(n, n)));\n      if (data.me) req.value = data.me;\n      (data.months || []).forEach(m => { $('month').appendChild(option(m.value, m.label)); if (m.current) $('month').value = m.value; });\n\n      // 코스트 목록 (빈 코스트는 \"(코스트 없음)\")\n      const costs = accounts.map(a => a.cost).filter((c, i, all) => all.indexOf(c) === i);\n      ['fromCost', 'toCost'].forEach(id => costs.forEach(c => $(id).appendChild(option(c, c || '(코스트 없음)'))));\n      fillAccounts('from');\n      fillAccounts('to');\n    }).withFailureHandler(showError).getBudgetFormData();\n\n    /** 고른 코스트의 계정과목만 보여준다 */\n    function fillAccounts(side) {\n      const cost = $(side + 'Cost').value;\n      const sel = $(side);\n      sel.innerHTML = '';\n      sel.appendChild(option('', '선택'));\n      accounts.filter(a => a.cost === cost).forEach(a => sel.appendChild(option(a.name, [a.code, a.name].filter(Boolean).join(' '))));\n      if (side === 'from') showAvailable();\n    }\n\n    function showAvailable() {\n      const a = accounts.find(x => x.cost === $('fromCost').value && x.name === $('from').value);\n      $('fromHint').textContent = a && a.code ? '계정코드 ' + a.code : '';\n    }\n\n    function formatAmount(el) {\n      const n = el.value.replace(/[^0-9]/g, '');\n      el.value = n ? Number(n).toLocaleString() : '';\n    }\n\n    function showError(err) {\n      const m = $('msg');\n      m.className = 'err';\n      m.textContent = err.message || err;\n      $('submitBtn').disabled = false;\n    }\n\n    function submitForm(e) {\n      e.preventDefault();\n      $('submitBtn').disabled = true;\n      $('msg').className = '';\n      google.script.run\n        .withSuccessHandler(id => {\n          const m = $('msg');\n          m.className = 'ok';\n          m.textContent = `신청되었습니다. (신청번호 ${id}) 예산에 바로 반영됩니다.`;\n          $('f').querySelectorAll('input, textarea, select').forEach(el => el.disabled = true);\n        })\n        .withFailureHandler(showError)\n        .submitBudgetTransfer(e.target);\n    }\n  </script>\n</body>\n</html>\n";
