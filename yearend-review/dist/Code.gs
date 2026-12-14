/**
 * 연말정산 검토 관리 - 한 파일 설치본 (build.py로 자동 생성, 직접 고치지 말고 원본 .gs 파일을 고친 뒤 다시 생성)
 * Apps Script의 Code.gs 내용을 전부 지우고 이 파일 전체를 붙여넣으세요.
 */

// ===================================================================
// Config.gs
// ===================================================================

/**
 * 공통 설정 / 유틸
 */

const TZ = 'Asia/Seoul';

const SHEET = {
  CONFIG: '설정',
  MEMBERS: '담당자',
  // 아래 셋은 귀속연도별 시트: 대상자_2026, 응대기록_2026, 일정_2026 …
  PEOPLE: '대상자',
  LOGS: '응대기록',
  EVENTS: '일정',
  HISTORY: '변경이력',
};
const YEAR_SHEETS = [SHEET.PEOPLE, SHEET.LOGS, SHEET.EVENTS, SHEET.HISTORY];

// [설정] 시트의 항목명 (A열) — 값은 B열
const CFG = {
  TEAM: '업무명',
  YEAR: '귀속연도',
  DRIVE_FOLDER: '첨부 폴더 ID(구글 드라이브)',
  CLOSED: '마감 연도',   // 예) 2024,2025 — 마감된 연도는 총괄·관리자만 고칠 수 있다
};

/**
 * [대상자] 시트 열. 기존에 쓰던 연말정산 검토 시트의 열 이름 그대로.
 * 읽고 쓸 때 1행 제목으로 열 위치를 찾으므로 열 순서가 달라도 된다.
 *  t:  text(기본) | bool(O/체크) | long(여러 줄)
 *  re: 해마다 이름이 바뀌는 열 매칭용 (공백 뺀 제목에 대해)
 *  who: 누가 고칠 수 있나
 *       lead   기본 정보(휴직·퇴사 포함) — 총괄·관리자만
 *       assign 담당 배정 — 총괄 (비어 있으면 본인을 1차 담당자로 지정 가능)
 *       first  1차 검토 — 1차 담당자·총괄
 *       second 2차 검토 — 2차 검토 담당자·총괄
 *       fix    수정 반영 — 1차 담당자·2차 검토 담당자·총괄
 */
const COLS = [
  { k: 'no', l: 'No.', g: '기본 정보', who: 'lead' },
  { k: 'dept', l: '부서', g: '기본 정보', who: 'lead' },
  { k: 'empNo', l: '사원번호', g: '기본 정보', who: 'lead' },
  { k: 'name', l: '성명', g: '기본 정보', who: 'lead' },
  { k: 'payArea', l: '급여영역', g: '기본 정보', who: 'lead' },
  { k: 'rank', l: '직급', g: '기본 정보', who: 'lead' },
  { k: 'phone', l: '전화번호', g: '기본 정보', who: 'lead' },
  { k: 'email', l: '이메일주소', g: '기본 정보', who: 'lead' },
  // 기본 정보는 총괄·관리자만 고친다. 퇴사자는 명단에서 흐리게 보이고 대시보드 진행률에서 빠진다
  { k: 'leave', l: '휴직여부', t: 'bool', g: '기본 정보', who: 'lead' },
  { k: 'retired', l: '퇴사여부', t: 'bool', re: '^(퇴사|퇴직)(여부)?$', g: '기본 정보', who: 'lead' },
  // 예전 시트의 "종전근무지"(회사명) 열도 읽는다: 회사명이 적혀 있으면 있음(체크)으로 본다. 기본 정보 칸에 보이지만 1차 담당자도 체크한다
  { k: 'prevWork', l: '종전근무지 여부', t: 'bool', loose: true, re: '^종전근무지(여부)?$', g: '기본 정보', who: 'first' },
  { k: 'owner', l: '담당자', g: '담당', who: 'assign' },
  { k: 'owner2', l: '2차검토 담당자', g: '담당', who: 'assign' },
  // 예전 시트의 "E-HR 등록" 열도 같은 칸으로 읽는다
  { k: 'ehr', l: '시스템 등록', t: 'bool', re: '^(시스템등록|e-?hr등록)$', g: '진행', who: 'first' },
  // 예전 시트의 "서류확인 및 검증"·"확인 및 검증" 열도 같은 칸으로 읽는다 ("서류 도착여부" 열은 더 쓰지 않는다: 시트에 있어도 그대로 둔다)
  { k: 'verified', l: '1차검토', t: 'bool', re: '^(1차검토|(서류)?확인및검증)$', g: '진행', who: 'first' },
  // 2차검토 체크는 진행 칸에 (2차 검토 담당자·총괄만). 예전 시트의 "2차 서류검토 여부" 열도 같은 칸으로 읽는다
  { k: 'review2', l: '2차검토', t: 'bool', re: '^2차(서류)?검토(여부)?$', g: '진행', who: 'second' },
  // 다른 시스템에 수정사항(1차·2차)을 반영했는지: 1차 담당자·2차 검토 담당자·총괄
  { k: 'applied', l: '수정 반영', t: 'bool', re: '^수정(사항)?반영(확인|여부)?$', g: '진행', who: 'fix' },
  { k: 'rentLoanApply', l: '주택임차차입금(신청여부)', t: 'bool', g: '주택자금 · 월세', who: 'first' },
  { k: 'mortApply', l: '장기주택저당차입금(신청여부)', t: 'bool', g: '주택자금 · 월세', who: 'first' },
  { k: 'mortNts', l: '장기주택 국세청자료 여부', t: 'bool', g: '주택자금 · 월세', who: 'first' },
  { k: 'savingApply', l: '주택마련저축(신청여부)', t: 'bool', g: '주택자금 · 월세', who: 'first' },
  { k: 'savingNts', l: '주택마련저축 국세청자료 여부', t: 'bool', g: '주택자금 · 월세', who: 'first' },
  { k: 'rentApply', l: '월세액(신청여부)', t: 'bool', g: '주택자금 · 월세', who: 'first' },
  { k: 'note1', l: '특이사항', t: 'long', g: '1차 특이·수정사항', who: 'first' },
  { k: 'fix1', l: '수정사항', t: 'long', g: '1차 특이·수정사항', who: 'first' },
  { k: 'missing', l: '미비서류', t: 'long', g: '1차 특이·수정사항', who: 'first' },
  { k: 'note2', l: '특이사항(2차)', t: 'long', g: '2차 검토', who: 'second' },
  { k: 'fix2', l: '수정사항(2차)', t: 'long', g: '2차 검토', who: 'second' },
  // 2차검토(시작)와 따로 둔다: 이 칸이 체크돼야 검토완료. 이 열이 없던 시트는 2차검토 체크를 완료로 본다 (열이 생길 때 그 값을 옮겨 적는다)
  { k: 'done2', l: '2차검토 완료', t: 'bool', re: '^2차(검토)?완료(여부)?$', g: '2차 검토', who: 'second' },
];
// 시트 끝에 자동으로 붙는 기록용 열
const META_COLS = [
  { k: 'updated', l: '최종수정' },
  { k: 'editor', l: '수정자' },
];

// 시트의 O, Y, ○, 완료 같은 표기를 체크로 인식
const TRUE_RE = /^(o|y|yes|true|1|○|●|◯|v|✓|✔|완료|등록|제출|도착|신청|있음|해당|유|휴직|퇴사|퇴직)$/i;
function toBool_(v) {
  return v === true || TRUE_RE.test(String(v == null ? '' : v).trim());
}

// loose 체크 칸(종전근무지 여부): 회사명처럼 무엇이든 적혀 있으면 체크, X·N·없음·빈 칸은 체크 안 함
const FALSE_RE = /^(x|n|no|false|0|없음|무|해당없음|-)$/i;
function boolOf_(col, v) {
  if (!col.loose) return toBool_(v);
  if (v === true || v === false) return v;
  const s = String(v == null ? '' : v).trim();
  return !!s && !FALSE_RE.test(s);
}

function normHeader_(s) {
  return String(s == null ? '' : s).replace(/\s/g, '').toLowerCase();
}

/* ---------- 날짜 ---------- */

function fmt(d, pattern) {
  return Utilities.formatDate(d, TZ, pattern);
}

function ymd(d) {
  return fmt(d, 'yyyy-MM-dd');
}

function cellText_(v) {
  if (v instanceof Date) return ymd(v);
  return String(v == null ? '' : v).trim();
}

/** 'yyyy-mm-dd' 문자열이면 Date로, 아니면 그대로 */
function parseDate_(v) {
  const s = String(v || '').trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  // 한국 시간 자정으로 만든다 (Apps Script 프로젝트의 시간대 설정과 상관없이)
  if (m) return new Date(`${m[1]}-${m[2]}-${m[3]}T00:00:00+09:00`);
  return s;
}

/* ---------- 시트 데이터 ---------- */

/** 시트의 최대 행·열 수를 넘는 칸에는 쓸 수 없으므로 모자라면 늘린다 (rows·cols = 쓸 마지막 행·열 번호, 0이면 확인 안 함) */
function ensureSize_(sh, rows, cols) {
  if (rows) { const max = sh.getMaxRows(); if (rows > max) sh.insertRowsAfter(max, rows - max); }
  if (cols) { const max = sh.getMaxColumns(); if (cols > max) sh.insertColumnsAfter(max, cols - max); }
}

/**
 * 쓰지 않는 열 지우기: 새 시트는 26열이라 몇 열만 쓰는 기록 시트도 행마다 26칸을 차지한다.
 * 스프레드시트 한 파일은 1,000만 칸까지이므로 변경이력처럼 계속 늘어나는 시트는 쓰는 열만 남긴다 (내용이 있는 열은 남긴다).
 */
function trimCols_(sh, width) {
  if (!sh) return;
  const max = sh.getMaxColumns();
  if (max <= width) return;
  const keep = Math.max(width, sh.getLastColumn());
  if (max > keep) sh.deleteColumns(keep + 1, max - keep);
}

/** 시트 끝에 행 붙이기: 몇 줄이면 appendRow(시트가 알아서 늘어나고 크기 조회도 없음), 많으면 크기를 맞춘 뒤 한 번에 쓴다 */
function appendRows_(sh, rows) {
  if (rows.length <= 3) return rows.forEach(r => sh.appendRow(r));
  const at = sh.getLastRow() + 1;
  ensureSize_(sh, at + rows.length - 1, 0);
  sh.getRange(at, 1, rows.length, rows[0].length).setValues(rows);
}

/**
 * 시트 전체를 한 번에 읽는다 (getDataRange 1번 = 행 수·열 수 조회 없이 읽기 1번).
 * 1행(제목)을 뺀 행들을 width 열 길이로 맞춰 돌려준다. 시트가 없거나 비었으면 [].
 */
function dataRows_(sh, width) {
  if (!sh) return [];
  const v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  return v.slice(1).map(r => {
    if (!width) return r;
    const x = r.length > width ? r.slice(0, width) : r.slice();
    while (x.length < width) x.push('');
    return x;
  });
}

/** 기본 연도: 캐시된 설정이 있으면 그 값을 쓰고, 없을 때만 [설정] 시트를 읽는다 */
function baseYear_() {
  const base = peekCache_(CK.ctx);
  return String((base && base.cfg[CFG.YEAR]) || getConfig()[CFG.YEAR] || defaultYear_());
}

function getConfig() {
  const sh = book_().getSheetByName(SHEET.CONFIG);
  const map = {};
  if (!sh) return map;
  dataRows_(sh, 2).forEach(([k, v]) => {
    if (k) map[String(k).trim()] = v;
  });
  return map;
}

function setConfigValue(key, value) {
  const sh = book_().getSheetByName(SHEET.CONFIG);
  const keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === key) {
      sh.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sh.appendRow([key, value]);
}

/**
 * [담당자] 시트: 순서 | 이름 | 이메일 | 역할(응대담당/2차검토/총괄) | 관리자(Y/N) | 열람범위
 * 열람범위: 비우거나 '전체' = 모든 대상자(설정 안 함) / '본인' = 내 담당만 / '본인,이수민' = 내 담당 + 고른 담당자의 대상자
 * 담당자가 비어 있는 대상자는 열람범위와 상관없이 모두에게 보인다.
 */
function getMembers() {
  const sh = book_().getSheetByName(SHEET.MEMBERS);
  return dataRows_(sh, 6)
    .filter(r => String(r[1]).trim())
    .map(r => ({
      order: Number(r[0]) || 999,
      name: String(r[1]).trim(),
      email: String(r[2]).trim(),
      role: String(r[3]).trim(),
      admin: String(r[4]).trim().toUpperCase() === 'Y',
      scope: normScope_(r[5]),
    }))
    .sort((a, b) => a.order - b.order);
}

const SCOPE_ALL = '전체';
const SCOPE_UNASSIGNED = '(미배정)';

/** 열람범위 칸 → '전체' 또는 '본인,이름,…' (본인은 항상 포함) */
function normScope_(v) {
  const s = String(v == null ? '' : v).trim();
  if (!s || s === SCOPE_ALL) return SCOPE_ALL;
  const names = s.split(/[,，\n]/).map(x => x.trim()).filter(x => x && x !== '본인' && x !== SCOPE_ALL);
  return ['본인'].concat(names.filter((x, i) => names.indexOf(x) === i)).join(',');
}

/**
 * 매 요청에 필요한 설정·담당자 목록. 두 시트를 매번 읽지 않도록 캐시한다
 * (웹앱에서 담당자·설정을 저장하면 바로 지워지고, 시트를 직접 고치면 onEdit가 지운다).
 */
function getContext() {
  const base = cached_(CK.ctx, () => {
    const c = getConfig();
    const cfg = {};
    Object.keys(c).forEach(k => { cfg[k] = c[k] instanceof Date ? ymd(c[k]) : c[k]; });
    return { cfg: cfg, members: getMembers(), years: findYears_(), url: book_().getUrl(), noticeTpl: readNoticeTemplates_(book_()) };
  });
  const baseYear = String(base.cfg[CFG.YEAR] || defaultYear_());
  return {
    get ss() { return book_(); },           // 시트가 필요할 때만 연다 (캐시가 찬 첫 화면·자동 새로고침은 시트를 열지 않는다)
    cfg: base.cfg,
    baseYear: baseYear,                     // 관리자가 정한 기본(진행 중) 연도
    years: yearsWith_(base.years, baseYear), // 관리하는 연도 목록 (최근 연도 먼저)
    year: viewYear_(),                      // 지금 접속자가 보고 있는 연도
    members: base.members,
    url: base.url || '',                    // 원본 스프레드시트 주소
    noticeTpl: base.noticeTpl || NOTICE_TEMPLATES, // 공지 분류별 글쓰기 예시
    closed: closedYears_(base.cfg),         // 마감된 연도 목록
  };
}

/** 이 스크립트가 붙은 스프레드시트 (한 번 실행 안에서는 다시 찾지 않는다) */
/* ---------- 연결된 스프레드시트 ----------
 * 시트에서 「확장 프로그램 → Apps Script」로 만든 프로젝트는 그 시트를 쓴다.
 * script.google.com에서 따로 만든 프로젝트는 initialize가 새 시트를 만들어 ID를 스크립트 속성(SHEET_ID)에 적어 두고 쓴다.
 * 이런 프로젝트에는 "문서" 캐시·잠금이 없으므로 스크립트 캐시·잠금으로 대신한다.
 */
let BOOK_ = null;
function book_() {
  if (BOOK_) return BOOK_;
  BOOK_ = SpreadsheetApp.getActive();
  if (!BOOK_) {
    const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    if (id) BOOK_ = SpreadsheetApp.openById(id);
  }
  if (!BOOK_) throw new Error('연결된 스프레드시트가 없습니다. Apps Script 편집기에서 initialize 함수를 한 번 실행해 주세요.');
  return BOOK_;
}
const cache_ = () => CacheService.getDocumentCache() || CacheService.getScriptCache();
const docLock_ = () => LockService.getDocumentLock() || LockService.getScriptLock();

/* ---------- 사용자별 설정 (보는 연도·읽음 표시 등) — 한 번의 실행에서 한 번만 읽는다 ---------- */
let UPROPS_ = null;
function userProp_(key) {
  if (!UPROPS_) UPROPS_ = PropertiesService.getUserProperties().getProperties();
  return UPROPS_[key] || null;
}
function setUserProp_(key, value) {
  PropertiesService.getUserProperties().setProperty(key, value);
  if (UPROPS_) UPROPS_[key] = value;
}

/** 자주 쓰는 공통 캐시(설정·소유자·메뉴 권한)를 한 번에 읽어 둔다 */
function begin_(yearKeys) {
  // yearKeys(연도): 그 연도의 캐시 키도 같은 호출로 읽는다 (보는 연도 = 저장해 둔 연도, 없으면 올해 기준 연도로 짐작. 틀리면 나중에 마저 읽는다)
  const keys = [CK.ctx, CK.owner, 'menus'];
  warmCache_(yearKeys ? keys.concat(yearKeys(String(userProp_('VIEW_YEAR') || defaultYear_()))) : keys);
}

/* ---------- 잠금 ---------- */

const LOCK_BUSY_MSG = '다른 담당자의 저장이 몰려 있습니다. 잠시 후 다시 저장해 주세요.';

/** 문서 잠금 안에서 fn을 실행한다 (여러 담당자가 동시에 저장해도 한 번에 한 사람씩) */
function withLock_(fn) {
  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  // 잠금을 풀기 전에 시트에 쓴 내용을 내보낸다 (다음 실행이 잠금을 얻은 뒤 예전 값을 읽지 않게). 시트를 열지 않은 요청은 건너뛴다
  try { return fn(); } finally { if (BOOK_) SpreadsheetApp.flush(); lock.releaseLock(); }
}

/* ---------- 연도 마감 ---------- */

function closedYears_(cfg) {
  return String(cfg[CFG.CLOSED] || '').split(/[,\s]+/).filter(y => /^\d{4}$/.test(y));
}

/** 보고 있는 연도가 마감되었으면 총괄·관리자 말고는 아무것도 고칠 수 없다 */
function requireOpen_(ctx, me) {
  if (!me.isAdmin && !me.isLeader && ctx.closed.indexOf(ctx.year) >= 0) {
    throw new Error(`${ctx.year}년 귀속은 마감되어 조회만 할 수 있습니다.`);
  }
}

/* ---------- 귀속연도 ---------- */

/** 시트 이름(대상자_2026 …)에서 연도 목록을 찾는다 */
function findYears_() {
  const set = {};
  book_().getSheets().forEach(sh => {
    const m = /^대상자_(\d{4})$/.exec(sh.getName());
    if (m) set[m[1]] = true;
  });
  return Object.keys(set);
}

function yearsWith_(years, baseYear) {
  const all = years.indexOf(baseYear) >= 0 ? years.slice() : years.concat(baseYear);
  return all.sort((a, b) => Number(b) - Number(a));
}

/**
 * 접속자가 보고 있는 연도. 사람마다 사용자 속성(VIEW_YEAR)에 저장하고, 없으면 기본 연도.
 * 한 번 실행하는 동안은 같은 값을 쓴다 (접속자가 바뀌면 다시 읽는다).
 */
let VIEW_MEMO_ = null;
let MY_EMAIL_ = null;
/** 접속자 이메일 (한 번 실행하는 동안 한 번만 묻는다) */
const myEmail_ = () => MY_EMAIL_ !== null ? MY_EMAIL_ : (MY_EMAIL_ = (Session.getActiveUser().getEmail() || '').toLowerCase());
function viewYear_() {
  const email = myEmail_();
  if (VIEW_MEMO_ && VIEW_MEMO_.email === email) return VIEW_MEMO_.year;
  const base = peekCache_(CK.ctx);
  const baseYear = baseYear_();
  const years = yearsWith_(base ? base.years : findYears_(), baseYear);
  let y = String(userProp_('VIEW_YEAR') || baseYear);
  if (years.indexOf(y) < 0) y = baseYear;
  VIEW_MEMO_ = { email: email, year: y };
  return y;
}

/**
 * 연도별 시트. 예전 설치본의 "대상자"·"응대기록"(연도 없는 이름)은 기본 연도 시트로 보고 이름을 바꿔 쓴다.
 */
function yearSheet_(ss, base, year) {
  const y = String(year || viewYear_());
  const sh = ss.getSheetByName(`${base}_${y}`);
  if (sh) return sh;
  const legacy = ss.getSheetByName(base);
  if (legacy && y === baseYear_()) {
    try { legacy.setName(`${base}_${y}`); } catch (e) { /* 이름을 못 바꾸면 그대로 쓴다 */ }
    return legacy;
  }
  return null;
}

/** 예전 이름의 연도별 시트를 지정한 연도 이름으로 바꾼다 (기본 연도를 바꾸기 전에 호출) */
function migrateLegacySheets_(ss, year) {
  YEAR_SHEETS.forEach(base => {
    const legacy = ss.getSheetByName(base);
    if (legacy && !ss.getSheetByName(`${base}_${year}`)) legacy.setName(`${base}_${year}`);
  });
}

/** 하반기에는 올해 귀속, 상반기(연말정산 진행 중)에는 작년 귀속 */
function defaultYear_() {
  const [y, mo] = fmt(new Date(), 'yyyy-MM').split('-').map(Number); // 한국 시간 기준
  return mo >= 7 ? y : y - 1;
}

function sheetUrl(ss, sh) {
  return `${ss.getUrl()}#gid=${sh.getSheetId()}`;
}

// ===================================================================
// Setup.gs
// ===================================================================

/**
 * 메뉴 / 초기 설정 / 시트 보호
 */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🧾 연말정산')
    .addItem('🌐 검토 관리 웹앱 열기', 'showWebAppLink')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('⚙️ 관리자 설정')
      .addItem('1. 기본 시트 만들기', 'initialize')
      .addItem('2. 시트 보호 적용', 'setupProtections')
      .addItem('3. 웹앱 자료 새로 읽기 (시트에서 행을 지우거나 옮긴 뒤)', 'refreshWebAppData'))
    .addToUi();
}

/**
 * 시트를 직접 고치면 웹앱 캐시에서 그 부분을 지운다 (웹앱은 6시간 캐시를 쓰므로).
 * 웹앱이 저장한 내용에는 실행되지 않는다. 행 삭제·이동은 onEdit가 모르므로 메뉴 「웹앱 자료 새로 읽기」를 쓴다.
 */
function onEdit(e) {
  try {
    const name = e && e.range ? e.range.getSheet().getName() : '';
    const m = /^(.+)_(\d{4})$/.exec(name);
    const part = m && { [SHEET.PEOPLE]: 'people', [SHEET.LOGS]: 'logs', [SHEET.EVENTS]: 'events' }[m[1]];
    if (part === 'people') removeCache_(`prev:${m[2]}`); // 다음 해 화면의 「작년 특이사항」
    if (part) return dropCache_(`${part}:${m[2]}`); // 버전도 바뀌어 열려 있는 화면도 자동 새로고침 때 받아 간다
    if (m) return;                                    // 변경이력 등: 화면 캐시와 상관없다
    // 그 시트의 캐시만 지운다 (대상자 1만 명 넘는 목록까지 다시 읽지 않게)
    const p = { [NOTICE.SHEET]: 'notices', [NOTICE.COMMENTS]: 'notices', [NOTICE.READS]: 'notices', [RULES.SHEET]: 'rules', [RULES.HISTORY]: 'rules', [FILES.SHEET]: 'files' }[name];
    if (p) return dropParts_([p]);
    // 설정·담당자·메뉴 권한: 설정 캐시만 지우고, 열려 있는 화면은 바뀐 열람 범위로 다시 받게 버전만 바꾼다
    if ([SHEET.CONFIG, SHEET.MEMBERS, MENU_SHEET, NOTICE.TEMPLATES].indexOf(name) >= 0) dropSettings_();
  } catch (err) { /* 편집은 막지 않는다 */ }
}

/** 몇 부분의 캐시를 모든 연도에서 지우고 버전을 바꾼다 */
function dropParts_(parts) {
  const keys = [], vers = {};
  yearsWith_(findYears_(), baseYear_()).forEach(y => parts.forEach(p => { keys.push(`${p}:${y}`); vers[`v:${p}:${y}`] = Utilities.getUuid(); }));
  try { cache_().removeAll(keys); cache_().putAll(vers, 21600); } catch (e) { /* 캐시 없음 */ }
}

/** 설정·담당자·메뉴 권한 캐시만 지운다. 대상자 등 목록은 그대로 두고 버전만 바꿔 화면이 다시 받게 한다 */
function dropSettings_() {
  const years = yearsWith_(findYears_(), baseYear_());
  try { cache_().removeAll([CK.ctx, 'menus', 'access']); } catch (e) { /* 캐시 없음 */ }
  const vers = {};
  years.forEach(y => POLL_PARTS_.forEach(p => { vers[`v:${p}:${y}`] = Utilities.getUuid(); }));
  try { cache_().putAll(vers, 21600); } catch (e) { /* 캐시 없음 */ }
}

function refreshWebAppData() {
  clearAllData_();
  notify_('웹앱 자료를 시트에서 새로 읽도록 했습니다. 담당자 화면에는 다음 자동 새로고침(1분 30초 안) 때 반영됩니다.');
}

/** 모든 캐시를 지우고 버전도 바꿔, 열려 있는 화면도 다음 자동 새로고침 때 새로 받게 한다 */
function clearAllData_() {
  const years = yearsWith_(findYears_(), baseYear_());
  clearCaches_();
  const vers = {};
  years.forEach(y => POLL_PARTS_.forEach(p => { vers[`v:${p}:${y}`] = Utilities.getUuid(); }));
  try { cache_().putAll(vers, 21600); } catch (e) { /* 캐시 없음 */ }
}

function showWebAppLink() {
  const url = ScriptApp.getService().getUrl();
  const html = url
    ? `<p style="font-family:sans-serif">아래 주소를 담당자에게 공유하세요.</p><p><a href="${url}" target="_blank">${url}</a></p>`
    : '<p style="font-family:sans-serif">아직 웹앱으로 배포되지 않았습니다. README의 "웹앱 배포" 순서를 따라 주세요.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(160), '연말정산 검토 관리');
}

/** 1단계: 필요한 시트를 만든다 (이미 있으면 건너뛰고, 빠진 열만 채운다) */
function initialize() {
  // 시트에 붙은 프로젝트면 그 시트, 따로 만든 프로젝트면 처음 한 번 새 시트를 만들어 연결한다
  let created = false;
  if (!SpreadsheetApp.getActive() && !PropertiesService.getScriptProperties().getProperty('SHEET_ID')) {
    BOOK_ = SpreadsheetApp.create('연말정산 검토');
    PropertiesService.getScriptProperties().setProperty('SHEET_ID', BOOK_.getId());
    created = true;
  }
  const ss = book_();
  ss.setSpreadsheetTimeZone(TZ);

  if (!ss.getSheetByName(SHEET.CONFIG)) {
    const sh = ss.insertSheet(SHEET.CONFIG);
    sh.getRange(1, 1, 4, 2).setValues([
      ['항목', '값'],
      [CFG.TEAM, '연말정산 검토'],
      [CFG.YEAR, defaultYear_()],
      [CFG.DRIVE_FOLDER, ''],
    ]);
    sh.getRange('B4').setNote('드라이브에서 폴더를 열었을 때 주소 .../folders/ 뒤의 값. 증빙 서류가 올라가므로 담당자에게만 공유하세요.');
    styleHeader_(sh.getRange('A1:B1'));
    sh.setColumnWidth(1, 240).setColumnWidth(2, 260);
  }

  if (!ss.getSheetByName(SHEET.MEMBERS)) {
    const sh = ss.insertSheet(SHEET.MEMBERS);
    const rows = [['순서', '이름', '이메일', '역할', '관리자(Y/N)', '열람범위'], [1, '총괄', '', '총괄', 'Y', '전체']];
    for (let i = 1; i <= 4; i++) rows.push([i + 1, `담당자${i}`, '', '응대담당', 'N', '']);
    sh.getRange(1, 1, rows.length, 6).setValues(rows);
    styleHeader_(sh.getRange('A1:F1'));
    sh.getRange('F1').setNote('비우면 전체(설정 안 함) / 본인 = 내 담당만 / 본인,이수민 = 내 담당 + 이수민 담당. 담당자가 없는 대상자는 항상 모두에게 보입니다. 웹앱 권한 관리 > 열람 범위에서 바꾸는 것을 권장합니다.');
    sh.getRange('D2:D100').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES).build());
    sh.getRange('E2:E100').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N']).build());
    sh.setColumnWidth(2, 120).setColumnWidth(3, 240).setColumnWidth(5, 100);
    sh.setFrozenRows(1);
  }

  ensureHeader_(ss.getSheetByName(SHEET.MEMBERS), 6, '열람범위');
  // 연도별 시트: 예전 이름(대상자·응대기록·일정)이 있으면 기본 연도 이름으로 바꾸고, 없으면 새로 만든다
  const year = String(getConfig()[CFG.YEAR] || defaultYear_());
  migrateLegacySheets_(ss, year);
  setupPeopleSheets_(ss, year);
  setupEventSheet_(ss, year);
  setupNoticeSheets_(ss);
  setupRuleSheets_(ss);
  setupFileSheet_(ss);
  setupMenuSheet_(ss);
  // 예전에 만든 기록 시트(26열)도 쓰는 열만 남긴다: 스프레드시트 한 파일은 1,000만 칸까지라 해마다 쌓이는 시트를 가볍게
  findYears_().forEach(y => {
    trimCols_(yearSheet_(ss, SHEET.HISTORY, y), 7);
    trimCols_(yearSheet_(ss, SHEET.LOGS, y), 7);
    trimCols_(yearSheet_(ss, SHEET.EVENTS, y), ECOL.DELETED);
  });
  trimCols_(ss.getSheetByName(NOTICE.READS), 4);
  clearCaches_();
  // 따로 만든 프로젝트에서 새로 만든 시트면 비어 있는 첫 시트(시트1)를 지운다
  if (created) { const blank = ss.getSheets().find(x => x.getLastRow() === 0 && x.getName() !== SHEET.CONFIG); if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank); }

  notify_((created ? `새 스프레드시트를 만들어 연결했습니다: ${ss.getUrl()}\n\n` : '') + '기본 시트를 만들었습니다.\n\n' +
    '1. [담당자] 시트에 이름·이메일·역할을 입력하세요.\n' +
    `2. 기존 검토 시트 내용을 [${SHEET.PEOPLE}_${year}] 시트 2행부터 붙여넣으세요. (열 이름이 같으면 순서가 달라도 됩니다)\n` +
    '3. 웹앱을 배포한 뒤 관리 메뉴에서 "권한 한 번에 적용"을 누르세요.');
}

/** 시트 화면에서 실행하면 알림 창, 편집기에서 실행하면 실행 로그에 남긴다 */
function notify_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}

/** 2단계: 시트 보호만 다시 적용 (웹앱 관리 메뉴의 "권한 한 번에 적용"도 같은 일을 한다) */
function setupProtections() {
  applyProtections_(getContext());
  notify_('시트 보호를 적용했습니다.\n담당자에게 스프레드시트를 "편집자"로 공유해야 웹앱에서 저장할 수 있습니다.');
}

/**
 * 시트 보호
 *  - 설정·담당자·메뉴권한: 관리자만
 *  - 연말정산 기준: 총괄·관리자만
 *  - 대상자·응대기록·공지·첨부: 웹앱으로 작성 (시트에서 직접 고치면 경고만)
 */
function applyProtections_(ctx) {
  const ss = ctx.ss;
  const admins = ctx.members.filter(m => m.admin && m.email).map(m => m.email);
  const leaders = ctx.members.filter(m => m.role === LEADER_ROLE && m.email).map(m => m.email);

  [SHEET.CONFIG, SHEET.MEMBERS, MENU_SHEET].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) protectSheet_(sh, admins);
  });
  [RULES.SHEET, RULES.HISTORY].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) protectSheet_(sh, leaders.concat(admins));
  });
  [NOTICE.SHEET, NOTICE.COMMENTS, NOTICE.READS, FILES.SHEET].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) warnOnlyProtect_(sh);
  });
  // 연도별 시트(대상자_2026, 응대기록_2026, 일정_2026 …): 대상자·응대기록은 경고만, 일정은 총괄·관리자만
  // 마감된 연도의 시트는 총괄·관리자만 고칠 수 있게 잠근다
  const closed = new RegExp(`^(${YEAR_SHEETS.join('|')})_(${(ctx.closed || []).join('|') || 'x'})$`);
  ss.getSheets().forEach(sh => {
    const n = sh.getName();
    if (closed.test(n)) protectSheet_(sh, leaders.concat(admins));
    else if (new RegExp(`^(${SHEET.PEOPLE}|${SHEET.LOGS}|${SHEET.HISTORY})(_\\d{4})?$`).test(n)) warnOnlyProtect_(sh);
    else if (new RegExp(`^${SHEET.EVENTS}_\\d{4}$`).test(n)) protectSheet_(sh, leaders.concat(admins));
  });
}

function styleHeader_(range) {
  range.setBackground('#efefef').setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#999999', SpreadsheetApp.BorderStyle.SOLID);
}

/** 예전에 만든 시트에 열 제목이 없으면 채운다 */
function ensureHeader_(sh, col, title) {
  const cell = sh.getRange(1, col);
  if (!cell.getValue()) {
    cell.setValue(title);
    styleHeader_(cell);
    sh.setColumnWidth(col, 220);
  }
}

/* ---------- 보호 ---------- */

/** 시트 전체 보호: 실행한 관리자(소유자) + editors만 편집 */
function protectSheet_(sh, editors) {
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
  const owner = ownerEmail_();
  if (owner) have.add(owner);
  if (want.size !== have.size) return false;
  for (const e of want) if (!have.has(e)) return false;
  return true;
}

/** 스프레드시트 소유자 이메일 (조회가 느려서 6시간 캐시) */
function ownerEmail_() {
  return cached_(CK.owner, () => {
    try {
      const o = book_().getOwner();
      return o ? o.getEmail().toLowerCase() : '';
    } catch (e) { return ''; /* 공유 드라이브 등 소유자 조회 불가 */ }
  }, 21600);
}

/** 경고만 하는 시트 보호 (이미 그렇게 되어 있으면 그대로 둔다) */
function warnOnlyProtect_(sh) {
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
// People.gs
// ===================================================================

/**
 * 대상자(서류 검토) / 응대기록
 *
 * [대상자]   기존 검토 시트의 열 그대로 (COLS) + 최종수정 | 수정자
 * [응대기록] 일시 | 사원번호 | 성명 | 작성자 | 구분 | 내용
 */

const LOG_KINDS = ['전화', '메일', '메신저', '방문', '보완요청', '기타'];

function setupPeopleSheets_(ss, year) {
  let sh = yearSheet_(ss, SHEET.PEOPLE, year);
  if (!sh) {
    sh = ss.insertSheet(`${SHEET.PEOPLE}_${year}`);
    const header = COLS.concat(META_COLS).map(c => c.l);
    ensureSize_(sh, 0, header.length);
    sh.getRange(1, 1, 1, header.length).setValues([header]);
    styleHeader_(sh.getRange(1, 1, 1, header.length));
    sh.getRange(1, 1, 1, header.length).setWrap(true);
    sh.setRowHeight(1, 42);
    sh.setFrozenRows(1);
    sh.setFrozenColumns(4);
    COLS.forEach((c, i) => {
      if (c.t === 'long') sh.setColumnWidth(i + 1, 220);
      else if (c.t === 'bool') sh.setColumnWidth(i + 1, 80);
    });
  } else {
    // 기존 시트를 그대로 쓴다: 없는 열만 오른쪽 끝에 추가
    const map = colMap_(sh);
    let last = sh.getLastColumn();
    COLS.concat(META_COLS).forEach(c => {
      if (map[c.k]) return;
      last += 1;
      ensureSize_(sh, 0, last);
      sh.getRange(1, last).setValue(c.l);
      styleHeader_(sh.getRange(1, last));
      seedCol_(sh, map, c, last);
      map[c.k] = last;
    });
  }

  if (!yearSheet_(ss, SHEET.LOGS, year)) {
    const lg = ss.insertSheet(`${SHEET.LOGS}_${year}`);
    lg.getRange(1, 1, 1, 6).setValues([['일시', '사원번호', '성명', '작성자', '구분', '내용']]);
    styleHeader_(lg.getRange(1, 1, 1, 6));
    lg.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm');
    lg.getRange('F2:F').setWrap(true);
    [130, 90, 80, 80, 80, 480].forEach((w, i) => lg.setColumnWidth(i + 1, w));
    lg.setFrozenRows(1);
    trimCols_(lg, 7); // 7번째 열은 「수정」 표시
  }
}

/** 새로 생긴 열(예: 퇴사여부)이 시트에 없으면 오른쪽 끝에 제목만 붙인다. 「기본 시트 만들기」를 다시 안 해도 저장된다 */
function ensureCol_(sh, map, col) {
  if (map[col.k]) return map[col.k];
  const at = sh.getLastColumn() + 1;
  ensureSize_(sh, 0, at);
  sh.getRange(1, at).setValue(col.l);
  styleHeader_(sh.getRange(1, at));
  seedCol_(sh, map, col, at);
  map[col.k] = at;
  return at;
}

/** 새로 붙인 열의 처음 값: 「2차검토 완료」는 예전처럼 2차검토 체크를 완료로 보던 값을 그대로 옮긴다 */
function seedCol_(sh, map, col, at) {
  const from = SEED_FROM_[col.k];
  const n = sh.getLastRow() - 1;
  if (!from || !map[from] || n < 1) return;
  sh.getRange(2, at, n, 1).setValues(sh.getRange(2, map[from], n, 1).getValues());
}
const SEED_FROM_ = { done2: 'review2' };

/** 1행 제목 → { 키: 열번호(1부터) } */
function colMap_(sh) {
  const last = sh.getLastColumn();
  return last ? colMapFrom_(sh.getRange(1, 1, 1, last).getValues()[0]) : {};
}

/** 이미 읽은 제목 행으로 열 위치 찾기 */
function colMapFrom_(headerRow) {
  const map = {};
  const header = headerRow.map(normHeader_);
  COLS.concat(META_COLS).forEach(c => {
    const want = normHeader_(c.l);
    const re = c.re ? new RegExp(c.re) : null;
    const i = header.findIndex(h => h === want || (re && re.test(h)));
    if (i >= 0) map[c.k] = i + 1;
  });
  return map;
}

function rowToPerson_(r, map, row) {
  const p = { row: row };
  COLS.forEach(c => {
    const v = map[c.k] ? r[map[c.k] - 1] : '';
    p[c.k] = c.t === 'bool' ? boolOf_(c, v) : cellText_(v);
  });
  Object.keys(SEED_FROM_).forEach(k => { if (!map[k]) p[k] = p[SEED_FROM_[k]]; });
  p.updated = map.updated && r[map.updated - 1] instanceof Date ? fmt(r[map.updated - 1], 'yyyy-MM-dd HH:mm') : cellText_(map.updated ? r[map.updated - 1] : '');
  p.editor = cellText_(map.editor ? r[map.editor - 1] : '');
  // 사원번호가 없으면 행 번호로 구분
  p.id = p.empNo || 'r' + row;
  return p;
}

function readPeople_(ss) {
  const sh = yearSheet_(ss, SHEET.PEOPLE);
  if (!sh) return [];
  const v = sh.getDataRange().getValues(); // 제목과 내용을 한 번에
  if (v.length < 2) return [];
  const map = colMapFrom_(v[0]);
  return v.slice(1)
    .map((r, i) => rowToPerson_(r, map, i + 2))
    .filter(p => p.name || p.empNo);
}

const logDate_ = v => v instanceof Date ? fmt(v, 'yyyy-MM-dd HH:mm') : String(v);

function readLogs_(ss) {
  return dataRows_(yearSheet_(ss, SHEET.LOGS), 7)
    .map((r, i) => ({ r: r, row: i + 2 }))
    .filter(x => String(x.r[5]).trim())
    .map(({ r, row }) => ({
      row: row,
      date: logDate_(r[0]),
      empNo: cellText_(r[1]),
      name: String(r[2]),
      author: String(r[3]),
      kind: String(r[4]),
      body: String(r[5]),
      edited: String(r[6] || ''),
    }))
    .reverse();
}

/**
 * 응대기록 한 줄 찾기: ref = { row, date, author, body } (화면이 보던 기록).
 * 그 행이 같은 기록이면 바로, 아니면(행이 밀림) 같은 일시·작성자·내용인 줄을 찾는다.
 */
function findLogRow_(sh, ref) {
  const same = r => logDate_(r[0]) === String(ref.date) && String(r[3]) === String(ref.author) && String(r[5]) === String(ref.body);
  const at = Number(ref.row) || 0;
  if (at >= 2 && at <= sh.getLastRow() && same(sh.getRange(at, 1, 1, 6).getValues()[0])) return at;
  const i = dataRows_(sh, 6).findIndex(same);
  return i < 0 ? -1 : i + 2;
}

/** 응대기록 고치기·지우기 공통: 작성자 본인 또는 총괄·관리자 */
function changeLog_(ref, fn) {
  begin_();
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');
  const mine = String(ref.author) === (me.name || me.email);
  if (!mine && !me.isLeader && !me.isAdmin) throw new Error('응대기록은 쓴 사람이나 총괄·관리자만 고칠 수 있습니다.');
  withLock_(() => {
    const sh = yearSheet_(ctx.ss, SHEET.LOGS);
    const row = sh ? findLogRow_(sh, ref) : -1;
    if (row < 0) throw new Error('응대기록을 찾을 수 없습니다. 새로고침해 주세요.');
    fn(sh, row, me);
    markChanged_('logs', null);
  });
  return refreshPart_('logs', true);
}

function apiEditLog(ref, kind, body) {
  const text = String(body || '').trim();
  if (!text) throw new Error('응대 내용을 입력해 주세요.');
  const k = LOG_KINDS.indexOf(kind) >= 0 ? kind : '기타';
  return changeLog_(ref || {}, (sh, row, me) => {
    ensureHeader_(sh, 7, '수정');
    sh.getRange(row, 5, 1, 3).setValues([[k, text, `${fmt(new Date(), 'yyyy-MM-dd HH:mm')} ${me.name || me.email} 수정`]]);
  });
}

function apiDeleteLog(ref) {
  return changeLog_(ref || {}, (sh, row) => {
    keepOneRow_(sh, 1);
    sh.deleteRow(row);
  });
}

/**
 * id로 대상자 행을 찾아 그 행 값을 함께 돌려준다.
 * 캐시에 있는 행 번호부터 확인하고(읽기 1번), 맞지 않으면 사원번호 열에서 찾는다.
 */
/** 제목 행 한 번 읽기: { width, map } */
function headerOf_(sh) {
  // 1행 전체를 한 번에 읽는다 (마지막 열 크기 조회를 따로 하지 않는다)
  const row = sh.getRange('1:1').getValues()[0];
  let width = row.length;
  while (width && String(row[width - 1]).trim() === '') width--;
  return { width: width, map: width ? colMapFrom_(row.slice(0, width)) : {} };
}

/**
 * 대상자 행 읽기. hint = 화면이 알고 있는 행 번호: 그 행의 사원번호가 맞으면 바로 쓰고, 아니면(행이 밀림) 찾는다.
 */
function readPersonRow_(sh, map, id, hint, width) {
  width = width || sh.getLastColumn();
  const at = Number(hint) || 0;
  if (at >= 2) {
    const values = sh.getRange(at, 1, 1, width).getValues()[0];
    const emp = map.empNo ? cellText_(values[map.empNo - 1]) : '';
    if ((emp || 'r' + at) === id) return { row: at, values: values };
  }
  const row = findPersonRow_(sh, map, id);
  return row < 0 ? null : { row: row, values: sh.getRange(row, 1, 1, width).getValues()[0] };
}

/** id(사원번호 또는 'r행번호')로 행 찾기 */
function findPersonRow_(sh, map, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  if (/^r\d+$/.test(id)) {
    const row = Number(id.slice(1));
    const emp = map.empNo ? cellText_(sh.getRange(row, map.empNo).getValue()) : '';
    return row <= last && !emp ? row : -1;
  }
  if (!map.empNo) return -1;
  const emps = sh.getRange(2, map.empNo, last - 1, 1).getValues().map(([v]) => cellText_(v));
  const i = emps.indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}

/** 이 사람이 이 대상자의 이 칸을 고칠 수 있나 */
function canEdit_(me, cur, col, patch) {
  if (col.who === 'lead') return !!(me.isLeader || me.isAdmin);
  if (me.isLeader || me.isAdmin) return true;
  if (!me.name) return false;
  // 담당자가 비어 있으면 본인을 1차 담당자로 지정할 수 있다 (같은 저장에서 다른 칸도 함께 고칠 수 있다)
  const takes = !cur.owner && patch.owner === me.name;
  if (col.who === 'assign') return col.k === 'owner' && takes;
  if (col.who === 'second') return cur.owner2 === me.name;
  if (col.who === 'fix' && cur.owner2 === me.name) return true;
  return cur.owner === me.name || takes;
}

function whoLabel_(col) {
  return { lead: '총괄·관리자', second: '2차검토 담당자', assign: '총괄', fix: '1차·2차 담당자' }[col.who] || '담당자';
}

/** 저장할 값. 체크박스 칸(지금 값이 true/false)이면 체크박스로, 아니면 기존 시트처럼 O로 쓴다 */
function cellValue_(col, now, value) {
  // 종전근무지처럼 회사명이 적힌 칸은 체크를 유지할 때 그 글자를 그대로 둔다
  if (col.loose && value && boolOf_(col, now) && typeof now !== 'boolean') return now;
  if (col.t === 'bool') return typeof now === 'boolean' ? !!value : (value ? 'O' : '');
  return String(value == null ? '' : value).trim();
}

/* ---------- 변경 이력 ----------
 * [변경이력_2026]  일시 | 사원번호 | 성명 | 칸 | 이전 값 | 새 값 | 수정자
 * 대상자 저장·일괄 변경·삭제·업로드 때 남긴다. 문서 잠금 안에서 부른다 (맨 아래에 이어 쓰므로).
 */
function historySheet_(ss) {
  let sh = yearSheet_(ss, SHEET.HISTORY);
  if (!sh) {
    sh = ss.insertSheet(`${SHEET.HISTORY}_${viewYear_()}`);
    const header = ['일시', '사원번호', '성명', '칸', '이전 값', '새 값', '수정자'];
    sh.getRange(1, 1, 1, header.length).setValues([header]);
    styleHeader_(sh.getRange(1, 1, 1, header.length));
    sh.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('B2:B').setNumberFormat('@');
    [130, 90, 80, 160, 220, 220, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
    trimCols_(sh, header.length); // 계속 늘어나는 시트라 쓰는 7열만 남긴다
    try { sh.protect().setDescription(`${sh.getName()} 보호`).setWarningOnly(true); } catch (e) { /* 보호는 권한 적용 때 다시 건다 */ }
  }
  return sh;
}

/** 이력에 보일 값: 체크는 체크/빈 칸, 글은 그대로 */
const histVal_ = (col, v) => col && col.t === 'bool' ? (boolOf_(col, v) ? '체크' : '') : cellText_(v);

/** rows: [[일시, 사원번호, 성명, 칸, 이전 값, 새 값, 수정자], …] */
function writeHistory_(ss, rows) {
  if (rows.length) appendRows_(historySheet_(ss), rows);
}

/** 한 행의 여러 칸 쓰기: 이어진 칸끼리 묶어 한 번에 (cols = 쓸 열 번호들, values = 그 행 전체 값) */
function writeCells_(sh, row, values, cols) {
  const list = cols.slice().sort((a, b) => a - b).filter((c, i, a) => c !== a[i - 1]);
  for (let i = 0; i < list.length;) {
    let j = i;
    while (j + 1 < list.length && list[j + 1] === list[j] + 1) j++;
    sh.getRange(row, list[i], 1, j - i + 1).setValues([values.slice(list[i] - 1, list[j])]);
    i = j + 1;
  }
}

/** 대상자 한 명의 변경 이력 (최근 것부터 100건) */
function apiPersonHistory(id) {
  begin_();
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'review');
  id = String(id);
  const p = cached_(CK.people, () => readPeople_(ctx.ss)).find(x => x.id === id);
  if (!p || !canSee_(me, p)) throw new Error('열람 범위 밖의 대상자입니다.');
  const key = String(p.empNo || p.id);
  const sh = yearSheet_(ctx.ss, SHEET.HISTORY);
  if (!sh || sh.getLastRow() < 2) return [];
  // 이력 시트는 해마다 수만 행이 되므로 전부 읽지 않는다: 사원번호 칸(B열)에서 그 사람 행만 찾아(최근 100건) 이어진 행끼리 읽는다
  const rows = sh.getRange(2, 2, sh.getLastRow() - 1, 1).createTextFinder(key).matchEntireCell(true).findAll().map(c => c.getRow()).slice(-100);
  const out = [];
  for (let i = 0; i < rows.length;) {
    let j = i;
    while (j + 1 < rows.length && rows[j + 1] === rows[j] + 1) j++;
    sh.getRange(rows[i], 1, j - i + 1, 7).getValues().forEach(r => { if (cellText_(r[1]) === key) out.push(r); });
    i = j + 1;
  }
  return out.map(r => ({ date: r[0] instanceof Date ? fmt(r[0], 'yyyy-MM-dd HH:mm') : String(r[0]), field: String(r[3]), from: String(r[4]), to: String(r[5]), who: String(r[6]) })).reverse();
}

/* ---------- 전년도 특이사항 ----------
 * 대상자 화면에 같은 사원번호의 작년 특이사항·수정사항·미비서류를 보여 준다.
 * 지난 연도 시트는 거의 바뀌지 않으므로 사원번호별 내용만 한 번 읽어 캐시에 두고(6시간, 시트를 고치면 지움) 화면도 한 번만 받아 간다.
 */
const PREV_KEYS_ = ['note1', 'fix1', 'missing', 'note2', 'fix2'];

function readPrevNotes_(ss, year) {
  const sh = ss.getSheetByName(`${SHEET.PEOPLE}_${year}`);
  if (!sh || sh.getLastRow() < 2) return {};
  const v = sh.getDataRange().getValues();
  const map = colMapFrom_(v[0]);
  const out = {};
  if (!map.empNo) return out;
  v.slice(1).forEach(r => {
    const emp = cellText_(r[map.empNo - 1]);
    const vals = PREV_KEYS_.map(k => map[k] ? cellText_(r[map[k] - 1]) : '');
    if (emp && vals.some(Boolean)) out[emp] = vals;
  });
  return out;
}

function apiPrevNotes() {
  begin_();
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'review');
  const year = String(Number(ctx.year) - 1);
  const all = cached_('prev:' + year, () => readPrevNotes_(ctx.ss, year));
  const seen = visibleEmpNos_(me);
  // 2차 검토 내용은 응대담당에게 보내지 않는다 (화면의 2차 검토 칸과 같은 규칙)
  const hide2 = me.role === '응대담당' && !me.isLeader && !me.isAdmin;
  const notes = {};
  Object.keys(all).forEach(emp => {
    if (seen && !seen.has(emp)) return;
    const v = hide2 ? all[emp].slice(0, 3).concat('', '') : all[emp];
    if (v.some(Boolean)) notes[emp] = v;
  });
  return { year: year, keys: PREV_KEYS_, notes: notes };
}

/* ---------- 수정 중 잠금 ----------
 * 한 사람이 대상자 입력 화면을 열면 그 사람 이름으로 잠그고, 다른 사람은 그 화면을 열 수 없다.
 * 화면이 열려 있는 동안 40초마다 연장하고, 닫거나 저장하면 바로 푼다.
 * 창을 띄운 채 브라우저를 꺼도 EDIT_TTL(150초) 뒤 저절로 풀린다. 총괄·관리자는 넘겨받을 수 있다.
 */
const EDIT_TTL = 150;
const editKey_ = id => `edit:${viewYear_()}:${id}`;

function readEditLock_(id) {
  try { return editLockOf_(cache_().get(editKey_(id))); } catch (e) { return null; }
}
/** 캐시 값 → 잠금 { email, name, since } (저장하며 푼 자리는 '0') */
function editLockOf_(v) {
  try { const o = v ? JSON.parse(v) : null; return o && o.email ? o : null; } catch (e) { return null; }
}

/** 잠그기(이미 내 잠금이면 연장). 다른 사람이 수정 중이면 { lockedBy, since } */
function apiLockPerson(id, force) {
  begin_();
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'review');
  id = String(id);
  return withLock_(() => {
    const cur = readEditLock_(id);
    const mine = cur && cur.email === me.email;
    if (cur && !mine && !(force && (me.isLeader || me.isAdmin))) return { lockedBy: cur.name, since: cur.since };
    const since = mine ? cur.since : fmt(new Date(), 'HH:mm');
    cache_().put(editKey_(id), JSON.stringify({ email: me.email, name: me.name || me.email, since: since }), EDIT_TTL);
    return { ok: true, took: cur && !mine ? cur.name : '' };
  });
}

/** 내 잠금이면 푼다 */
function apiUnlockPerson(id) {
  begin_();
  const me = currentMember_(getContext().members);
  id = String(id);
  const cur = readEditLock_(id);
  if (cur && cur.email === me.email) { try { cache_().remove(editKey_(id)); } catch (e) { /* 캐시 없음 */ } }
  return { ok: true };
}

/**
 * 바뀐 칸만 저장한다 (1차·2차 담당자가 동시에 고쳐도 서로 덮어쓰지 않게)
 * base: 화면에서 고치기 전에 보던 값 { 키: 값, __name: 성명 }.
 *   그 사이 다른 사람이 같은 칸을 먼저 고쳤으면 아무것도 쓰지 않고 { conflicts, personPatch(지금 값) }을 돌려준다.
 */
function apiSavePerson(id, patch, base) {
  begin_();
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  try {
    const sh = peopleSheetOrThrow_(ctx.ss);
    const head = headerOf_(sh), map = head.map;
    const found = readPersonRow_(sh, map, String(id), base && base.__row, head.width);
    if (!found) throw new Error('대상자를 찾을 수 없습니다. 시트에서 사원번호가 바뀌었을 수 있으니 새로고침해 주세요.');
    const { row, values } = found;
    const cur = rowToPerson_(values, map, row);
    // 사원번호 없는 대상자(행 번호로 찾음)는 행이 밀렸을 수 있으니 이름까지 확인한다
    if (base && base.__name != null && String(base.__name) !== cur.name) throw new Error('대상자 정보가 바뀌었습니다. 새로고침한 뒤 다시 저장해 주세요.');
    if (!canSee_(me, cur)) throw new Error('열람 범위 밖의 대상자입니다. 관리자에게 열람 범위를 요청하세요.');
    // 수정 잠금과 대상자 캐시(머리·변경분·버전·변경 사슬)를 잠금 안에서 한 번에 읽는다
    const ekey = editKey_(String(id));
    fetchRaw_([ekey, CK.people, 'd:' + CK.people, 'v:' + CK.people, 'c:' + CK.people]);
    // 다른 사람이 수정 화면을 열어 둔 대상자는 저장하지 않는다
    const held = editLockOf_(RAW_[ekey]);
    if (held && held.email !== me.email) throw new Error(`${held.name}님이 ${held.since}부터 수정 중이라 저장하지 않았습니다. 수정이 끝난 뒤 다시 저장해 주세요.`);

    const keys = Object.keys(patch || {}).filter(k => COLS.some(c => c.k === k));
    if (!keys.length) return { personPatch: cur };
    // 다른 사람이 먼저 고친 칸이 있으면 아무것도 쓰지 않는다 (예: 둘이 동시에 「내가 담당하기」)
    const conflicts = base ? findConflicts_(cur, patch, base, keys) : [];
    if (conflicts.length) return { conflicts: conflicts, personPatch: cur, oldId: String(id) };
    keys.forEach(k => {
      const col = COLS.find(c => c.k === k);
      if (!canEdit_(me, cur, col, patch)) {
        throw new Error(`[${col.l}] 칸은 ${whoLabel_(col)}만 고칠 수 있습니다.`);
      }
      ensureCol_(sh, map, col);
    });
    if (keys.indexOf('empNo') >= 0) {
      const emp = String(patch.empNo || '').trim();
      if (emp && emp !== cur.empNo && findPersonRow_(sh, map, emp) > 0) throw new Error(`사원번호 ${emp}가 이미 있습니다.`);
    }
    // 바뀐 칸만 쓴다 (수식이 있는 다른 칸은 건드리지 않는다). 이어진 칸은 한 번에 쓰고, 쓰기 중간에 읽지 않아 한 번에 보내진다
    const now = new Date();
    const hist = [];
    const cols = [];
    keys.forEach(k => {
      const col = COLS.find(c => c.k === k);
      const v = cellValue_(col, values[map[k] - 1], patch[k]);
      const from = histVal_(col, values[map[k] - 1]), to = histVal_(col, v);
      if (from !== to) hist.push([now, cur.empNo || cur.id, cur.name, col.l, from, to, me.name || me.email]);
      values[map[k] - 1] = v;
      cols.push(map[k]);
    });
    if (map.updated) { values[map.updated - 1] = now; cols.push(map.updated); }
    if (map.editor) { values[map.editor - 1] = me.name || me.email; cols.push(map.editor); }
    writeCells_(sh, row, values, cols);
    writeHistory_(ctx.ss, hist);

    // 다시 읽지 않고 저장한 값으로 결과를 만들고, 캐시의 그 사람만 바꾼다. 내 수정 잠금도 같이 푼다 (화면은 저장을 누르며 이미 닫혔다)
    const saved = rowToPerson_(values, map, row);
    const extra = {};
    if (held) extra[ekey] = '0';
    commitDelta_(CK.people, d => {
      d.set = d.set || {};
      if (saved.id !== String(id)) d.set[String(id)] = null; // 사원번호를 바꾼 경우 예전 id는 지운다
      d.set[saved.id] = saved;
    }, saved.id !== String(id) ? [String(id), saved.id] : [saved.id], extra);
    return { personPatch: saved, oldId: String(id) };
  } finally {
    lock.releaseLock();
  }
}

/** 내가 고치려는 칸 중, 내가 화면을 연 뒤 다른 사람이 먼저 다른 값으로 바꾼 칸 */
function findConflicts_(cur, patch, base, keys) {
  const norm = (col, v) => col.t === 'bool' ? !!v : String(v == null ? '' : v).trim();
  return keys.filter(k => k in base).map(k => COLS.find(c => c.k === k)).filter(col => {
    const now = norm(col, cur[col.k]);
    return now !== norm(col, base[col.k]) && now !== norm(col, patch[col.k]);
  }).map(col => ({ k: col.k, l: col.l, now: col.t === 'bool' ? (cur[col.k] ? '체크' : '체크 안 됨') : String(cur[col.k] || '(빈 칸)') }));
}

/** 총괄·관리자: 대상자 한 명 추가 */
function apiAddPerson(fields) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');
  if (!me.isLeader && !me.isAdmin) throw new Error('대상자 추가는 총괄 또는 관리자만 할 수 있습니다.');
  if (!String(fields.name || '').trim()) throw new Error('성명을 입력해 주세요.');
  return apiImportPeople([fields]);
}

/** 총괄·관리자: 대상자 삭제 (행 삭제) */
function apiDeletePerson(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');
  if (!me.isLeader && !me.isAdmin) throw new Error('대상자 삭제는 총괄 또는 관리자만 할 수 있습니다.');
  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  try {
    const sh = peopleSheetOrThrow_(ctx.ss);
    const row = findPersonRow_(sh, colMap_(sh), String(id));
    if (row < 0) throw new Error('대상자를 찾을 수 없습니다.');
    const map = colMap_(sh), v = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
    writeHistory_(ctx.ss, [[new Date(), String(id), map.name ? cellText_(v[map.name - 1]) : '', '대상자 삭제', '', '삭제', me.name || me.email]]);
    keepOneRow_(sh, 1);
    sh.deleteRow(row);
    markChanged_('people', null);
  } finally {
    lock.releaseLock();
  }
  return refreshPart_('people', true);
}

/**
 * 구글 시트는 고정 행(제목)만 남기고 나머지 행을 모두 지우는 것을 막는다
 * ("고정되지 않은 행을 모두 삭제할 수는 없습니다"). 그럴 때는 맨 아래에 빈 행을 하나 덧붙여 둔다.
 */
function keepOneRow_(sh, deleting) {
  const max = sh.getMaxRows();
  if (max - deleting <= sh.getFrozenRows() || max - deleting < 1) sh.insertRowsAfter(max, 1);
}

/**
 * 총괄·관리자: 명단에서 체크한 대상자를 한 번에 삭제 (행 삭제)
 * 붙어 있는 행은 묶어서 아래쪽부터 지운다 (2천 명을 모두 골라도 몇 번이면 끝난다).
 * 응대기록·첨부는 남겨 둔다.
 */
function apiDeletePeople(ids) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');
  if (!me.isLeader && !me.isAdmin) throw new Error('대상자 삭제는 총괄 또는 관리자만 할 수 있습니다.');
  const want = {};
  (ids || []).forEach(id => { want[String(id)] = true; });
  if (!Object.keys(want).length) throw new Error('삭제할 대상자를 골라 주세요.');

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  let count = 0;
  try {
    const sh = peopleSheetOrThrow_(ctx.ss);
    const all = sh.getDataRange().getValues();
    const map = colMapFrom_(all[0] || []);
    const rows = [];
    all.slice(1).forEach((r, i) => {
      const id = (map.empNo ? cellText_(r[map.empNo - 1]) : '') || 'r' + (i + 2);
      if (want[id]) rows.push(i + 2);
    });
    if (!rows.length) throw new Error('대상자를 찾을 수 없습니다. 새로고침해 주세요.');
    const now = new Date();
    writeHistory_(ctx.ss, rows.map(r => { const v = all[r - 1]; return [now, (map.empNo ? cellText_(v[map.empNo - 1]) : '') || 'r' + r, map.name ? cellText_(v[map.name - 1]) : '', '대상자 삭제', '', '삭제', me.name || me.email]; }));
    keepOneRow_(sh, rows.length);
    // 아래쪽 묶음부터 지워야 위쪽 행 번호가 밀리지 않는다
    for (let k = rows.length - 1; k >= 0;) {
      let start = rows[k], n = 1;
      while (k - n >= 0 && rows[k - n] === start - 1) { start--; n++; }
      sh.deleteRows(start, n);
      k -= n;
    }
    count = rows.length;
    markChanged_('people', null); // 아래쪽 행 번호가 밀리므로 화면은 전체를 다시 받는다
  } finally {
    lock.releaseLock();
  }
  return Object.assign(refreshPart_('people', true), { deleted: count });
}

/**
 * 총괄·관리자: 시트에서 복사한 내용 붙여넣기. rows: [{empNo, name, ...}]
 * 사원번호가 같으면 붙여넣은 칸만 갱신, 없으면 추가. 시트 요청은 읽기 1번 + 쓰기 1번.
 */
function apiImportPeople(rows) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');
  if (!me.isLeader && !me.isAdmin) throw new Error('붙여넣기는 총괄 또는 관리자만 할 수 있습니다.');

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  let added = 0, updated = 0, unchanged = 0, skipped = 0;
  try {
    const sh = peopleSheetOrThrow_(ctx.ss);
    const map = colMap_(sh);
    COLS.forEach(c => { if (!map[c.k] && (rows || []).some(src => c.k in src)) ensureCol_(sh, map, c); });
    const width = sh.getLastColumn();
    const last = sh.getLastRow();
    const data = last >= 2 ? sh.getRange(2, 1, last - 1, width).getValues() : [];
    const byEmp = {};
    data.forEach((r, i) => { const e = map.empNo ? cellText_(r[map.empNo - 1]) : ''; if (e) byEmp[e] = i; });
    const now = new Date();
    const hist = [], ids = [];
    let noId = false;

    (rows || []).forEach(src => {
      // 이미 있는 사람(같은 사원번호)은 사원번호만으로 갱신한다 (예: 다른 시스템의 제출 명단으로 「시스템 등록」만 체크). 새 사람은 성명이 있어야 한다
      const emp = String(src.empNo || '').trim();
      const isNew = !(emp && byEmp[emp] !== undefined);
      const name = String(src.name || '').trim();
      if (isNew && !name) { skipped++; return; }
      if (emp) ids.push(emp); else noId = true;
      let r;
      if (!isNew) { r = data[byEmp[emp]]; updated++; }
      else { r = new Array(width).fill(''); data.push(r); if (emp) byEmp[emp] = data.length - 1; added++; }
      let changed = 0;
      COLS.forEach(c => {
        if (!(c.k in src) || !map[c.k]) return;
        const old = r[map[c.k] - 1];
        r[map[c.k] - 1] = c.t === 'bool' ? cellValue_(c, old, boolOf_(c, src[c.k])) : String(src[c.k] == null ? '' : src[c.k]).trim();
        if (histVal_(c, old) !== histVal_(c, r[map[c.k] - 1])) changed++;
      });
      if (!isNew && !changed) { unchanged++; return; } // 바뀐 게 없으면 최종 수정자도 그대로 둔다
      hist.push([now, emp, name || (map.name ? cellText_(r[map.name - 1]) : ''), '업로드', '', isNew ? '추가' : `${changed}칸 갱신`, me.name || me.email]);
      if (map.updated) r[map.updated - 1] = now;
      if (map.editor) r[map.editor - 1] = me.name || me.email;
    });
    if (data.length) { ensureSize_(sh, data.length + 1, width); sh.getRange(2, 1, data.length, width).setValues(data); }
    writeHistory_(ctx.ss, hist);
    markChanged_('people', noId ? null : ids);
  } finally {
    lock.releaseLock();
  }
  return Object.assign(refreshPart_('people', true), { added: added, updated: updated - unchanged, unchanged: unchanged, skipped: skipped });
}

/**
 * 총괄·관리자: 명단에서 체크한 대상자들을 한 번에 바꾼다
 * patch: { owner?, owner2?, <체크 칸 키>: true/false … } — 넣은 칸만 바꾸고, 담당자는 '' 이면 비운다
 */
function apiBulkUpdate(ids, patch) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');
  if (!me.isLeader && !me.isAdmin) throw new Error('일괄 변경은 총괄 또는 관리자만 할 수 있습니다.');
  patch = patch || {};
  const keys = Object.keys(patch).filter(k => k === 'owner' || k === 'owner2' || COLS.some(c => c.k === k && c.t === 'bool'));
  const want = {};
  (ids || []).forEach(id => { want[String(id)] = true; });
  if (!keys.length || !Object.keys(want).length) throw new Error('대상자와 바꿀 내용을 골라 주세요.');
  const names = ctx.members.map(m => m.name);
  keys.forEach(k => {
    if (k !== 'owner' && k !== 'owner2') { patch[k] = !!patch[k]; return; }
    patch[k] = String(patch[k] || '').trim();
    if (patch[k] && names.indexOf(patch[k]) < 0) throw new Error(`[담당자] 시트에 없는 이름입니다: ${patch[k]}`);
  });

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  let count = 0;
  try {
    const sh = peopleSheetOrThrow_(ctx.ss);
    const all = sh.getDataRange().getValues();
    const map = colMapFrom_(all[0] || []);
    keys.forEach(k => ensureCol_(sh, map, COLS.find(c => c.k === k)));
    const rows = all.slice(1);
    if (!rows.length) throw new Error('대상자가 없습니다.');
    // 바꿀 열만 통째로 읽은 값에서 고쳐 한 번에 쓴다 (사람 수와 관계없이 열마다 한 번)
    const write = keys.concat(['updated', 'editor'].filter(k => map[k]));
    const cols = {};
    write.forEach(k => { cols[k] = rows.map(r => [r[map[k] - 1] == null ? '' : r[map[k] - 1]]); });
    const now = new Date(), who = me.name || me.email, hist = [], changed = [];
    rows.forEach((r, i) => {
      const id = (map.empNo ? cellText_(r[map.empNo - 1]) : '') || 'r' + (i + 2);
      if (!want[id]) return;
      count++;
      changed.push(id);
      const name = map.name ? cellText_(r[map.name - 1]) : '';
      keys.forEach(k => {
        const col = COLS.find(c => c.k === k), old = cols[k][i][0];
        const v = col.t === 'bool' ? cellValue_(col, old, patch[k]) : patch[k];
        if (histVal_(col, old) !== histVal_(col, v)) hist.push([now, id, name, col.l, histVal_(col, old), histVal_(col, v), who]);
        cols[k][i][0] = v;
      });
      if (cols.updated) cols.updated[i][0] = now;
      if (cols.editor) cols.editor[i][0] = who;
    });
    if (!count) throw new Error('대상자를 찾을 수 없습니다. 새로고침해 주세요.');
    write.forEach(k => sh.getRange(2, map[k], rows.length, 1).setValues(cols[k]));
    writeHistory_(ctx.ss, hist);
    markChanged_('people', changed);
  } finally {
    lock.releaseLock();
  }
  return Object.assign(refreshPart_('people', true), { updatedCount: count });
}

/** 응대기록 추가: 누구든 응대한 사람이 남긴다 */
function apiAddLog(id, kind, body, row) {
  begin_();
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'review');
  if (!me.name && !me.isAdmin) throw new Error('[담당자] 시트에 등록된 사람만 응대기록을 남길 수 있습니다.');
  const text = String(body || '').trim();
  if (!text) throw new Error('응대 내용을 입력해 주세요.');
  const sh = peopleSheetOrThrow_(ctx.ss);
  const head = headerOf_(sh), map = head.map;
  const found = readPersonRow_(sh, map, String(id), row, head.width);
  if (!found) throw new Error('대상자를 찾을 수 없습니다.');
  const p = rowToPerson_(found.values, map, found.row);
  if (!canSee_(me, p)) throw new Error('열람 범위 밖의 대상자입니다.');
  const now = new Date();
  const k = LOG_KINDS.indexOf(kind) >= 0 ? kind : '기타';
  const entry = { date: fmt(now, 'yyyy-MM-dd HH:mm'), empNo: p.empNo, name: p.name, author: me.name || me.email, kind: k, body: text };
  // 기록과 캐시 갱신을 한 번에: 시트 전체를 다시 읽지 않고 캐시 맨 앞에 넣는다 (동시에 남긴 기록이 빠지지 않게 잠금 안에서)
  withLock_(() => {
    const lg = yearSheet_(ctx.ss, SHEET.LOGS);
    entry.row = lg.getLastRow() + 1; // 쓰기 전에 행 번호를 정한다 (쓴 뒤 묻으면 쓰기를 먼저 보내느라 느리다)
    lg.appendRow([now, p.empNo, p.name, me.name || me.email, k, text]);
    commitDelta_(CK.logs, d => { d.add = [entry].concat(d.add || []); }, [entry]);
  });
  return { logAdded: entry };
}

/**
 * 대상자 업로드 양식 (총괄·관리자)
 * 접속한 사람의 드라이브에 "연말정산 대상자 업로드 양식" 스프레드시트를 하나 만들어 두고(다음부터는 다시 씀),
 * 열 제목·담당자 목록을 최신으로 맞춘 뒤 엑셀(.xlsx)로 내려받는 주소를 돌려준다.
 * withPeople=true면 지금 볼 수 있는 대상자 명단을 채워서 준다 (엑셀에서 고쳐 다시 올리기용).
 */
function apiTemplateLink(withPeople) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'review');
  if (!me.isLeader && !me.isAdmin) throw new Error('양식 다운로드는 총괄 또는 관리자만 할 수 있습니다.');

  const props = PropertiesService.getUserProperties();
  let ss = null;
  const id = props.getProperty('TEMPLATE_ID');
  if (id) {
    try {
      const f = DriveApp.getFileById(id);
      if (!f.isTrashed()) ss = SpreadsheetApp.openById(id);
    } catch (e) { ss = null; /* 지워졌거나 권한 없음: 새로 만든다 */ }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('연말정산 대상자 업로드 양식');
    props.setProperty('TEMPLATE_ID', ss.getId());
  }

  const header = COLS.map(c => c.l);
  const ROWS = 1000;
  const rows = withPeople ? cached_(CK.people, () => readPeople_(ctx.ss)).filter(p => canSee_(me, p)).map(p => COLS.map(c => c.t === 'bool' ? (p[c.k] ? 'O' : '') : p[c.k])) : [];
  let sh = ss.getSheetByName('대상자') || ss.getSheets()[0].setName('대상자');
  sh.clear();
  sh.getDataRange().clearDataValidations();
  ensureSize_(sh, Math.max(ROWS, rows.length) + 1, header.length);
  sh.getRange(1, 1, 1, header.length).setValues([header])
    .setBackground('#efefef').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 42);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(4);
  COLS.forEach((c, i) => sh.setColumnWidth(i + 1, c.t === 'long' ? 220 : c.t === 'bool' ? 90 : 110));

  const boolRule = SpreadsheetApp.newDataValidation().requireValueInList(['O', 'X'], true).setAllowInvalid(true).build();
  COLS.forEach((c, i) => { if (c.t === 'bool') sh.getRange(2, i + 1, ROWS, 1).setDataValidation(boolRule).setHorizontalAlignment('center'); });
  const staff = ctx.members.map(m => m.name);
  if (staff.length) {
    const staffRule = SpreadsheetApp.newDataValidation().requireValueInList(staff, true).setAllowInvalid(true).build();
    ['owner', 'owner2'].forEach(k => sh.getRange(2, COLS.findIndex(c => c.k === k) + 1, ROWS, 1).setDataValidation(staffRule));
  }
  sh.getRange(2, COLS.findIndex(c => c.k === 'empNo') + 1, ROWS, 1).setNumberFormat('@'); // 사원번호 앞자리 0 유지

  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  const count = rows.length;

  let guide = ss.getSheetByName('작성 안내') || ss.insertSheet('작성 안내');
  guide.clear();
  const lines = [
    ['연말정산 대상자 업로드 양식 작성 안내'],
    [''],
    ['· [대상자] 시트 2행부터 한 사람씩 적고, 웹앱 서류 검토 > 대상자 업로드에 이 파일을 올리세요.'],
    ['· 성명은 꼭 적어야 합니다. 사원번호가 이미 있으면 그 사람 정보를 갱신하고, 없으면 새로 추가합니다.'],
    ['· 빈 칸은 기존 값을 그대로 둡니다. 필요 없는 열은 비워 두거나 지워도 됩니다.'],
    ['· 체크 항목(휴직여부, 퇴사여부, 종전근무지 여부, 시스템 등록 등)은 O로 적습니다. 이미 체크된 것을 풀려면 X로 적습니다.'],
    [`· 담당자·2차검토 담당자는 [담당자] 목록의 이름과 똑같이 적어야 내 담당으로 연결됩니다: ${staff.join(', ') || '(담당자 없음)'}`],
    ['· 열 순서는 바꿔도 됩니다. 1행 제목(열 이름)으로 맞춥니다.'],
    [''],
    ['예시 (이 시트는 올려도 읽지 않습니다)'],
  ];
  guide.getRange(1, 1, lines.length, 1).setValues(lines);
  guide.getRange('A1').setFontSize(13).setFontWeight('bold');
  guide.getRange(lines.length + 1, 1, 2, 8).setValues([
    ['No.', '부서', '사원번호', '성명', '직급', '담당자', '2차검토 담당자', '시스템 등록'],
    ['1', '인사팀', '20110321', '홍길동', '과장', staff[0] || '김담당', staff[1] || '이검토', 'O'],
  ]);
  guide.getRange(lines.length + 1, 1, 1, 8).setBackground('#efefef').setFontWeight('bold');
  guide.setColumnWidth(1, 120);
  ss.setActiveSheet(sh);
  SpreadsheetApp.flush();

  const stamp = fmt(new Date(), 'yyyyMMdd');
  return {
    url: `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?format=xlsx`,
    sheetUrl: ss.getUrl(),
    fileName: `연말정산_대상자_${withPeople ? '명단' : '양식'}_${stamp}.xlsx`,
    count: count,
  };
}

/* ---------- 현황 엑셀 (총괄·관리자, 보고용) ---------- */

/** 화면의 검토 상태와 같은 규칙 */
function statusOf_(p) {
  if (String(p.missing || '').trim()) return '미비서류';
  if (!p.ehr) return '미제출';
  if (!p.verified) return '1차검토';
  if (!p.done2) return '2차검토';
  return '검토완료';
}

/** 내 드라이브의 「연말정산 현황」 시트를 최신으로 채워 엑셀로 내려받는 주소를 준다 (다음부터는 같은 파일을 다시 쓴다) */
function apiExportStatus() {
  begin_();
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireMenu_(me, 'review');
  if (!me.isLeader && !me.isAdmin) throw new Error('현황 내려받기는 총괄 또는 관리자만 할 수 있습니다.');
  const people = cached_(CK.people, () => readPeople_(ctx.ss)).filter(p => canSee_(me, p));

  let ss = null;
  const id = userProp_('EXPORT_ID');
  if (id) {
    try { if (!DriveApp.getFileById(id).isTrashed()) ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; /* 지워졌으면 새로 만든다 */ }
  }
  if (!ss) { ss = SpreadsheetApp.create('연말정산 현황'); setUserProp_('EXPORT_ID', ss.getId()); }

  const STATES = ['미제출', '1차검토', '미비서류', '2차검토', '검토완료'];
  const header = COLS.map(c => c.l).concat('검토 상태', '최종수정', '수정자');
  const rows = people.map(p => COLS.map(c => c.t === 'bool' ? (p[c.k] ? 'O' : '') : p[c.k]).concat(statusOf_(p), p.updated, p.editor));
  const sh = ss.getSheetByName('현황') || ss.getSheets()[0].setName('현황');
  sh.clear();
  ensureSize_(sh, rows.length + 1, header.length);
  sh.getRange(1, 1, 1, header.length).setValues([header]).setBackground('#efefef').setFontWeight('bold').setWrap(true);
  if (rows.length) sh.getRange(2, COLS.findIndex(c => c.k === 'empNo') + 1, rows.length, 1).setNumberFormat('@');
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.setFrozenRows(1);

  // 담당자별 요약
  const by = {};
  people.forEach(p => {
    const o = p.owner || '(미배정)';
    const x = by[o] = by[o] || { n: 0 };
    x.n++; x[statusOf_(p)] = (x[statusOf_(p)] || 0) + 1;
  });
  const sum = Object.keys(by).sort((a, b) => (a === '(미배정)') - (b === '(미배정)') || a.localeCompare(b)).map(o => {
    const x = by[o];
    return [o, x.n].concat(STATES.map(t => x[t] || 0), x.n ? Math.round((x['검토완료'] || 0) / x.n * 100) + '%' : '0%');
  });
  const total = ['합계', people.length].concat(STATES.map(t => people.filter(p => statusOf_(p) === t).length), people.length ? Math.round(people.filter(p => statusOf_(p) === '검토완료').length / people.length * 100) + '%' : '0%');
  const sumSh = ss.getSheetByName('담당자별') || ss.insertSheet('담당자별');
  sumSh.clear();
  const sumHead = ['담당자', '대상'].concat(STATES, '완료율');
  sumSh.getRange(1, 1, 1, sumHead.length).setValues([sumHead]).setBackground('#efefef').setFontWeight('bold');
  sumSh.getRange(2, 1, sum.length + 1, sumHead.length).setValues(sum.concat([total]));
  sumSh.getRange(sum.length + 2, 1, 1, sumHead.length).setFontWeight('bold');
  ss.setActiveSheet(sh);
  SpreadsheetApp.flush();
  return {
    url: `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?format=xlsx`,
    sheetUrl: ss.getUrl(),
    fileName: `연말정산_현황_${viewYear_()}_${fmt(new Date(), 'yyyyMMdd')}.xlsx`,
    count: rows.length,
  };
}

/** 보고 있는 연도의 대상자 시트 (없으면 안내) */
function peopleSheetOrThrow_(ss) {
  const sh = yearSheet_(ss, SHEET.PEOPLE);
  if (!sh) throw new Error(`${viewYear_()}년 대상자 시트가 없습니다. 관리자에게 「새 연도 시작」을 요청하세요.`);
  return sh;
}

// ===================================================================
// Events.gs
// ===================================================================

/**
 * 일정 (대시보드 캘린더). 구글 캘린더와 연결하지 않고 연도별 시트에 저장한다.
 *
 * [일정_2026]  번호 | 시작일 | 종료일 | 제목 | 구분 | 메모 | 작성자 | 삭제(Y)
 *
 * 누구나 조회, 총괄·관리자만 등록/수정/삭제.
 */

const EVENT_KINDS = ['마감', '일정', '교육', '휴무', '기타'];
const ECOL = { ID: 1, START: 2, END: 3, TITLE: 4, KIND: 5, MEMO: 6, AUTHOR: 7, DELETED: 8 };

function setupEventSheet_(ss, year) {
  if (yearSheet_(ss, SHEET.EVENTS, year)) return;
  const sh = ss.insertSheet(`${SHEET.EVENTS}_${year}`);
  const header = ['번호', '시작일', '종료일', '제목', '구분', '메모', '작성자', '삭제(Y)'];
  sh.getRange(1, 1, 1, header.length).setValues([header]);
  styleHeader_(sh.getRange(1, 1, 1, header.length));
  sh.getRange('B2:C').setNumberFormat('yyyy-mm-dd');
  sh.getRange('E2:E').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(EVENT_KINDS).build());
  [50, 100, 100, 260, 70, 320, 80, 60].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  trimCols_(sh, ECOL.DELETED);
}

function readEvents_(ss) {
  return dataRows_(yearSheet_(ss, SHEET.EVENTS), ECOL.DELETED)
    // 예전 설치본이 넣어 둔 예시 일정(작성자 '설치 예시')은 보여주지 않는다
    .filter(r => String(r[0]) && cellText_(r[1]) && String(r[ECOL.DELETED - 1]).toUpperCase() !== 'Y' && String(r[ECOL.AUTHOR - 1]) !== '설치 예시')
    .map(r => {
      const start = cellText_(r[1]);
      const end = cellText_(r[2]) || start;
      return {
        id: String(r[0]),
        start: start,
        end: end < start ? start : end,
        title: String(r[3]),
        kind: EVENT_KINDS.indexOf(String(r[4])) >= 0 ? String(r[4]) : '기타',
        memo: String(r[5] || ''),
        author: String(r[6] || ''),
      };
    })
    .sort((a, b) => a.start.localeCompare(b.start));
}

/** 등록/수정. ev: { id?, start:'yyyy-mm-dd', end?, title, kind, memo } */
function apiSaveEvent(ev) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'dash');
  if (!me.isLeader && !me.isAdmin) throw new Error('일정은 총괄 또는 관리자만 등록·수정할 수 있습니다.');
  const title = String(ev.title || '').trim();
  const start = String(ev.start || '').trim();
  const end = String(ev.end || '').trim();
  if (!title || !/^\d{4}-\d{2}-\d{2}$/.test(start)) throw new Error('제목과 날짜를 입력해 주세요.');
  if (end && end < start) throw new Error('종료일이 시작일보다 빠릅니다.');
  const kind = EVENT_KINDS.indexOf(ev.kind) >= 0 ? ev.kind : '기타';

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  let id;
  try {
    let sh = yearSheet_(ctx.ss, SHEET.EVENTS);
    if (!sh) { setupEventSheet_(ctx.ss, ctx.year); sh = yearSheet_(ctx.ss, SHEET.EVENTS); }
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(([v]) => String(v)) : [];
    const values = [parseDate_(start), end && end !== start ? parseDate_(end) : '', title, kind, String(ev.memo || '').trim(), me.name || me.email];
    id = String(ev.id || '');
    const idx = id ? ids.indexOf(id) : -1;
    if (idx >= 0) {
      sh.getRange(idx + 2, ECOL.START, 1, values.length).setValues([values]);
    } else {
      id = String((ids.length ? Math.max.apply(null, ids.map(Number).filter(n => !isNaN(n))) : 0) + 1);
      sh.getRange(last + 1, 1, 1, ECOL.DELETED).setValues([[id].concat(values, [''])]);
    }
  } finally {
    lock.releaseLock();
  }
  return Object.assign(refreshPart_('events'), { savedId: id });
}

function apiDeleteEvent(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'dash');
  if (!me.isLeader && !me.isAdmin) throw new Error('일정은 총괄 또는 관리자만 삭제할 수 있습니다.');
  const sh = yearSheet_(ctx.ss, SHEET.EVENTS);
  if (!sh) throw new Error('일정 시트가 없습니다.');
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(([v]) => String(v));
  const idx = ids.indexOf(String(id));
  if (idx < 0) throw new Error('일정을 찾을 수 없습니다.');
  sh.getRange(idx + 2, ECOL.DELETED).setValue('Y');
  return refreshPart_('events');
}

// ===================================================================
// Notice.gs
// ===================================================================

/**
 * 공지사항 / 특이사항 안내
 *
 * [공지]     번호 | 작성일시 | 작성자 | 분류 | 중요도 | 제목 | 내용 | 게시시작 | 게시종료 | 고정(Y) | 삭제(Y) | 첨부 | 수정일시
 * [공지댓글] 번호 | 작성일시 | 작성자 | 내용
 * [공지확인] 공지번호 | 이름 | 이메일 | 확인일시   (처음 열어 본 사람. 총괄·관리자가 확인 현황을 본다)
 *
 * 공지·응대지침은 총괄·관리자만, 자료·질문은 누구나 올린다. 읽음 표시는 사람별로 저장(사용자 속성).
 */

const NOTICE = {
  SHEET: '공지',
  COMMENTS: '공지댓글',
  READS: '공지확인',
  TEMPLATES: '공지양식', // 분류별 글쓰기 예시 (분류 | 제목 | 내용)
  CATEGORIES: ['공지', '응대지침', '자료', '질문'],
  LEADER_ONLY: ['공지', '응대지침'],
  LEVELS: ['긴급', '중요', '일반'],
};

const NCOL = { ID: 1, DATE: 2, AUTHOR: 3, CATEGORY: 4, LEVEL: 5, TITLE: 6, BODY: 7, START: 8, END: 9, PINNED: 10, DELETED: 11, FILES: 12, UPDATED: 13, YEAR: 14 };

/** 분류별 글쓰기 예시 기본값 (「공지양식」 시트가 비었을 때) */
const NOTICE_TEMPLATES = {
  '공지': { title: '[공지] 연말정산 서류 제출 안내', body: '■ 대상: \n■ 기간: \n■ 제출 방법: \n■ 문의: ' },
  '응대지침': { title: '[응대지침] ○○ 문의 응대 방법', body: '■ 이런 문의가 오면: \n■ 안내할 내용: \n■ 확인할 서류: \n■ 주의할 점: ' },
  '자료': { title: '[자료] ○○ 서식', body: '■ 자료 설명: \n■ 쓰는 방법: \n(파일을 첨부해 주세요)' },
  '질문': { title: '[질문] ○○ 공제가 되나요?', body: '■ 대상자(사번·이름): \n■ 상황: \n■ 궁금한 점: ' },
};

/** 분류별 글쓰기 예시 { 분류: { title, body } } — 설정 캐시에 같이 담긴다 */
function readNoticeTemplates_(ss) {
  const out = JSON.parse(JSON.stringify(NOTICE_TEMPLATES));
  dataRows_(ss.getSheetByName(NOTICE.TEMPLATES), 3).forEach(r => {
    const c = String(r[0]).trim();
    if (NOTICE.CATEGORIES.indexOf(c) >= 0) out[c] = { title: String(r[1]), body: String(r[2]) };
  });
  return out;
}

/** 총괄·관리자: 분류별 글쓰기 예시 저장 { 분류: { title, body } } */
function apiSaveNoticeTemplates(map) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  if (!me.isLeader && !me.isAdmin) throw new Error('글쓰기 예시는 총괄 또는 관리자만 고칠 수 있습니다.');
  const rows = NOTICE.CATEGORIES.map(c => { const t = (map || {})[c] || {}; return [c, String(t.title || '').trim(), String(t.body || '').trim()]; });
  withLock_(() => {
    let sh = ctx.ss.getSheetByName(NOTICE.TEMPLATES);
    if (!sh) {
      sh = ctx.ss.insertSheet(NOTICE.TEMPLATES);
      styleHeader_(sh.getRange(1, 1, 1, 3).setValues([['분류', '제목', '내용']]));
      sh.setFrozenRows(1);
      trimCols_(sh, 3);
    }
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
    sh.getRange(2, 1, rows.length, 3).setValues(rows);
  });
  dropCache_(CK.ctx);
  return { noticeTemplates: readNoticeTemplates_(ctx.ss) };
}

function setupNoticeSheets_(ss) {
  if (!ss.getSheetByName(NOTICE.SHEET)) {
    const sh = ss.insertSheet(NOTICE.SHEET);
    const header = ['번호', '작성일시', '작성자', '분류', '중요도', '제목', '내용', '게시시작', '게시종료', '고정(Y)', '삭제(Y)', '첨부', '수정일시', '귀속연도'];
    sh.getRange(1, 1, 1, header.length).setValues([header]);
    styleHeader_(sh.getRange(1, 1, 1, header.length));
    sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('H2:I').setNumberFormat('yyyy-mm-dd');
    sh.getRange('M2:M').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('G2:G').setWrap(true);
    [50, 130, 80, 80, 60, 260, 420, 100, 100, 60, 60, 200, 130, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
  ensureHeader_(ss.getSheetByName(NOTICE.SHEET), NCOL.YEAR, '귀속연도');
  if (!ss.getSheetByName(NOTICE.COMMENTS)) {
    const sh = ss.insertSheet(NOTICE.COMMENTS);
    sh.getRange(1, 1, 1, 4).setValues([['번호', '작성일시', '작성자', '내용']]);
    styleHeader_(sh.getRange(1, 1, 1, 4));
    sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('D2:D').setWrap(true);
    [50, 130, 80, 480].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
  readsSheet_(ss);
}

function readsSheet_(ss) {
  let sh = ss.getSheetByName(NOTICE.READS);
  if (!sh) {
    sh = ss.insertSheet(NOTICE.READS);
    sh.getRange(1, 1, 1, 4).setValues([['공지번호', '이름', '이메일', '확인일시']]);
    styleHeader_(sh.getRange(1, 1, 1, 4));
    sh.getRange('D2:D').setNumberFormat('yyyy-mm-dd hh:mm');
    [70, 90, 220, 130].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
  return sh;
}

/** 고정 → 중요도 → 최신순 */
function readNotices_(ss) {
  const sh = ss.getSheetByName(NOTICE.SHEET);

  const comments = {};
  {
    dataRows_(ss.getSheetByName(NOTICE.COMMENTS), 4).forEach(r => {
      const id = String(r[0]);
      if (!id) return;
      (comments[id] = comments[id] || []).push({
        date: r[1] instanceof Date ? fmt(r[1], 'yyyy-MM-dd HH:mm') : String(r[1]),
        author: String(r[2]),
        body: String(r[3]),
      });
    });
  }

  const dt = v => v instanceof Date ? fmt(v, 'yyyy-MM-dd HH:mm') : String(v || '');
  const readers = {};
  dataRows_(ss.getSheetByName(NOTICE.READS), 4).forEach(r => {
    const id = String(r[0]);
    if (id) (readers[id] = readers[id] || []).push({ name: String(r[1]), email: String(r[2]).toLowerCase(), date: dt(r[3]) });
  });
  // 보고 있는 연도의 글 + 연도가 비어 있는 글(예전 글·공통)
  const year = viewYear_();
  return dataRows_(sh, NCOL.YEAR)
    .filter(r => String(r[0]) && String(r[NCOL.DELETED - 1]).toUpperCase() !== 'Y')
    .filter(r => !cellText_(r[NCOL.YEAR - 1]) || cellText_(r[NCOL.YEAR - 1]) === year)
    .map(r => ({
      id: String(r[0]),
      date: dt(r[1]),
      author: String(r[2]),
      category: String(r[3]) || '공지',
      level: NOTICE.LEVELS.indexOf(String(r[4])) >= 0 ? String(r[4]) : '일반',
      title: String(r[5]),
      body: String(r[6]),
      start: cellText_(r[7]),
      end: cellText_(r[8]),
      pinned: String(r[9]).toUpperCase() === 'Y',
      files: filesFromCell_(r[NCOL.FILES - 1]),
      updated: dt(r[NCOL.UPDATED - 1]) || dt(r[1]),
      comments: comments[String(r[0])] || [],
      readers: readers[String(r[0])] || [],
    }))
    .sort((a, b) => (b.pinned - a.pinned) || (NOTICE.LEVELS.indexOf(a.level) - NOTICE.LEVELS.indexOf(b.level)) || b.date.localeCompare(a.date));
}

/** 등록/수정. n: { id?, category, level, title, body, start, end, pinned, files } */
function apiSaveNotice(n) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'notice');
  if (!me.name && !me.isAdmin) throw new Error('[담당자] 시트에 등록된 사람만 글을 쓸 수 있습니다.');
  const lead = me.isLeader || me.isAdmin;

  const title = String(n.title || '').trim();
  const body = String(n.body || '').trim();
  if (!title || !body) throw new Error('제목과 내용을 입력해 주세요.');
  const category = NOTICE.CATEGORIES.indexOf(n.category) >= 0 ? n.category : '질문';
  if (NOTICE.LEADER_ONLY.indexOf(category) >= 0 && !lead) throw new Error(`[${category}]는 총괄 또는 관리자만 올릴 수 있습니다.`);
  const level = lead && NOTICE.LEVELS.indexOf(n.level) >= 0 ? n.level : '일반';
  const start = String(n.start || ''), end = String(n.end || '');
  if (start && end && start > end) throw new Error('게시 종료일이 시작일보다 빠릅니다.');
  const pinned = !!n.pinned && lead;
  const now = new Date();

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  let id;
  try {
    const sh = ctx.ss.getSheetByName(NOTICE.SHEET);
    const last = sh.getLastRow();
    const rows = last >= 2 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    id = String(n.id || '');
    const idx = id ? rows.findIndex(r => String(r[0]) === id) : -1;
    const values = [category, level, title, body, parseDate_(start), parseDate_(end), pinned ? 'Y' : ''];
    if (idx >= 0) {
      if (String(rows[idx][2]) !== me.name && !lead) throw new Error('본인 글만 고칠 수 있습니다.');
      sh.getRange(idx + 2, NCOL.CATEGORY, 1, values.length).setValues([values]);
      sh.getRange(idx + 2, NCOL.FILES, 1, 2).setValues([[filesToCell_(n.files), now]]);
    } else {
      id = String((rows.length ? Math.max.apply(null, rows.map(r => Number(r[0]) || 0)) : 0) + 1);
      sh.getRange(last + 1, 1, 1, NCOL.YEAR).setValues([[id, now, me.name || me.email].concat(values, ['', filesToCell_(n.files), now, viewYear_()])]);
    }
  } finally {
    lock.releaseLock();
  }
  registerFiles_('notice', id, title, n.files, me);
  markRead_(id);
  return Object.assign(refreshPart_('notices'), { savedId: id, reads: getReads_() });
}

function apiDeleteNotice(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'notice');
  const sh = ctx.ss.getSheetByName(NOTICE.SHEET);
  const rows = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 3).getValues();
  const idx = rows.findIndex(r => String(r[0]) === String(id));
  if (idx < 0) throw new Error('글을 찾을 수 없습니다.');
  if (rows[idx][2] !== me.name && !me.isLeader && !me.isAdmin) throw new Error('본인 글만 삭제할 수 있습니다.');
  sh.getRange(idx + 2, NCOL.DELETED).setValue('Y');
  return refreshPart_('notices');
}

function apiAddNoticeComment(id, body) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'notice');
  if (!me.name && !me.isAdmin) throw new Error('[담당자] 시트에 등록된 사람만 댓글을 쓸 수 있습니다.');
  const text = String(body || '').trim();
  if (!text) throw new Error('댓글 내용을 입력해 주세요.');
  const now = new Date();
  const comment = { date: fmt(now, 'yyyy-MM-dd HH:mm'), author: me.name || me.email, body: text };
  // 기록과 캐시 갱신을 한 번에 (동시에 단 댓글이 캐시에서 빠지지 않게)
  withLock_(() => {
    ctx.ss.getSheetByName(NOTICE.COMMENTS).appendRow([String(id), now, me.name || me.email, text]);
    patchCache_(CK.notices, list => { const n = list.find(x => x.id === String(id)); if (n) n.comments.push(comment); });
  });
  return { commentAdded: { id: String(id), comment: comment } };
}

/* ---------- 읽음 표시 (사람마다 따로: 웹앱이 "접속한 사용자" 권한으로 실행되므로 사용자 속성에 저장) ---------- */

function getReads_() {
  try {
    return JSON.parse(userProp_('READ_NOTICES') || '[]');
  } catch (e) {
    return [];
  }
}

/** 처음 열어 본 사람을 [공지확인]에 남긴다 (이미 있으면 그대로) */
function recordRead_(id, me) {
  if (!me.email) return;
  id = String(id);
  withLock_(() => {
    const ss = book_();
    const n = cached_(CK.notices, () => readNotices_(ss)).find(x => x.id === id);
    if (!n || n.author === (me.name || me.email) || n.readers.some(r => r.email === me.email)) return; // 쓴 사람은 세지 않는다
    const now = new Date();
    readsSheet_(ss).appendRow([id, me.name || me.email, me.email, now]);
    patchCache_(CK.notices, list => { const x = list.find(y => y.id === id); if (x) x.readers.push({ name: me.name || me.email, email: me.email, date: fmt(now, 'yyyy-MM-dd HH:mm') }); });
  });
}

function markRead_(id) {
  const list = getReads_().filter(x => x !== String(id));
  list.push(String(id));
  setUserProp_('READ_NOTICES', JSON.stringify(list.slice(-500)));
  return list;
}

function apiMarkRead(id) {
  begin_();
  recordRead_(id, currentMember_(getContext().members));
  return { reads: markRead_(id) };
}

function apiMarkUnread(id) {
  const list = getReads_().filter(x => x !== String(id));
  setUserProp_('READ_NOTICES', JSON.stringify(list));
  return { reads: list };
}

// ===================================================================
// Rules.gs
// ===================================================================

/**
 * 연말정산 기준 (공제 요건·제출서류·응대 기준 모음)
 *
 * [기준]          번호 | 분류 | 제목 | 내용 | 적용 귀속연도 | 담당 | 원문 링크 | 최종수정 | 수정자 | 삭제(Y) | 첨부
 * [기준개정이력]  번호 | 일시 | 수정자 | 개정 내용
 *
 * 누구나 조회, 총괄·관리자만 등록/수정/삭제 (시트 보호로도 막는다).
 */

const RULES = {
  SHEET: '기준',
  HISTORY: '기준개정이력',
  CATEGORIES: ['인적공제', '주택자금·월세', '의료비', '교육비', '기부금', '신용카드 등', '연금·보험', '제출서류', '응대 기준', '기타'],
};

const RCOL = { ID: 1, CATEGORY: 2, TITLE: 3, BODY: 4, YEAR: 5, OWNER: 6, LINK: 7, UPDATED: 8, EDITOR: 9, DELETED: 10, FILES: 11 };

// 처음 설치할 때 넣는 예시 (세법은 해마다 바뀌므로 국세청 안내로 확인 후 고쳐 쓰도록 표시)
const SAMPLE_RULES = [
  ['인적공제', '기본공제 대상 부양가족 요건', '(예시 · 국세청 안내로 최신 기준 확인 후 사용)\n· 1인당 150만원 소득공제\n· 연간 소득금액 100만원 이하 (근로소득만 있으면 총급여 500만원 이하)\n· 나이: 직계존속 만 60세 이상, 직계비속 만 20세 이하, 형제자매 만 20세 이하 또는 60세 이상\n· 장애인은 나이 제한 없음 (소득 요건은 적용)\n· 같은 사람을 두 명이 공제할 수 없음 → 맞벌이 부부·형제 중복 여부 꼭 확인'],
  ['주택자금·월세', '월세액 세액공제', '(예시 · 국세청 안내로 최신 기준 확인 후 사용)\n· 무주택 세대의 세대주, 총급여 8천만원 이하\n· 국민주택규모(85㎡) 이하 또는 기준시가 4억원 이하 주택\n· 연 1,000만원 한도, 총급여 5,500만원 이하 17% / 그 외 15%\n· 제출: 임대차계약서 사본, 월세 이체 내역 (주민등록 주소지와 계약서 주소 일치 확인)'],
  ['주택자금·월세', '주택임차차입금 원리금 상환액', '(예시 · 국세청 안내로 최신 기준 확인 후 사용)\n· 무주택 세대의 세대주, 국민주택규모 주택 임차\n· 상환액의 40% 소득공제, 주택마련저축 납입액과 합산 연 400만원 한도\n· 제출: 주택자금상환증명서(금융기관), 임대차계약서, 주민등록등본'],
  ['의료비', '의료비 세액공제', '(예시 · 국세청 안내로 최신 기준 확인 후 사용)\n· 총급여 3% 초과분의 15% (난임시술비 30%, 미숙아·선천성이상아 20%)\n· 본인·65세 이상·장애인·6세 이하: 한도 없음 / 그 외 부양가족: 연 700만원\n· 실손보험금 받은 금액은 빼야 함\n· 간소화 자료에 없는 의료비(안경 등)는 영수증 별도 제출'],
  ['제출서류', '공통 제출 서류', '(예시 · 회사 기준에 맞게 고쳐 쓰세요)\n· 소득·세액공제신고서\n· 국세청 간소화 자료 PDF (부양가족 자료 제공 동의 포함)\n· 부양가족 변동 시 가족관계증명서\n· 중도입사자: 종전근무지 원천징수영수증·근로소득지급명세서'],
  ['응대 기준', '증빙 서류 받는 방법', '(예시 · 회사 기준에 맞게 고쳐 쓰세요)\n· 증빙은 지정된 경로(웹앱 첨부 또는 회사 메일)로만 받습니다. 개인 메신저 금지\n· 전화 문의는 본인 확인 후 안내\n· 안내한 내용은 응대기록에 남겨 다른 담당자도 볼 수 있게 합니다'],
];

function setupRuleSheets_(ss) {
  if (!ss.getSheetByName(RULES.SHEET)) {
    const sh = ss.insertSheet(RULES.SHEET);
    const header = ['번호', '분류', '제목', '내용', '적용 귀속연도', '담당', '원문 링크', '최종수정', '수정자', '삭제(Y)', '첨부'];
    sh.getRange(1, 1, 1, header.length).setValues([header]);
    styleHeader_(sh.getRange(1, 1, 1, header.length));
    sh.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(RULES.CATEGORIES).build());
    sh.getRange('H2:H').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('D2:D').setWrap(true);
    [50, 100, 220, 480, 90, 80, 200, 130, 80, 70, 200].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
    const year = baseYear_();
    const now = new Date();
    const rows = SAMPLE_RULES.map((r, i) => [i + 1, r[0], r[1], r[2], year, '', '', now, '설치 예시', '', '']);
    sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  }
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

  const history = {};
  {
    dataRows_(ss.getSheetByName(RULES.HISTORY), 4).forEach(r => {
      const id = String(r[0]);
      if (!id) return;
      (history[id] = history[id] || []).push({
        date: r[1] instanceof Date ? fmt(r[1], 'yyyy-MM-dd') : String(r[1]).slice(0, 10),
        editor: String(r[2]),
        note: String(r[3]),
      });
    });
  }

  return dataRows_(sh, RCOL.FILES)
    .filter(r => String(r[0]) && String(r[RCOL.DELETED - 1]).toUpperCase() !== 'Y')
    .map(r => ({
      id: String(r[0]),
      category: String(r[1]),
      title: String(r[2]),
      body: String(r[3]),
      year: cellText_(r[4]),
      owner: String(r[5] || ''),
      link: String(r[6] || ''),
      updated: r[7] instanceof Date ? fmt(r[7], 'yyyy-MM-dd') : String(r[7] || '').slice(0, 10),
      editor: String(r[8] || ''),
      files: filesFromCell_(r[RCOL.FILES - 1]),
      history: (history[String(r[0])] || []).reverse(),
    }))
    // 보고 있는 연도의 기준 + 적용 연도가 비어 있는 기준(공통)
    .filter(r => !r.year || r.year === viewYear_());
}

/** 등록/수정. rule: { id?, category, title, body, year, owner, link, changeNote, files } */
function apiSaveRule(rule) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'rules');
  if (!me.isLeader && !me.isAdmin) throw new Error('연말정산 기준은 총괄 또는 관리자만 등록·수정할 수 있습니다.');

  const title = String(rule.title || '').trim();
  const body = String(rule.body || '').trim();
  if (!title || !body) throw new Error('제목과 내용을 입력해 주세요.');
  const category = RULES.CATEGORIES.indexOf(rule.category) >= 0 ? rule.category : '기타';
  const editor = me.name || me.email;
  const now = new Date();

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  let id;
  try {
    const sh = ctx.ss.getSheetByName(RULES.SHEET);
    const hsh = ctx.ss.getSheetByName(RULES.HISTORY);
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(([v]) => String(v)) : [];
    const values = [category, title, body, String(rule.year || '').trim(), String(rule.owner || '').trim(), String(rule.link || '').trim(), now, editor];

    id = String(rule.id || '');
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
  registerFiles_('rules', id, title, rule.files, me);
  return Object.assign(refreshPart_('rules'), { savedId: id });
}

function apiDeleteRule(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'rules');
  if (!me.isLeader && !me.isAdmin) throw new Error('총괄 또는 관리자만 삭제할 수 있습니다.');
  const sh = ctx.ss.getSheetByName(RULES.SHEET);
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(([v]) => String(v));
  const idx = ids.indexOf(String(id));
  if (idx < 0) throw new Error('기준을 찾을 수 없습니다.');
  sh.getRange(idx + 2, RCOL.DELETED).setValue('Y');
  ctx.ss.getSheetByName(RULES.HISTORY).appendRow([String(id), new Date(), me.name || me.email, '삭제']);
  return refreshPart_('rules');
}

// ===================================================================
// Files.gs
// ===================================================================

/**
 * 첨부 파일 (구글 드라이브)
 *
 * [설정] > "첨부 폴더 ID" 의 드라이브 폴더 아래에 구분별 하위 폴더를 만들어 저장한다.
 * 증빙 서류에는 개인정보가 들어 있으므로 이 폴더는 담당자에게만 공유한다 (관리 > 권한 한 번에 적용).
 *
 * [첨부] 시트에 모든 첨부를 한 줄씩 기록해 [첨부파일] 메뉴에서 한곳에 모아 본다.
 *   파일ID | 올린일시 | 올린사람 | 구분 | 대상번호 | 대상 | 파일명 | URL | 크기 | 형식 | 메모 | 삭제(Y)
 * 공지·기준 글에는 첨부 목록을 JSON 문자열로도 저장한다: [{id, name, url, size, mime}]
 */

const FILES = {
  SHEET: '첨부',
  MAX_BYTES: 10 * 1024 * 1024,
  AREAS: { person: '대상자 증빙', notice: '공지사항', rules: '연말정산 기준', etc: '일반 자료' },
  MENU: { person: 'review', notice: 'notice', rules: 'rules', etc: 'files' },
};

const FCOL = { ID: 1, DATE: 2, UPLOADER: 3, AREA: 4, REF: 5, REF_LABEL: 6, NAME: 7, URL: 8, SIZE: 9, MIME: 10, MEMO: 11, DELETED: 12, YEAR: 13 };

function setupFileSheet_(ss) {
  if (ss.getSheetByName(FILES.SHEET)) { ensureHeader_(ss.getSheetByName(FILES.SHEET), FCOL.YEAR, '귀속연도'); return; }
  const sh = ss.insertSheet(FILES.SHEET);
  const header = ['파일ID', '올린일시', '올린사람', '구분', '대상번호', '대상', '파일명', 'URL', '크기', '형식', '메모', '삭제(Y)', '귀속연도'];
  sh.getRange(1, 1, 1, header.length).setValues([header]);
  styleHeader_(sh.getRange(1, 1, 1, header.length));
  sh.getRange('B2:B').setNumberFormat('yyyy-mm-dd hh:mm');
  [120, 130, 80, 100, 80, 160, 260, 220, 80, 120, 200, 60, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.hideColumns(1);
  sh.setFrozenRows(1);
}

/**
 * file: { name, mimeType, data(base64), area, ref?, refLabel?, memo? } → 첨부 정보
 * 대상자 증빙과 일반 자료는 올리자마자 [첨부]에 기록하고, 공지·기준은 글을 저장할 때 기록한다.
 */
function apiUploadFile(file) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  if (!me.name && !me.isAdmin) throw new Error('[담당자] 시트에 등록된 사람만 파일을 올릴 수 있습니다.');
  const area = FILES.AREAS[file.area] ? file.area : 'etc';
  requireMenu_(me, FILES.MENU[area]);

  if (area === 'person') {
    const p = cached_(CK.people, () => readPeople_(ctx.ss)).find(x => (x.empNo || x.id) === String(file.ref || ''));
    if (!p || !canSee_(me, p)) throw new Error('열람 범위 밖의 대상자에게는 파일을 올릴 수 없습니다.');
  }
  const name = String(file.name || '').trim() || '첨부파일';
  const bytes = Utilities.base64Decode(String(file.data || ''));
  if (!bytes.length) throw new Error('빈 파일은 올릴 수 없습니다.');
  if (bytes.length > FILES.MAX_BYTES) throw new Error('10MB 이하 파일만 올릴 수 있습니다. 큰 파일은 드라이브에 직접 올리고 링크를 붙여주세요.');

  const folder = areaFolder_(FILES.AREAS[area], ctx);
  const created = folder.createFile(Utilities.newBlob(bytes, file.mimeType || 'application/octet-stream', name));
  created.setDescription(`올린 사람: ${me.name || me.email}${file.refLabel ? ` / 대상: ${file.refLabel}` : ''}`);
  const info = { id: created.getId(), name: created.getName(), url: created.getUrl(), size: bytes.length, mime: created.getMimeType() };

  if (area === 'person' || area === 'etc') {
    registerFiles_(area, String(file.ref || ''), String(file.refLabel || ''), [info], me, String(file.memo || ''));
    return Object.assign({ file: info }, refreshPart_('files'));
  }
  return { file: info };
}

function areaFolder_(areaName, ctx) {
  const id = String((ctx ? ctx.cfg : getConfig())[CFG.DRIVE_FOLDER] || '').trim();
  if (!id) throw new Error('첨부 폴더가 설정되지 않았습니다. 관리자에게 관리 > 설정 > "첨부 폴더" 입력을 요청하세요.');
  let root;
  try {
    root = DriveApp.getFolderById(id);
  } catch (e) {
    throw new Error('첨부 폴더에 접근할 수 없습니다. 폴더가 "편집자"로 공유되어 있는지 관리자에게 확인하세요.');
  }
  const it = root.getFoldersByName(areaName);
  return it.hasNext() ? it.next() : root.createFolder(areaName);
}

/** [첨부] 시트에 아직 없는 파일만 기록 */
function registerFiles_(area, ref, refLabel, files, me, memo) {
  const list = (files || []).filter(f => f && f.id);
  if (!list.length) return;
  // 마지막 행 다음에 쓰므로 동시에 올리면 같은 행을 덮어쓸 수 있다 → 잠금 안에서 기록
  withLock_(() => registerRows_(area, ref, refLabel, list, me, memo));
}

function registerRows_(area, ref, refLabel, list, me, memo) {
  const sh = book_().getSheetByName(FILES.SHEET);
  const last = sh.getLastRow();
  const have = new Set(last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(([v]) => String(v)) : []);
  const now = new Date();
  const rows = list.filter(f => !have.has(String(f.id))).map(f => [
    String(f.id), now, me.name || me.email, FILES.AREAS[area], ref, refLabel, String(f.name), String(f.url || ''), Number(f.size) || 0, String(f.mime || ''), memo || '', '', viewYear_(),
  ]);
  if (rows.length) sh.getRange(last + 1, 1, rows.length, rows[0].length).setValues(rows);
  dropCache_(CK.files);
}

function readFiles_(ss) {
  const sh = ss.getSheetByName(FILES.SHEET);
  const areaKey = {};
  Object.keys(FILES.AREAS).forEach(k => { areaKey[FILES.AREAS[k]] = k; });
  const year = viewYear_();
  return dataRows_(sh, FCOL.YEAR)
    .filter(r => String(r[0]) && String(r[FCOL.DELETED - 1]).toUpperCase() !== 'Y')
    .filter(r => !cellText_(r[FCOL.YEAR - 1]) || cellText_(r[FCOL.YEAR - 1]) === year)
    .map(r => ({
      id: String(r[0]),
      date: r[1] instanceof Date ? fmt(r[1], 'yyyy-MM-dd HH:mm') : String(r[1]),
      uploader: String(r[2]),
      area: areaKey[String(r[3])] || 'etc',
      ref: cellText_(r[4]),
      refLabel: String(r[5]),
      name: String(r[6]),
      url: String(r[7]),
      size: Number(r[8]) || 0,
      mime: String(r[9]),
      memo: String(r[10]),
    }))
    .reverse();
}

/** 첨부 삭제: 올린 사람 또는 총괄·관리자. 드라이브 파일은 휴지통으로 (30일 안에 복구 가능) */
function apiDeleteFile(id) {
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  requireOpen_(ctx, me);
  requireMenu_(me, 'files');
  const sh = ctx.ss.getSheetByName(FILES.SHEET);
  const rows = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 3).getValues();
  const idx = rows.findIndex(r => String(r[0]) === String(id));
  if (idx < 0) throw new Error('파일을 찾을 수 없습니다.');
  if (String(rows[idx][2]) !== me.name && !me.isLeader && !me.isAdmin) throw new Error('본인이 올린 파일만 삭제할 수 있습니다.');
  sh.getRange(idx + 2, FCOL.DELETED).setValue('Y');
  try { DriveApp.getFileById(String(id)).setTrashed(true); } catch (e) { /* 이미 지워졌거나 권한 없음: 목록에서만 뺀다 */ }
  return refreshPart_('files');
}

/** 화면에서 넘어온 첨부 목록을 검증해 시트에 저장할 JSON 문자열로 만든다 */
function filesToCell_(files) {
  const list = (files || [])
    .filter(f => f && f.id && f.name)
    .slice(0, 20)
    .map(f => ({ id: String(f.id), name: String(f.name), url: String(f.url || ''), size: Number(f.size) || 0, mime: String(f.mime || '') }));
  return list.length ? JSON.stringify(list) : '';
}

function filesFromCell_(v) {
  if (!v) return [];
  try {
    const list = JSON.parse(String(v));
    return Array.isArray(list) ? list : [];
  } catch (e) {
    return [];
  }
}

// ===================================================================
// Admin.gs
// ===================================================================

/**
 * 관리 메뉴 (관리자 전용): 담당자 관리, 권한 한 번에 적용, 메뉴 권한, 설정
 *
 * 관리자 = 스프레드시트 소유자 + [담당자] 시트에서 관리자(Y)인 사람
 *
 * 권한 적용이 하는 일
 *  1. 스프레드시트를 담당자에게 편집자로 공유
 *  2. 첨부 폴더를 편집자로 공유
 *  3. 시트 보호 (설정·담당자는 관리자만, 기준은 총괄·관리자만)
 */

const MENUS = [
  { key: 'dash', label: '대시보드' },
  { key: 'review', label: '서류 검토' },
  { key: 'notice', label: '공지사항' },
  { key: 'rules', label: '연말정산 기준' },
  { key: 'files', label: '첨부파일' },
];
const ROLES = ['응대담당', '2차검토', '총괄'];
const LEADER_ROLE = '총괄';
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

/** { 응대담당: {dash:true, ...}, ... } */
function getMenuAccess_() {
  return cached_('menus', () => {
    const access = {};
    ROLES.forEach(r => { access[r] = {}; MENUS.forEach(m => { access[r][m.key] = true; }); });
    const sh = book_().getSheetByName(MENU_SHEET);
    if (!sh) return access;
    const v = sh.getDataRange().getValues();
    if (v.length < 2) return access;
    const header = v[0].map(String);
    v.slice(1).forEach(row => {
      const key = String(row[1]);
      ROLES.forEach(r => {
        const c = header.indexOf(r);
        if (c >= 0 && key) access[r][key] = String(row[c]).toUpperCase() !== 'N';
      });
    });
    return access;
  });
}

/** 접속자가 볼 수 있는 메뉴 키 목록 */
function allowedMenus_(me) {
  if (me.isAdmin) return MENUS.map(m => m.key).concat('admin');
  if (!me.role) return [];
  const access = getMenuAccess_()[me.role] || {};
  return MENUS.map(m => m.key).filter(k => access[k] !== false);
}

function requireMenu_(me, key) {
  if (allowedMenus_(me).indexOf(key) < 0) {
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
  const ctx = getContext();
  requireAdmin_(ctx);
  return adminData_(ctx, !force);
}

function adminData_(ctx, useCache) {
  const cfg = ctx.cfg;
  return {
    members: ctx.members.map(m => ({ order: m.order, name: m.name, email: m.email, role: m.role, admin: m.admin, scope: m.scope })),
    // 열람 범위 화면용: 담당자 칸에 적힌 이름별 대상자 수 (이름만, 개인정보 없음)
    owners: ownerCounts_(ctx),
    menus: MENUS,
    roles: ROLES,
    menuAccess: getMenuAccess_(),
    settings: {
      team: String(cfg[CFG.TEAM] || ''),
      year: ctx.baseYear,
      years: ctx.years,
      closed: ctx.closed,
      folderId: String(cfg[CFG.DRIVE_FOLDER] || ''),
    },
    webAppUrl: ScriptApp.getService().getUrl() || '',
    status: useCache ? cached_('access', () => accessStatus_(ctx), 300) : freshStatus_(ctx),
  };
}

function ownerCounts_(ctx) {
  const counts = {};
  cached_(CK.people, () => readPeople_(ctx.ss)).forEach(p => { const k = p.owner || SCOPE_UNASSIGNED; counts[k] = (counts[k] || 0) + 1; });
  return counts;
}


function freshStatus_(ctx) {
  const status = accessStatus_(ctx);
  putCache_('access', status, 300);
  return status;
}

/**
 * 담당자별 접근 상태
 * sheet/folder: 'editor' | 'viewer' | 'none' | 'owner' ('n/a' = 폴더 설정 필요)
 */
function accessStatus_(ctx) {
  const lower = list => list.map(u => u.getEmail().toLowerCase());
  const res = { sheet: { ok: true, name: ctx.ss.getName() }, folder: { ok: false } };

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
    res.folder = { ok: false, error: '첨부 폴더가 비어 있습니다.' };
  }

  const level = (email, owner, editors, viewers) =>
    email === owner ? 'owner' : editors.indexOf(email) >= 0 ? 'editor' : viewers.indexOf(email) >= 0 ? 'viewer' : 'none';

  const people = {};
  ctx.members.filter(m => m.email).forEach(m => {
    const e = m.email.toLowerCase();
    people[m.name] = {
      sheet: level(e, fileOwner, fileEditors, fileViewers),
      folder: res.folder.ok ? level(e, folderOwner, folderEditors, folderViewers) : 'n/a',
    };
  });
  return { resources: res, people: people };
}

/* ---------- 저장 ---------- */

/** 담당자 목록 전체 저장. list: [{order, name, email, role, admin, scope}] */
function apiSaveMembers(list) {
  const ctx = getContext();
  requireAdmin_(ctx);

  const rows = (list || []).map((m, i) => ({
    order: Number(m.order) || i + 1,
    name: String(m.name || '').trim(),
    email: String(m.email || '').trim().toLowerCase(),
    role: ROLES.indexOf(m.role) >= 0 ? m.role : ROLES[0],
    admin: !!m.admin,
    scope: normScope_(m.scope),
  })).filter(m => m.name);

  const names = {};
  rows.forEach(m => {
    if (names[m.name]) throw new Error(`이름이 겹칩니다: ${m.name}. 동명이인은 "김민지A"처럼 구분해 주세요. ([대상자] 시트의 담당자 칸도 같은 이름으로 적어야 합니다)`);
    names[m.name] = true;
    if (m.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m.email)) throw new Error(`이메일 형식을 확인해 주세요: ${m.name} (${m.email})`);
  });

  const sh = ctx.ss.getSheetByName(SHEET.MEMBERS);
  ensureHeader_(sh, 6, '열람범위');
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 6).clearContent();
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 6).setValues(rows.map(m => [m.order, m.name, m.email, m.role, m.admin ? 'Y' : 'N', m.scope]));
  }
  clearCaches_();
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
  dropCache_('menus');
  return { menuAccess: getMenuAccess_() };
}

function apiSaveSettings(s) {
  const ctx = getContext();
  requireAdmin_(ctx);
  const year = String(s.year || '').trim();
  if (!/^\d{4}$/.test(year)) throw new Error('기본 연도는 2026처럼 네 자리로 입력해 주세요.');
  if (year !== ctx.baseYear) {
    if (ctx.years.indexOf(year) < 0) throw new Error(`${year}년 시트가 아직 없습니다. 「새 연도 시작」으로 만들어 주세요.`);
    // 예전 이름의 시트가 남아 있으면 지금 기본 연도 이름으로 먼저 고정한다
    migrateLegacySheets_(ctx.ss, ctx.baseYear);
  }
  setConfigValue(CFG.TEAM, String(s.team || '').trim());
  setConfigValue(CFG.YEAR, Number(year));
  setConfigValue(CFG.DRIVE_FOLDER, String(s.folderId || '').trim().replace(/^.*\/folders\//, '').replace(/[?#].*$/, ''));
  clearCaches_();
  return adminData_(getContext(), false);
}

/* ---------- 연도 마감 ---------- */

/**
 * 마감(close=true) / 마감 풀기(false). 마감된 연도는 총괄·관리자 말고는 조회만 할 수 있고,
 * 그 연도의 대상자·응대기록·일정 시트도 총괄·관리자만 고칠 수 있게 잠근다.
 */
function apiCloseYear(year, close) {
  const ctx = getContext();
  requireAdmin_(ctx);
  year = String(year || '').trim();
  if (ctx.years.indexOf(year) < 0) throw new Error(`${year}년 자료가 없습니다.`);
  const list = ctx.closed.filter(y => y !== year);
  if (close) list.push(year);
  list.sort();
  setConfigValue(CFG.CLOSED, list.join(','));
  dropCache_(CK.ctx);
  const fresh = getContext();
  let warn = '';
  try { applyProtections_(fresh); } catch (e) { warn = '시트 잠금은 걸지 못했습니다. 「권한 한 번에 적용」을 눌러 다시 걸어 주세요.'; }
  return { data: adminData_(fresh, false), warn: warn };
}

/* ---------- 새 연도 시작 ---------- */

/**
 * opts: { year, carry: 이전 연도 대상자의 기본 정보·담당 가져오기, copyRules: 기준 복사, makeBase: 기본 연도로 지정 }
 * 대상자_YYYY·응대기록_YYYY·일정_YYYY 시트를 만든다. 이전 연도 시트는 그대로 남아 연도 선택으로 볼 수 있다.
 */
function apiStartYear(opts) {
  const ctx = getContext();
  const me = requireAdmin_(ctx);
  const year = String(opts && opts.year || '').trim();
  if (!/^\d{4}$/.test(year)) throw new Error('연도는 2027처럼 네 자리로 입력해 주세요.');
  if (ctx.years.indexOf(year) >= 0 && ctx.ss.getSheetByName(`${SHEET.PEOPLE}_${year}`)) throw new Error(`${year}년은 이미 있습니다.`);
  const from = String(opts.from || ctx.baseYear);

  const lock = docLock_();
  if (!lock.tryLock(30000)) throw new Error(LOCK_BUSY_MSG);
  let carried = 0, copied = 0;
  try {
    migrateLegacySheets_(ctx.ss, ctx.baseYear);
    setupPeopleSheets_(ctx.ss, year);
    setupEventSheet_(ctx.ss, year);

    // 이전 연도 명단: 기본 정보와 담당 배정만 가져오고, 진행 체크·특이사항은 비운다
    if (opts.carry) {
      const src = ctx.ss.getSheetByName(`${SHEET.PEOPLE}_${from}`);
      const dst = ctx.ss.getSheetByName(`${SHEET.PEOPLE}_${year}`);
      if (src && src.getLastRow() >= 2) {
        const smap = colMap_(src), dmap = colMap_(dst);
        const keep = COLS.filter(c => c.who === 'info' || c.who === 'lead' || c.who === 'assign');
        const rows = src.getRange(2, 1, src.getLastRow() - 1, src.getLastColumn()).getValues()
          .filter(r => keep.some(c => smap[c.k] && String(r[smap[c.k] - 1]).trim()))
          .map(r => {
            const out = new Array(dst.getLastColumn()).fill('');
            keep.forEach(c => { if (smap[c.k] && dmap[c.k]) out[dmap[c.k] - 1] = c.t === 'bool' ? (boolOf_(c, r[smap[c.k] - 1]) ? 'O' : '') : r[smap[c.k] - 1]; });
            return out;
          });
        if (rows.length) dst.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
        carried = rows.length;
      }
    }

    // 기준 복사: 이전 연도 기준을 새 연도로 한 벌 더 만든다 (개정 이력은 새로 시작)
    if (opts.copyRules) {
      const sh = ctx.ss.getSheetByName(RULES.SHEET);
      const hsh = ctx.ss.getSheetByName(RULES.HISTORY);
      if (sh && sh.getLastRow() >= 2) {
        const all = sh.getRange(2, 1, sh.getLastRow() - 1, RCOL.FILES).getValues();
        let next = Math.max.apply(null, all.map(r => Number(r[0]) || 0)) + 1;
        const now = new Date();
        const rows = all.filter(r => String(r[0]) && String(r[RCOL.DELETED - 1]).toUpperCase() !== 'Y' && cellText_(r[RCOL.YEAR - 1]) === from)
          .map(r => { const x = r.slice(); x[0] = next++; x[RCOL.YEAR - 1] = year; x[RCOL.UPDATED - 1] = now; x[RCOL.EDITOR - 1] = me.name || me.email; return x; });
        if (rows.length) {
          appendRows_(sh, rows);
          appendRows_(hsh, rows.map(x => [String(x[0]), now, me.name || me.email, `${from}년 기준에서 복사`]));
        }
        copied = rows.length;
      }
    }

    // 지난 연도(예: 진행 중 2026년에 2025년 추가)는 기본 연도로 바꾸지 않는다
    if (opts.makeBase !== false && Number(year) > Number(ctx.baseYear)) setConfigValue(CFG.YEAR, Number(year));
    try { applyProtections_(getContext()); } catch (e) { /* 보호는 권한 한 번에 적용에서 다시 걸 수 있다 */ }
  } finally {
    lock.releaseLock();
  }
  clearCaches_();
  // 시작한 관리자는 바로 새 연도를 보게 한다
  setUserProp_('VIEW_YEAR', year);
  VIEW_MEMO_ = null;
  return { carried: carried, copied: copied, data: adminData_(getContext(), true) };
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
    warn('첨부 폴더가 비어 있어 폴더 공유를 건너뛰었습니다. (관리 > 설정)');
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

  // 3. 시트 보호
  try {
    applyProtections_(ctx);
    ok('시트 보호를 적용했습니다. (설정·담당자: 관리자만 / 기준: 총괄·관리자만)');
  } catch (err) {
    warn(`시트 보호 적용 실패 (${err.message})`);
  }

  clearCaches_();
  if (!log.some(l => l.ok && /권한을 줬습니다/.test(l.text))) ok('새로 줄 공유 권한은 없었습니다. 모두 이미 공유되어 있습니다.');
  return { log: log, data: adminData_(getContext(), false) };
}

/** 담당자를 뺄 때 시트·폴더 접근 해제 (소유자와 본인은 건드리지 않는다) */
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
  return { log: log, data: adminData_(getContext(), false) };
}

// ===================================================================
// WebApp.gs
// ===================================================================

/**
 * 웹앱
 *
 * 배포: Apps Script 편집기 > 배포 > 새 배포 > 웹 앱
 *   - 다음 사용자 인증 정보로 실행: "웹 앱에 액세스하는 사용자"
 *   - 액세스 권한: 조직 내 모든 사용자 또는 "Google 계정이 있는 모든 사용자"
 * 접속한 사람의 이메일로 [담당자] 시트에서 이름/역할을 찾고, 시트 보호 권한도 그대로 적용된다.
 */

function doGet() {
  // 첫 화면 데이터를 페이지에 같이 넣어 보낸다: 페이지가 뜬 뒤 서버에 한 번 더 묻는 왕복(보통 1초 안팎)이 없어진다
  let boot, team = '연말정산 검토';
  try {
    boot = apiBootstrap();
    team = boot.team || team;
  } catch (e) {
    // 못 만들면 그 이유를 넣어 보내 화면에 바로 보여 준다 (같은 오류로 한 번 더 묻지 않는다)
    boot = { bootError: e && e.message ? e.message : String(e) };
  }
  // 템플릿(createTemplateFromFile)은 큰 파일을 매번 컴파일해 느리므로, 파일 내용에서 자리표시만 바꿔 끼운다.
  // <script type="application/json"> 안에 넣으므로 '<'는 \u003c로 바꿔 태그가 끊기지 않게 한다
  // '/'도 \u002f로 쓴다 (같은 뜻): 배포된 웹앱은 스크립트 안 '//'·'/*'를 주석처럼 지우는 경우가 있어, 주소(https://)가 든 첫 화면 데이터가 잘리지 않게
  const json = JSON.stringify(boot).replace(/</g, '\\u003c').replace(/\//g, '\\u002f');
  const html = HtmlService.createHtmlOutputFromFile('App').getContent().replace('<?!= boot ?>', () => json);
  return HtmlService.createHtmlOutput(html)
    .setTitle(team)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    // 휴대폰 홈 화면에 추가했을 때 앱처럼 보이게
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes');
}

/* ---------- 캐시 ----------
 * 시트 전체를 매번 읽지 않도록 6시간 캐시한다 (담당자 전체가 공유). 시트를 직접 고치면 onEdit가 그 부분을 지운다.
 *  - 한 번의 실행 안에서는 여러 키를 한꺼번에 읽어 두고(warmCache_) 같은 값을 다시 묻지 않는다.
 *  - 저장할 때마다 그 부분의 "버전"을 바꾼다. 시트를 읽어 캐시를 만드는 사이 저장이 있었으면 그 캐시는 버린다.
 *  - 캐시 한 칸은 100KB까지라 바이트 기준으로 나눠 저장한다 (한글은 3바이트).
 *  - 대상자·응대기록처럼 큰 목록은 저장할 때 목록을 다시 쓰지 않고 "변경분"만 따로 적는다.
 *    목록 머리(CHUNKS:n|변경분id)와 변경분 id가 맞을 때만 합쳐 쓰고, 어긋나면 시트에서 새로 읽는다.
 */

// 시트에 붙은 프로젝트는 시트를 직접 고치면 onEdit가 그 부분 캐시를 지우므로 6시간(최대) 둔다.
// 따로 만든 프로젝트는 onEdit가 없어 5분만 둔다 (시트를 직접 고친 내용이 그만큼 늦게 보일 수 있다).
let BOUND_ = null;
const cacheTtl_ = () => ((BOUND_ === null ? (BOUND_ = !!SpreadsheetApp.getActive()) : BOUND_) ? 21600 : 300);
const CHUNK_BYTES = 95000;
const MAX_CHUNKS = 100;
// 연도별 데이터는 보고 있는 연도를 붙여 따로 캐시한다 (people:2026, people:2027 …)
const CK = {
  get people() { return 'people:' + viewYear_(); },
  get logs() { return 'logs:' + viewYear_(); },
  get notices() { return 'notices:' + viewYear_(); },
  get rules() { return 'rules:' + viewYear_(); },
  get files() { return 'files:' + viewYear_(); },
  get events() { return 'events:' + viewYear_(); },
  owner: 'owner',
  ctx: 'ctx',
};

/* 대상자 목록 압축: { k: [열 키…], r: [[행, 최종수정, 수정자, 값…]] } — 빈 칸·체크 안 됨은 0, 체크는 1 */
function encodePeople_(list) {
  return {
    k: COLS.map(c => c.k),
    r: list.map(p => {
      const r = [p.row || 0, p.updated || 0, p.editor || 0];
      COLS.forEach(c => { const v = p[c.k]; r.push(c.t === 'bool' ? (v ? 1 : 0) : (v === '' || v == null ? 0 : v)); });
      while (r.length > 1 && r[r.length - 1] === 0) r.pop();
      return r;
    }),
  };
}

function decodePeople_(obj) {
  if (!obj || !obj.k || obj.k.join(',') !== COLS.map(c => c.k).join(',')) return null; // 열 구성이 바뀌었으면 새로 읽는다
  return obj.r.map(r => {
    const p = { row: r[0] || 0, updated: r[1] ? String(r[1]) : '', editor: r[2] ? String(r[2]) : '' };
    COLS.forEach((c, i) => { const v = r[i + 3]; p[c.k] = c.t === 'bool' ? v === 1 : (v === 0 || v == null ? '' : String(v)); });
    p.id = p.empNo || 'r' + p.row;
    return p;
  });
}

const kind_ = key => String(key).split(':')[0];
const CODECS_ = { people: { enc: encodePeople_, dec: decodePeople_ } };
// 변경분 합치기: 대상자는 { set: {id: 사람|null} }, 응대기록은 { add: [새 기록…] }
const DELTAS_ = {
  people: (list, d) => {
    const at = {};
    list.forEach((p, i) => { at[p.id] = i; });
    Object.keys(d.set || {}).forEach(id => {
      const p = d.set[id];
      if (at[id] != null) list[at[id]] = p; else if (p) list.push(p);
    });
    return list.filter(Boolean);
  },
  logs: (list, d) => {
    // 목록을 다시 읽은 직후 붙는 변경분이 이미 목록에 있는 기록이면 빼고 붙인다 (겹쳐 보이지 않게)
    const key = l => `${l.row}|${l.date}|${l.author}|${l.body}`;
    const have = new Set(list.map(key));
    return (d.add || []).filter(l => !have.has(key(l))).concat(list);
  },
};
const HEAD_RE = /^CHUNKS:(\d+)(?:\|(.+))?$/;

/** 문자열을 UTF-8 바이트 기준으로 자른다 */
function splitBytes_(s, max) {
  const parts = [];
  let start = 0, bytes = 0;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    const b = c < 0x80 ? 1 : c < 0x800 ? 2 : c >= 0xD800 && c <= 0xDBFF ? 4 : c >= 0xDC00 && c <= 0xDFFF ? 0 : 3;
    if (bytes + b > max) { parts.push(s.slice(start, i)); start = i; bytes = 0; }
    bytes += b;
  }
  parts.push(s.slice(start));
  return parts;
}

// 이번 실행에서 읽은 캐시: RAW_ = 캐시에 든 문자열(없으면 null), VAL_ = 풀어 쓴 값
const RAW_ = {};
const VAL_ = {};

function fetchRaw_(keys) {
  let got = {};
  try { got = cache_().getAll(keys); } catch (e) { /* 캐시 오류는 없는 것으로 본다 */ }
  keys.forEach(k => { RAW_[k] = got[k] == null ? null : got[k]; });
}

/** 여러 키를 한꺼번에 읽어 둔다 (머리 → 조각·변경분, 많아야 두 번) */
function warmCache_(keys) {
  const first = keys.filter(k => !(k in RAW_));
  if (first.length) fetchRaw_(first);
  const more = [];
  keys.forEach(k => {
    const m = HEAD_RE.exec(RAW_[k] || '');
    if (!m) return;
    for (let i = 0; i < Number(m[1]); i++) more.push(`${k}#${i}`);
    if (m[2]) more.push('d:' + k);
  });
  const second = more.filter(k => !(k in RAW_));
  if (second.length) fetchRaw_(second);
}

/** 캐시에 있으면 값, 없으면 null (새로 만들지 않는다) */
function peekCache_(key) {
  if (key in VAL_) return VAL_[key];
  warmCache_([key]);
  let value = null;
  try {
    const hit = RAW_[key];
    const m = HEAD_RE.exec(hit || '');
    if (m) {
      const parts = [];
      for (let i = 0; i < Number(m[1]); i++) parts.push(RAW_[`${key}#${i}`]);
      if (parts.every(x => x != null)) value = JSON.parse(parts.join(''));
    } else if (hit) {
      value = JSON.parse(hit);
    }
    const cd = CODECS_[kind_(key)];
    if (value !== null && cd) value = cd.dec(value);
    if (value !== null && m && m[2]) {
      const d = RAW_['d:' + key] ? JSON.parse(RAW_['d:' + key]) : null;
      value = d && d.id === m[2] ? DELTAS_[kind_(key)](value, d) : null; // 변경분이 사라졌으면 새로 읽는다
    }
  } catch (e) { value = null; }
  VAL_[key] = value;
  return value;
}

function forget_(key) {
  delete VAL_[key];
  Object.keys(RAW_).forEach(k => { if (k === key || k === 'd:' + key || k.indexOf(key + '#') === 0) delete RAW_[k]; });
}

/** 저장(쓰기) 버전: 쓸 때마다 새 값. fresh면 캐시에서 다시 읽는다 (캐시를 만드는 사이 바뀌었는지 확인용) */
function verOf_(key, fresh) {
  const k = 'v:' + key;
  if (fresh || !(k in RAW_)) fetchRaw_([k]);
  return RAW_[k] || '';
}
function bumpVer_(key) {
  const v = Utilities.getUuid();
  try { cache_().put('v:' + key, v, 21600); RAW_['v:' + key] = v; } catch (e) { /* 캐시 없음 */ }
}

function cached_(key, build, ttl) {
  const hit = peekCache_(key);
  if (hit !== null) return hit;
  const v0 = verOf_(key);
  const value = build();
  putCache_(key, value, ttl);
  // 읽는 동안 누가 저장했으면 방금 넣은 (저장 전) 캐시는 버린다
  if (verOf_(key, true) !== v0) removeCache_(key);
  return value;
}

function putCache_(key, value, ttl) {
  forget_(key);
  try {
    const cd = CODECS_[kind_(key)];
    const s = JSON.stringify(cd ? cd.enc(value) : value);
    const parts = splitBytes_(s, CHUNK_BYTES);
    // 변경분을 붙일 수 있는 목록은 한 조각이어도 머리를 따로 둔다
    if (parts.length === 1 && !DELTAS_[kind_(key)]) {
      cache_().put(key, s, ttl || cacheTtl_());
    } else {
      if (parts.length > MAX_CHUNKS) return false; // 너무 크면 캐시하지 않는다
      const map = {};
      parts.forEach((x, i) => { map[`${key}#${i}`] = x; });
      map[key] = 'CHUNKS:' + parts.length;
      cache_().putAll(map, ttl || cacheTtl_());
    }
    VAL_[key] = value;
    return true;
  } catch (e) { return false; /* 캐시할 수 없으면 건너뛴다 */ }
}

/**
 * 저장한 뒤 캐시를 그 자리에서 고친다 (없으면 다음 조회 때 시트에서 새로 읽으므로 그냥 둔다).
 * 같은 캐시를 동시에 고치면 한쪽이 사라질 수 있으므로 문서 잠금 안에서 부른다.
 */
function patchCache_(key, fn) {
  bumpVer_(key);
  const list = peekCache_(key);
  if (list === null) return;
  fn(list);
  if (!putCache_(key, list)) removeCache_(key);
}

/**
 * 큰 목록(대상자·응대기록)은 다시 쓰지 않고 변경분만 적는다. 문서 잠금 안에서 부른다.
 *  add(d): 변경분 객체를 고친다 (목록 캐시가 없으면 부르지 않는다). null이면 목록을 버린다 (일괄 변경 등: 나중에 시트에서 새로 읽는다)
 *  ids: 자동 새로고침이 전체 목록 대신 받을 것 (변경 사슬): 대상자는 바뀐 id, 응대기록은 새 기록
 *  extra: 같이 쓸 다른 캐시 { 키: 값 }
 * 캐시는 한 번 읽고(머리·변경분·버전·사슬, 잠금 안에서 이미 읽었으면 다시 읽지 않음) 한 번에 쓴다.
 * 시트에 쓴 내용을 먼저 내보낸 뒤 버전을 바꾼다: 새 버전을 본 다른 실행이 저장 전 시트를 캐시하지 않게.
 */
function commitDelta_(key, add, ids, extra) {
  const vk = 'v:' + key, dk = 'd:' + key, ck = 'c:' + key;
  const need = [key, dk, vk, ck].filter(k => !(k in RAW_));
  if (need.length) fetchRaw_(need);
  SpreadsheetApp.flush();
  const ver = Utilities.getUuid();
  const map = Object.assign({}, extra);
  map[vk] = ver;
  if (ids) {
    // 변경 사슬: [이전 버전, 새 버전, 바뀐 id…] 최근 50개. 사슬을 거치지 않은 변경(업로드·시트 직접 수정 등)이 있으면 이어지지 않아 전체를 보낸다
    let chain = [];
    try { chain = JSON.parse(RAW_[ck] || '[]'); } catch (e) { chain = []; }
    chain.push([RAW_[vk] || '', ver, ids]);
    let keep = 50, json = JSON.stringify(chain.slice(-keep));
    while (json.length > 30000 && keep > 1) json = JSON.stringify(chain.slice(-(keep = Math.ceil(keep / 2)))); // 캐시 한 칸(100KB)을 넘지 않게
    map[ck] = json;
  }
  const m = HEAD_RE.exec(RAW_[key] || '');
  let drop = false;
  if (m) {
    let d = {};
    if (m[2]) { try { d = JSON.parse(RAW_[dk]); } catch (e) { d = null; } }
    if (!add || (m[2] && (!d || d.id !== m[2]))) drop = true; // 목록을 버린다 (변경분이 사라졌거나 일괄 변경)
    else {
      add(d);
      d.id = Utilities.getUuid();
      map[dk] = JSON.stringify(d);
      map[key] = `CHUNKS:${m[1]}|${d.id}`;
    }
  }
  try { cache_().putAll(map, cacheTtl_()); } catch (e) { drop = true; }
  if (drop) removeCache_(key);
  forget_(key);
  Object.keys(map).forEach(k => { if (k !== key && k !== dk) RAW_[k] = map[k]; });
}

/** 변경 사슬을 따라 화면의 버전(from)에서 지금 버전(to)까지 이어지면 그 사이 실린 것들(차례대로), 끊기면 null */
function chainSince_(key, from, to) {
  if (!from) return null;
  let chain;
  try { chain = JSON.parse(RAW_['c:' + key] || '[]'); } catch (e) { return null; }
  const out = [];
  for (let v = from, n = 0; v !== to; n++) {
    const step = n < chain.length && chain.find(e => e[0] === v);
    if (!step) return null;
    out.push.apply(out, step[2]);
    v = step[1];
  }
  return out;
}

function removeCache_(key) {
  forget_(key);
  try { cache_().remove(key); } catch (e) { /* 캐시 없음 */ }
}

function dropCache_(key) {
  bumpVer_(key);
  removeCache_(key);
}

function clearCaches_() {
  try {
    const keys = [CK.ctx, 'menus', 'access'];
    const years = yearsWith_(findYears_(), baseYear_());
    years.forEach(y => ['people', 'logs', 'notices', 'rules', 'files', 'events', 'prev'].forEach(k => keys.push(`${k}:${y}`)));
    cache_().removeAll(keys);
  } catch (e) { /* 캐시 없음 */ }
  // 이번 실행에서 읽어 둔 값도 비운다 (설정·연도를 바꾼 뒤 같은 실행에서 다시 읽을 때)
  Object.keys(VAL_).forEach(k => delete VAL_[k]);
  Object.keys(RAW_).forEach(k => delete RAW_[k]);
  VIEW_MEMO_ = null;
}

const READERS = { people: readPeople_, logs: readLogs_, notices: readNotices_, rules: readRules_, files: readFiles_, events: readEvents_ };

/**
 * 목록이 크게 바뀐 저장(일괄 지정·삭제·업로드 등)에서 잠금 안에서 부른다: 시트 쓰기를 내보내고 버전을 바꾸고 목록 캐시를 버린다.
 * ids(바뀐 대상자, 2천 명까지)를 주면 변경 사슬에 남겨 다른 사람 화면은 그 사람들만 받는다. 목록은 잠금을 푼 뒤 refreshPart_(part, true)로 다시 만든다.
 */
function markChanged_(part, ids) {
  commitDelta_(CK[part], null, ids && ids.length && ids.length <= 2000 ? ids : null);
}

/** 저장 후 바뀐 부분만 새로 읽어 캐시에 넣고 화면에 돌려준다 (bumped: markChanged_로 버전을 이미 바꿈) */
function refreshPart_(part, bumped) {
  const key = CK[part];
  if (!bumped) bumpVer_(key);
  const v0 = verOf_(key);
  const value = READERS[part](book_());
  putCache_(key, value);
  if (verOf_(key, true) !== v0) removeCache_(key); // 읽는 사이 다른 저장이 있었으면 캐시는 버린다
  const out = {};
  out[part] = forMe_(part, value, currentMember_(getContext().members));
  return out;
}

/**
 * (선택) 캐시 미리 채우기. Apps Script 편집기 왼쪽 「트리거」(시계 모양) → 「트리거 추가」 →
 * 실행할 함수 warmCaches · 이벤트 소스 「시간 기반」 · 「시간 단위 타이머」 · 「1시간마다」로 저장하면,
 * 업무 시간(7~21시)에는 캐시가 늘 차 있어 아침 첫 접속이나 캐시 만료(6시간) 때도 첫 사람이 시트를 다 읽느라 기다리지 않는다.
 */
function warmCaches(now) {
  const h = Number(fmt(new Date(), 'HH'));
  if (now !== true && (h < 7 || h > 21)) return; // 트리거는 이벤트 객체를 넘긴다. 시험·수동 실행은 warmCaches(true)
  [CK.ctx, CK.owner, 'menus'].forEach(k => removeCache_(k));
  const ctx = getContext();
  ownerEmail_();
  getMenuAccess_();
  VIEW_MEMO_ = { email: myEmail_(), year: ctx.baseYear }; // 기본 연도 기준 (트리거를 만든 사람이 보던 연도와 상관없이)
  Object.keys(READERS).forEach(part => {
    const key = CK[part];
    const v0 = verOf_(key, true);
    const value = READERS[part](ctx.ss);
    putCache_(key, value);
    if (verOf_(key, true) !== v0) removeCache_(key); // 읽는 사이 저장이 있었으면 버린다 (다음 조회 때 새로 읽음)
  });
}

/**
 * 접속자에게 보낼 만큼만 거른다 (캐시는 전체를 두고, 보낼 때마다 거른다)
 *  - 대상자·응대기록·대상자 증빙: 열람범위 안의 대상자만
 *  - 첨부: 메뉴 권한이 있는 구분만
 */
function forMe_(part, value, me) {
  if (part === 'people') return encodePeople_(value.filter(p => canSee_(me, p)));
  if (part === 'logs' || part === 'files') {
    const list = part === 'files' ? visibleFiles_(value, me) : value;
    const seen = visibleEmpNos_(me);
    if (!seen) return list;
    if (part === 'logs') return list.filter(l => seen.has(String(l.empNo)));
    return list.filter(f => f.area !== 'person' || seen.has(String(f.ref)));
  }
  // 공지 확인 현황은 이름·일시만 보낸다 (이메일은 서버에서만 쓴다)
  if (part === 'notices') return value.map(n => Object.assign({}, n, { readers: (n.readers || []).map(r => ({ name: r.name, date: r.date })) }));
  return value;
}


/** 열람범위로 볼 수 있는 대상자인가 */
function canSee_(me, p) {
  if (me.isLeader || me.isAdmin || me.scope === SCOPE_ALL) return true;
  if (!me.name) return false;
  if (p.owner === me.name || p.owner2 === me.name) return true;
  const list = me.scope.split(',');
  // 담당자가 정해지지 않은 대상자는 누구나 본다 (맡을 사람을 찾을 수 있게)
  return !p.owner || list.indexOf(p.owner) >= 0;
}

/** 범위가 제한된 사람이 볼 수 있는 사원번호(또는 행 id) 모음. 전체면 null */
const seesAll_ = me => !!(me.isLeader || me.isAdmin || me.scope === SCOPE_ALL);
function visibleEmpNos_(me) {
  if (seesAll_(me)) return null;
  const people = cached_(CK.people, () => readPeople_(book_()));
  return new Set(people.filter(p => canSee_(me, p)).map(p => p.empNo || p.id));
}

/** 메뉴 권한이 없는 구분의 첨부는 보내지 않는다 (예: 서류 검토 권한이 없으면 대상자 증빙 제외) */
function visibleFiles_(files, me) {
  const menus = me.menus;
  return files.filter(f => menus.indexOf(FILES.MENU[f.area] || 'files') >= 0);
}

/* ---------- 조회 ---------- */

/* ---------- 자동 새로고침 ----------
 * 화면은 1~2분마다 apiPoll(내가 가진 버전)을 부른다. 그 사이 누가 저장해 버전이 바뀐 부분만 다시 보낸다.
 * 바뀐 게 없으면 캐시에서 버전 몇 개만 읽고 끝나므로 가볍다.
 */
const POLL_PARTS_ = ['people', 'logs', 'notices', 'events', 'files'];

function partsFor_(me) {
  const can = k => me.menus.indexOf(k) >= 0;
  return {
    people: can('review') || can('dash'),
    logs: can('review'),
    notices: can('notice') || can('dash'),
    events: can('dash'),
    files: can('files') || can('review'),
  };
}

/** 버전은 자료를 읽기 전에 잰다 (읽는 사이 저장이 있으면 다음 번에 다시 받게) */
function stampOf_(year) {
  const keys = POLL_PARTS_.map(p => `v:${p}:${year}`);
  warmCache_(keys);
  const out = { year: year };
  POLL_PARTS_.forEach((p, i) => { out[p] = RAW_[keys[i]] || ''; });
  return out;
}

function apiPoll(stamp) {
  begin_(y => POLL_PARTS_.map(p => `v:${p}:${y}`));
  const ctx = getContext();
  const me = currentMember_(ctx.members);
  const want = partsFor_(me);
  const now = stampOf_(ctx.year);
  const out = { stamp: now, year: ctx.year };
  if (!stamp || stamp.year !== ctx.year) return out; // 다른 연도를 보고 있으면 화면이 알아서 다시 불러온다
  const parts = POLL_PARTS_.filter(part => want[part] && stamp[part] !== now[part]);
  if (!parts.length) return out;
  // 대상자·응대기록은 화면 버전에서 이어지는 변경 사슬이 있으면 바뀐 것만 보낸다 (목록 전체를 읽지도 보내지도 않는다)
  // 바뀐 부분의 목록 머리와 변경분·사슬을 한 번에 읽는다
  const P = CK.people, L = CK.logs, has = part => parts.indexOf(part) >= 0;
  const first = parts.map(part => CK[part]).concat(has('people') ? ['d:' + P, 'c:' + P] : [], has('logs') ? ['c:' + L] : []);
  fetchRaw_(first.filter(k => !(k in RAW_)));
  const rest = parts.filter(part => !(part === 'people' ? pollPeople_(out, stamp.people, now.people, me) : part === 'logs' ? pollLogs_(out, stamp.logs, now.logs, me) : false));
  // 나머지는 목록 전체 (응대기록·첨부는 열람 범위를 거르느라 범위가 정해진 사람은 대상자 목록도 쓴다)
  if (rest.length) warmCache_(rest.map(part => CK[part]).concat(rest.some(p => p === 'logs' || p === 'files') && !seesAll_(me) ? [P] : []));
  rest.forEach(part => { out[part] = forMe_(part, cached_(CK[part], () => READERS[part](ctx.ss)), me); });
  return out;
}

/** 자동 새로고침: 바뀐 대상자만 { up: 지금 값, rm: 지울 id }. 지금 값은 변경분에 있으면 목록을 읽지 않는다 */
function pollPeople_(out, from, to, me) {
  const ids = chainSince_(CK.people, from, to);
  if (!ids) return false;
  const uniq = ids.filter((id, i) => ids.indexOf(id) === i);
  const key = CK.people, m = HEAD_RE.exec(RAW_[key] || '');
  let d = null;
  try { d = m && m[2] ? JSON.parse(RAW_['d:' + key]) : null; } catch (e) { d = null; }
  const set = d && d.id === m[2] && d.set ? d.set : null;
  const list = set && uniq.every(id => id in set) ? uniq.map(id => set[id]).filter(Boolean)
    : cached_(key, () => readPeople_(book_())).filter(p => uniq.indexOf(p.id) >= 0);
  const up = list.filter(p => canSee_(me, p));
  out.peopleSet = { up: encodePeople_(up), rm: uniq.filter(id => !up.some(p => p.id === id)) };
  return true;
}

/** 자동 새로고침: 새 응대기록만 (변경 사슬에 기록이 실려 있다) */
function pollLogs_(out, from, to, me) {
  const added = chainSince_(CK.logs, from, to);
  if (!added) return false;
  out.logsAdd = forMe_('logs', added, me);
  return true;
}

/** 화면 전체 데이터. 권한 없는 메뉴의 데이터는 아예 보내지 않는다 */
function apiBootstrap() {
  begin_(y => ['people', 'logs', 'notices', 'rules', 'files', 'events'].map(p => `${p}:${y}`).concat(POLL_PARTS_.map(p => `v:${p}:${y}`)));
  const ctx = getContext();
  // 이 화면에 필요한 캐시와 버전을 한 번에 읽어 둔다
  warmCache_(['people', 'logs', 'notices', 'rules', 'files', 'events'].map(p => CK[p]).concat(POLL_PARTS_.map(p => `v:${p}:${ctx.year}`)));
  const ss = () => ctx.ss; // 캐시가 없을 때만 시트를 연다
  const me = currentMember_(ctx.members);
  const can = k => me.menus.indexOf(k) >= 0;
  const seesPeople = can('review') || can('dash');
  const stamp = stampOf_(ctx.year);
  return {
    stamp: stamp,
    team: String(ctx.cfg[CFG.TEAM] || '연말정산 검토'),
    year: ctx.year,
    baseYear: ctx.baseYear,
    years: ctx.years,
    closedYears: ctx.closed,
    closed: ctx.closed.indexOf(ctx.year) >= 0,
    eventKinds: EVENT_KINDS,
    events: can('dash') ? cached_(CK.events, () => readEvents_(ss())) : [],
    sheetUrl: me.isAdmin ? ctx.url : '', // 원본 시트 단추는 관리자에게만
    me: me,
    staff: ctx.members.map(m => ({ name: m.name, role: m.role })),
    cols: COLS.map(c => ({ k: c.k, l: c.l, t: c.t || '', g: c.g, who: c.who, re: c.re || '', loose: !!c.loose })),
    logKinds: LOG_KINDS,
    noticeCategories: NOTICE.CATEGORIES,
    noticeLeaderOnly: NOTICE.LEADER_ONLY,
    noticeTemplates: ctx.noticeTpl,
    ruleCategories: RULES.CATEGORIES,
    fileAreas: FILES.AREAS,
    people: seesPeople ? forMe_('people', cached_(CK.people, () => readPeople_(ss())), me) : [],
    logs: can('review') ? forMe_('logs', cached_(CK.logs, () => readLogs_(ss())), me) : [],
    notices: can('notice') || can('dash') ? forMe_('notices', cached_(CK.notices, () => readNotices_(ss())), me) : [],
    reads: getReads_(),
    rules: can('rules') ? cached_(CK.rules, () => readRules_(ss())) : [],
    files: can('files') || can('review') ? forMe_('files', cached_(CK.files, () => readFiles_(ss())), me) : [],
  };
}

/** 보는 연도 바꾸기 (사람마다 따로 저장). 바꾼 연도의 화면 데이터를 돌려준다 */
function apiSetYear(year) {
  const ctx = getContext();
  const y = String(year || '');
  if (ctx.years.indexOf(y) < 0) throw new Error(`${y}년 자료가 없습니다.`);
  setUserProp_('VIEW_YEAR', y);
  VIEW_MEMO_ = null;
  return apiBootstrap();
}

/** 접속자 → 담당자 정보 */
function currentMember_(members) {
  const email = myEmail_();
  const m = members.find(x => x.email && x.email.toLowerCase() === email);
  const owner = ownerEmail_();
  const isAdmin = (!!owner && owner === email) || !!(m && m.admin);
  const me = {
    email: email,
    name: m ? m.name : '',
    role: m ? m.role : '',
    isLeader: !!(m && m.role === LEADER_ROLE),
    isAdmin: isAdmin,
    // 총괄·관리자는 항상 전체
    scope: (m && m.role === LEADER_ROLE) || isAdmin ? SCOPE_ALL : (m ? m.scope : SCOPE_ALL),
  };
  me.menus = allowedMenus_(me);
  return me;
}
