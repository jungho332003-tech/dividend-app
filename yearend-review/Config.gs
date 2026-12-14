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

