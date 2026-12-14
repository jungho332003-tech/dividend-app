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
