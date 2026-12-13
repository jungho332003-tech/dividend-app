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

  const lists = readBudgetLists_(ss, legacyAccounts_());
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
