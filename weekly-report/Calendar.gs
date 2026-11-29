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
