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
