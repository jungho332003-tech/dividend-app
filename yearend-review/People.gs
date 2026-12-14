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
