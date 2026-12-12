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
