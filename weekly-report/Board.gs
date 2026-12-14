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
