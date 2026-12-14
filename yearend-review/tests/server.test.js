// 서버 시나리오 시험: python3 build.py 후 node tests/server.test.js
const { makeEnv, assert } = require('./gas_sim');
let pass = 0;
const ensureRows = (sh, n) => { if (sh.getMaxRows && sh.getMaxRows() < n) sh.insertRowsAfter(sh.getMaxRows(), n - sh.getMaxRows()); };
const ok = (name, fn) => { try { fn(); pass++; console.log('✓', name); } catch (e) { console.log('✗', name, '\n   ', e.message); process.exitCode = 1; } };
const throwsMsg = (fn, re) => { let err; try { fn(); } catch (e) { err = e; } assert(err, 'expected error'); assert(re.test(err.message), 'wrong error: ' + err.message); };


// 서버는 대상자 목록을 압축해서 보낸다 ({ k, r }). 화면(unpackPeople)처럼 풀어서 비교한다
function withDefaults(api) {
  ['apiBootstrap', 'apiImportPeople', 'apiAddPerson', 'apiDeletePerson', 'apiDeletePeople', 'apiSetYear', 'apiBulkUpdate', 'apiPoll'].forEach(name => {
    const fn = api[name];
    if (!fn) return;
    api[name] = (...args) => {
      const r = fn(...args);
      if (r && r.people && !Array.isArray(r.people)) r.people = api.decodePeople_(r.people);
      if (r && r.peopleSet) r.peopleSet.up = api.decodePeople_(r.peopleSet.up);
      return r;
    };
  });
  return api;
}

/* ---------- 1. 새 스프레드시트 ---------- */
{
  const { api, ss, state, books } = makeEnv();
  withDefaults(api);
  const as = email => { state.user = email; };
  let Y = '';
  ok('initialize creates sheets', () => {
    api.initialize();
    Y = String(ss.getSheetByName('설정').get(3, 2));
    ['설정', '담당자', '대상자_' + Y, '응대기록_' + Y, '일정_' + Y, '공지', '공지댓글', '기준', '기준개정이력', '첨부', '메뉴권한'].forEach(n => assert(ss.getSheetByName(n), n));
    assert(!ss.getSheetByName('대상자'));
    const hdr = ss.getSheetByName('대상자_' + Y).getRange('1:1').getValues()[0].filter(Boolean);
    assert.strictEqual(hdr.length, 31); assert(!hdr.includes('사원하위그룹명'));
    assert.strictEqual(hdr[0], 'No.'); assert.strictEqual(hdr[9], '퇴사여부'); assert.strictEqual(hdr[10], '종전근무지 여부'); assert.strictEqual(hdr[13], '시스템 등록'); assert.strictEqual(hdr[14], '1차검토'); assert.strictEqual(hdr[15], '2차검토'); assert(hdr.includes('2차검토')); assert.strictEqual(hdr[16], '수정 반영'); assert.strictEqual(hdr[28], '2차검토 완료'); assert.strictEqual(hdr[29], '최종수정');
    assert(!hdr.includes('서류 도착여부'));
    assert(!hdr.includes('수기서류 제출') && !hdr.includes('월세액') && hdr.includes('종전근무지 여부'));
    assert.strictEqual(ss.getSheetByName('기준').getLastRow(), 7);
  });
  ok('initialize twice is safe', () => { api.initialize(); assert.strictEqual(ss.getSheetByName('대상자_' + Y).getLastColumn(), 31); assert.strictEqual(ss.getSheetByName('기준').getLastRow(), 7); });

  // 담당자 등록 (소유자 owner@x.com = 관리자)
  const mem = ss.getSheetByName('담당자');
  ok('new member rows default to 전체 (blank)', () => { assert.strictEqual(mem.get(3, 6), ''); });
  mem.getRange(2, 1, 5, 6).clearContent();
  mem.getRange(2, 1, 4, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', '전체'], [3, '이수민', 'lee@x.com', '응대담당', 'N', ''], [4, '최유나', 'choi@x.com', '2차검토', 'N', '전체']]);
  ss.getSheetByName('설정').getRange('B4').setValue('FOLDER');

  ok('unregistered user has no menus', () => { as('stranger@x.com'); const b = api.apiBootstrap(); assert.strictEqual(b.me.menus.length, 0); assert.strictEqual(b.people.length, 0); });
  ok('첫 화면 데이터를 페이지에 넣어 보낸다 (왕복 1번 줄이기)', () => {
    as('kim@x.com');
    api.doGet();
    const raw = state.lastTemplate.boot;
    assert(typeof raw === 'string' && raw.indexOf('<') < 0, "'<'는 바꿔서 넣는다");
    const boot = JSON.parse(raw);
    assert.strictEqual(boot.me.name, '김도현'); assert(boot.stamp && boot.year);
    as('stranger@x.com'); api.doGet();
    assert.strictEqual(JSON.parse(state.lastTemplate.boot).me.menus.length, 0, '등록 안 된 사람도 페이지는 뜬다');
  });
  ok('owner is admin', () => { as('owner@x.com'); const b = api.apiBootstrap(); assert(b.me.isAdmin); assert(b.me.menus.includes('admin')); });

  ok('응대담당 cannot import', () => { as('kim@x.com'); throwsMsg(() => api.apiImportPeople([{ name: 'x' }]), /총괄 또는 관리자/); });
  ok('총괄 imports (bool O, multiline)', () => {
    as('lead@x.com');
    const r = api.apiImportPeople([
      { no: '1', empNo: '1001', name: '오민재', dept: '인사팀', owner: '김도현', owner2: '최유나', ehr: 'O', prevWork: '○', mortPrev: '2019-03-15', note1: '줄1\n줄2' },
      { no: '2', empNo: '1002', name: '서지안', dept: '재무팀', owner: '이수민', owner2: '최유나', prevWork: 'Y' },
      { no: '3', empNo: '1003', name: '전시우', dept: '품질팀' },
    ]);
    assert.strictEqual(r.added, 3); assert.strictEqual(r.people.length, 3);
    const p = r.people[0];
    assert.strictEqual(p.ehr, true); assert.strictEqual(p.prevWork, true); assert.strictEqual(p.verified, false);
    assert.strictEqual(p.note1, '줄1\n줄2'); assert.strictEqual(p.editor, '정해린');
    const sh = ss.getSheetByName('대상자_' + Y);
    assert.strictEqual(sh.get(2, 14), 'O'); // 시스템 등록 열(14번째)
  });
  ok('re-import updates by 사원번호', () => { const r = api.apiImportPeople([{ empNo: '1002', name: '서지안', dept: '재무2팀' }]); assert.strictEqual(r.updated, 1); assert.strictEqual(r.people.length, 3); assert.strictEqual(r.people[1].dept, '재무2팀'); assert.strictEqual(r.people[1].owner, '이수민'); });

  ok('응대담당 edits own person (first fields)', () => {
    as('kim@x.com');
    const r = api.apiSavePerson('1001', { verified: true, note1: '확인', missing: '' });
    assert.strictEqual(r.personPatch.verified, true); assert.strictEqual(r.personPatch.note1, '확인'); assert.strictEqual(r.personPatch.editor, '김도현');
  });
  ok('응대담당 blocked on others / second / assign', () => {
    throwsMsg(() => api.apiSavePerson('1002', { verified: true }), /담당자만/);
    throwsMsg(() => api.apiSavePerson('1001', { note2: 'x' }), /2차검토 담당자만/);
    throwsMsg(() => api.apiSavePerson('1001', { owner2: '이수민' }), /총괄만/);
  });
  ok('응대담당 takes unassigned person', () => {
    const r = api.apiSavePerson('1003', { owner: '김도현', ehr: true });
    assert.strictEqual(r.personPatch.owner, '김도현'); assert.strictEqual(r.personPatch.ehr, true);
    throwsMsg(() => { as('lee@x.com'); api.apiSavePerson('1003', { owner: '이수민' }); }, /총괄만/);
  });
  ok('2차검토 edits second fields only', () => {
    as('choi@x.com');
    const r = api.apiSavePerson('1001', { review2: true, note2: '2차 확인' });
    assert.strictEqual(r.personPatch.review2, true);
    assert.strictEqual(r.personPatch.done2, false, '2차검토 시작만으로는 완료가 아님');
    assert.strictEqual(api.apiSavePerson('1001', { done2: true }).personPatch.done2, true);
    assert.strictEqual(api.apiSavePerson('1001', { applied: true }).personPatch.applied, true, '수정 반영은 2차 검토 담당자도');
    throwsMsg(() => api.apiSavePerson('1001', { verified: false }), /담당자만/);
  });
  ok('총괄 edits anything, empNo change + dup check', () => {
    as('lead@x.com');
    api.apiSavePerson('1002', { owner: '김도현', verified: true });
    throwsMsg(() => api.apiSavePerson('1002', { empNo: '1001' }), /이미 있습니다/);
    const r = api.apiSavePerson('1002', { empNo: '2002' });
    assert.strictEqual(r.personPatch.id, '2002'); assert.strictEqual(r.oldId, '1002');
  });
  ok('휴직·퇴사는 총괄·관리자만', () => {
    as('kim@x.com'); throwsMsg(() => api.apiSavePerson('1001', { dept: '바꿈' }), /총괄·관리자만/); throwsMsg(() => api.apiSavePerson('1001', { phone: '010' }), /총괄·관리자만/);
    as('kim@x.com'); throwsMsg(() => api.apiSavePerson('1001', { retired: true }), /총괄·관리자만/);
    as('choi@x.com'); throwsMsg(() => api.apiSavePerson('1001', { leave: true }), /총괄·관리자만/);
    as('lead@x.com');
    assert.strictEqual(api.apiSavePerson('1001', { leave: true }).personPatch.leave, true);
    api.apiImportPeople([{ empNo: '1001', name: '오민재', retired: 'O', leave: 'X' }]);
    let p = api.apiBootstrap().people.find(x => x.empNo === '1001');
    assert.strictEqual(p.retired, true); assert.strictEqual(p.leave, false);
    as('owner@x.com');
    assert.strictEqual(api.apiSavePerson('1001', { retired: false }).personPatch.retired, false);
  });
  ok('담당자 일괄 지정: 총괄·관리자만, 고른 칸만 바뀜', () => {
    as('kim@x.com'); throwsMsg(() => api.apiBulkUpdate(['1001'], { owner: '이수민' }), /총괄 또는 관리자/);
    as('lead@x.com');
    throwsMsg(() => api.apiBulkUpdate(['1001'], { owner: '없는사람' }), /없는 이름/);
    throwsMsg(() => api.apiBulkUpdate(['1001'], {}), /골라 주세요/);
    const before = api.apiBootstrap().people;
    const o2 = before.find(p => p.empNo === '1001').owner2;
    const r = api.apiBulkUpdate(['1001', '1003'], { owner: '이수민' });
    assert.strictEqual(r.updatedCount, 2);
    const a = r.people.find(p => p.empNo === '1001'), c = r.people.find(p => p.empNo === '1003');
    assert.strictEqual(a.owner, '이수민'); assert.strictEqual(c.owner, '이수민');
    assert.strictEqual(a.owner2, o2, '2차검토 담당자는 그대로'); assert.strictEqual(a.editor, '정해린');
    const other = r.people.find(p => p.empNo !== '1001' && p.empNo !== '1003');
    assert.strictEqual(other.owner, before.find(p => p.empNo === other.empNo).owner, '안 고른 사람은 그대로');
    api.apiBulkUpdate(['1003'], { owner: '김도현', owner2: '' });
    const c2 = api.apiBootstrap().people.find(p => p.empNo === '1003');
    assert.strictEqual(c2.owner, '김도현'); assert.strictEqual(c2.owner2 || '', '');
    api.apiBulkUpdate(['1001'], { owner: '김도현' });
  });
  ok('add/delete person', () => {
    as('kim@x.com'); throwsMsg(() => api.apiAddPerson({ name: 'x' }), /총괄 또는 관리자/);
    as('lead@x.com');
    let r = api.apiAddPerson({ empNo: '1004', name: '홍나래' }); assert.strictEqual(r.people.length, 4);
    r = api.apiDeletePerson('1004'); assert.strictEqual(r.people.length, 3);
  });

  ok('응대기록', () => {
    as('lee@x.com'); // 담당이 아니어도 기록 가능
    const r = api.apiAddLog('1001', '전화', '영수증 요청');
    assert.strictEqual(r.logAdded.name, '오민재'); assert.strictEqual(r.logAdded.author, '이수민');
    assert.strictEqual(api.apiBootstrap().logs[0].body, '영수증 요청');
    throwsMsg(() => api.apiAddLog('1001', '전화', ' '), /내용/);
  });

  ok('notices: roles, read marks, files registry', () => {
    as('kim@x.com');
    throwsMsg(() => api.apiSaveNotice({ category: '공지', title: 't', body: 'b' }), /총괄 또는 관리자/);
    let r = api.apiSaveNotice({ category: '질문', level: '긴급', pinned: true, title: '질문', body: '내용' });
    const q = r.notices.find(n => n.id === r.savedId);
    assert.strictEqual(q.level, '일반'); assert.strictEqual(q.pinned, false); assert(r.reads.includes(r.savedId));
    as('lead@x.com');
    throwsMsg(() => api.apiSaveNotice({ category: '공지', title: 't', body: 'b', start: '2027-02-10', end: '2027-02-01' }), /종료일/);
    r = api.apiSaveNotice({ category: '공지', level: '긴급', pinned: true, title: '마감', body: '2/10', start: '2027-02-01', end: '2027-02-10', files: [{ id: 'X1', name: 'a.pdf', url: 'u', size: 1 }] });
    const n = r.notices[0];
    assert.strictEqual(n.title, '마감'); assert.strictEqual(n.level, '긴급'); assert.strictEqual(n.start, '2027-02-01'); assert.strictEqual(n.files.length, 1);
    assert.strictEqual(ss.getSheetByName('첨부').getLastRow(), 2);
    // 같은 첨부로 다시 저장해도 중복 기록 안 됨
    api.apiSaveNotice({ id: n.id, category: '공지', level: '중요', title: '마감(수정)', body: '2/10', files: [{ id: 'X1', name: 'a.pdf', url: 'u', size: 1 }] });
    assert.strictEqual(ss.getSheetByName('첨부').getLastRow(), 2);
    as('kim@x.com');
    throwsMsg(() => api.apiSaveNotice({ id: n.id, category: '질문', title: 'x', body: 'y' }), /본인 글만/);
    assert(!api.apiBootstrap().reads.includes(n.id));
    api.apiMarkRead(n.id); assert(api.apiBootstrap().reads.includes(n.id));
    api.apiMarkUnread(n.id); assert(!api.apiBootstrap().reads.includes(n.id));
    r = api.apiAddNoticeComment(n.id, '확인'); assert.strictEqual(r.commentAdded.comment.body, '확인');
    assert.strictEqual(api.apiBootstrap().notices.find(x => x.id === n.id).comments.length, 1);
  });

  ok('rules', () => {
    as('kim@x.com'); throwsMsg(() => api.apiSaveRule({ title: 't', body: 'b' }), /총괄 또는 관리자/);
    as('lead@x.com');
    let r = api.apiSaveRule({ category: '교육비', title: '교육비', body: '15%', year: '2026' });
    assert.strictEqual(r.rules.length, 7);
    r = api.apiSaveRule({ id: r.savedId, category: '교육비', title: '교육비', body: '15% 수정', year: '2026', changeNote: '한도 추가' });
    const x = r.rules.find(y => y.id === r.savedId);
    assert.strictEqual(x.history.length, 2); assert.strictEqual(x.history[0].note, '한도 추가');
    r = api.apiDeleteRule(x.id); assert.strictEqual(r.rules.length, 6);
  });

  ok('uploads + delete rights', () => {
    as('kim@x.com');
    const data = Buffer.from('pdfdata').toString('base64');
    let r = api.apiUploadFile({ name: '오민재_간소화.pdf', mimeType: 'application/pdf', data, area: 'person', ref: '1001', refLabel: '오민재(1001)' });
    assert(r.file.id); assert.strictEqual(r.files[0].area, 'person'); assert.strictEqual(r.files[0].ref, '1001');
    const fid = r.file.id;
    r = api.apiUploadFile({ name: '양식.xlsx', data, area: 'etc', memo: '양식' });
    assert.strictEqual(r.files[0].memo, '양식');
    throwsMsg(() => api.apiUploadFile({ name: 'big', data: Buffer.alloc(11 * 1024 * 1024).toString('base64'), area: 'etc' }), /10MB/);
    as('lee@x.com'); throwsMsg(() => api.apiDeleteFile(fid), /본인이 올린/);
    as('kim@x.com'); r = api.apiDeleteFile(fid); assert(!r.files.some(f => f.id === fid));
  });

  ok('menu access blocks server side', () => {
    as('kim@x.com'); throwsMsg(() => api.apiAdminData(), /관리자만/);
    as('owner@x.com');
    const d = api.apiAdminData(false);
    assert.strictEqual(d.members.length, 4);
    const acc = d.menuAccess; acc['응대담당'].files = false; acc['응대담당'].rules = false;
    api.apiSaveMenuAccess(acc);
    as('kim@x.com');
    const b = api.apiBootstrap();
    assert(!b.me.menus.includes('files')); assert(!b.me.menus.includes('rules'));
    assert.strictEqual(b.rules.length, 0);
    assert(b.files.every(f => f.area === 'person' || f.area === 'notice'), 'only visible areas');
    throwsMsg(() => api.apiUploadFile({ name: 'a', data: 'YQ==', area: 'etc' }), /첨부파일\] 메뉴/);
  });

  ok('열람 범위: 본인 / 본인+담당자 / 담당자 없는 대상자는 모두 / 전체', () => {
    as('owner@x.com');
    const d = api.apiAdminData(false);
    assert(d.owners['김도현'] >= 1);
    const save = scopes => api.apiSaveMembers(d.members.map(m => Object.assign({}, m, { scope: scopes[m.name] || '전체' })));
    // 사람 현황: 1001 김도현/최유나, 2002 김도현, 1003 김도현 → 1002 바꿔 이수민 담당 하나와 미배정 하나 만든다
    as('lead@x.com');
    api.apiSavePerson('2002', { owner: '이수민', owner2: '' });
    api.apiAddPerson({ empNo: '1005', name: '미배정씨' });
    as('owner@x.com');
    save({ '김도현': '본인' });
    assert.strictEqual(api.apiAdminData(false).members.find(m => m.name === '김도현').scope, '본인');
    as('kim@x.com');
    let b = api.apiBootstrap();
    assert.deepStrictEqual(b.people.map(p => p.empNo).sort().join(), '1001,1003,1005'); // 1005는 담당자 없음 → 보임
    assert(b.logs.every(l => ['1001', '1003', '1005'].includes(l.empNo)));
    assert(b.files.every(f => f.area !== 'person' || ['1001', '1003', '1005'].includes(f.ref)));
    throwsMsg(() => api.apiSavePerson('2002', { note1: 'x' }), /열람 범위/);
    throwsMsg(() => api.apiAddLog('2002', '전화', 'x'), /열람 범위/);
    throwsMsg(() => api.apiUploadFile({ name: 'a.pdf', data: 'YQ==', area: 'person', ref: '2002' }), /열람 범위/);
    as('owner@x.com'); save({ '김도현': '본인,이수민' });
    as('kim@x.com');
    b = api.apiBootstrap();
    assert.strictEqual(b.me.scope, '본인,이수민');
    assert.deepStrictEqual(b.people.map(p => p.empNo).sort().join(), '1001,1003,1005,2002');
    api.apiSavePerson('1005', { owner: '김도현' }); // 담당자 없는 대상자는 누구나 맡을 수 있다
    as('owner@x.com'); save({ '김도현': '' });
    as('kim@x.com'); assert.strictEqual(api.apiBootstrap().me.scope, '전체'); // 설정 안 하면 전체
    as('choi@x.com'); assert.strictEqual(api.apiBootstrap().people.length, 4); // 전체
    as('lead@x.com'); assert.strictEqual(api.apiBootstrap().me.scope, '전체'); // 총괄은 항상 전체
    as('owner@x.com'); save({});
  });

  ok('양식 다운로드: 총괄만, 한 번 만들고 다시 씀, 명단 채우기는 열람 범위대로', () => {
    as('kim@x.com'); throwsMsg(() => api.apiTemplateLink(false), /총괄 또는 관리자/);
    as('lead@x.com');
    const r1 = api.apiTemplateLink(false);
    assert(/\/export\?format=xlsx$/.test(r1.url)); assert.strictEqual(r1.count, 0);
    const book = books[Object.keys(books)[0]];
    const sh = book.getSheetByName('대상자');
    assert.strictEqual(sh.get(1, 1), 'No.'); assert.strictEqual(sh.get(1, 4), '성명'); assert.strictEqual(sh.getLastColumn(), 29);
    assert(book.getSheetByName('작성 안내'));
    const r2 = api.apiTemplateLink(true);
    assert.strictEqual(Object.keys(books).length, 1, 'reuses the same template');
    assert.strictEqual(r2.count, api.apiBootstrap().people.length);
    assert.strictEqual(sh.getLastRow(), r2.count + 1);
  });

  ok('일정: 예시 없이 시작, 총괄만 등록·수정·삭제', () => {
    as('kim@x.com');
    let b = api.apiBootstrap();
    assert.strictEqual(b.events.length, 0, '예시 일정은 넣지 않음'); assert(b.eventKinds.includes('마감'));
    throwsMsg(() => api.apiSaveEvent({ title: 'x', start: '2027-01-02' }), /총괄 또는 관리자/);
    as('lead@x.com');
    throwsMsg(() => api.apiSaveEvent({ title: 'x', start: '2027-01-05', end: '2027-01-01' }), /종료일/);
    let r = api.apiSaveEvent({ title: '담당자 회의', start: '2027-01-20', end: '2027-01-21', kind: '일정', memo: '3층' });
    const e = r.events.find(x => x.id === r.savedId);
    assert.strictEqual(e.end, '2027-01-21'); assert.strictEqual(e.memo, '3층');
    r = api.apiSaveEvent({ id: e.id, title: '담당자 회의(변경)', start: '2027-01-22', kind: '교육' });
    assert.strictEqual(r.events.find(x => x.id === e.id).end, '2027-01-22');
    r = api.apiDeleteEvent(e.id); assert.strictEqual(r.events.length, 0);
    // 예전 설치본의 예시 일정(작성자 '설치 예시')이 시트에 남아 있어도 보이지 않는다
    const esh = ss.getSheets().find(x => /^일정_\d{4}$/.test(x.getName()));
    esh.getRange(esh.getLastRow() + 1, 1, 1, 8).setValues([[99, new api.CtxDate('2027-01-15T00:00:00+09:00'), '', '간소화 자료 조회 시작 (예시)', '일정', '', '설치 예시', '']]);
    api.putCache_('events:' + api.apiBootstrap().year, null);
    assert(!api.apiSaveEvent({ title: '새 일정', start: '2027-02-01', kind: '일정' }).events.some(x => x.author === '설치 예시'));
  });

  ok('연도별 관리: 새 연도 시작(명단·담당 가져오기, 기준 복사), 연도 전환, 연도별 분리', () => {
    as('lead@x.com');
    const before = api.apiBootstrap();
    const oldYear = before.year;
    const next = String(Number(oldYear) + 1);
    api.apiSaveNotice({ category: '공지', title: `${oldYear} 전용`, body: 'b' });
    as('kim@x.com'); throwsMsg(() => api.apiStartYear({ year: next }), /관리자만/);
    as('owner@x.com');
    throwsMsg(() => api.apiStartYear({ year: oldYear }), /이미 있습니다/);
    throwsMsg(() => api.apiSaveSettings({ team: 't', year: '2030', folderId: 'FOLDER' }), /새 연도 시작/);
    const r = api.apiStartYear({ year: next, carry: true, copyRules: true });
    assert.strictEqual(r.carried, before.people.length);
    assert(r.copied >= 1);
    assert(ss.getSheetByName('대상자_' + next) && ss.getSheetByName('응대기록_' + next) && ss.getSheetByName('일정_' + next));
    assert.strictEqual(r.data.settings.year, next); assert.deepStrictEqual(r.data.settings.years.join(), [next, oldYear].join());
    // 관리자(시작한 사람)는 바로 새 연도
    let b = api.apiBootstrap();
    assert.strictEqual(b.year, next); assert.strictEqual(b.baseYear, next);
    const p = b.people.find(x => x.empNo === '1001');
    assert.strictEqual(p.name, '오민재'); assert.strictEqual(p.owner, '김도현');
    assert.strictEqual(p.verified, false); assert.strictEqual(p.note1, ''); // 진행·특이사항은 비움
    assert.strictEqual(b.logs.length, 0);
    assert(b.rules.every(x => x.year === next || !x.year));
    assert(!b.notices.some(n => n.title === `${oldYear} 전용`));
    assert(b.files.every(f => f.area !== 'person'));
    // 다른 사람: 기본 연도(새 연도)로 보다가 지난 연도로 전환
    as('kim@x.com');
    assert.strictEqual(api.apiBootstrap().year, next);
    api.apiSavePerson('1001', { ehr: true });
    b = api.apiSetYear(oldYear);
    assert.strictEqual(b.year, oldYear);
    assert.strictEqual(b.people.find(x => x.empNo === '1001').verified, true); // 지난 연도 자료 그대로
    assert(b.logs.length > 0);
    assert(b.notices.some(n => n.title === `${oldYear} 전용`));
    assert.strictEqual(api.apiBootstrap().year, oldYear, '사람별로 기억');
    throwsMsg(() => api.apiSetYear('1999'), /자료가 없습니다/);
    as('lead@x.com'); assert.strictEqual(api.apiBootstrap().year, next, '다른 사람은 영향 없음');
    // 기본 연도를 되돌려도 된다 (이미 있는 연도)
    as('owner@x.com');
    api.apiSaveSettings({ team: '연말정산', year: oldYear, folderId: 'FOLDER' });
    as('choi@x.com'); assert.strictEqual(api.apiBootstrap().year, oldYear);
    as('owner@x.com'); api.apiSetYear(oldYear);
  });

  ok('연도 마감: 담당자는 조회만, 총괄·관리자는 수정, 풀면 다시 입력', () => {
    as('owner@x.com');
    const y = api.apiBootstrap().year;
    as('kim@x.com'); api.apiSetYear(y);
    as('lead@x.com'); api.apiSetYear(y);
    as('kim@x.com'); throwsMsg(() => api.apiCloseYear(y, true), /관리자만/);
    as('owner@x.com');
    const r = api.apiCloseYear(y, true);
    assert.deepStrictEqual(Array.from(r.data.settings.closed), [y]);
    assert.strictEqual(String(ss.getSheetByName('설정').getDataRange().getValues().find(x => x[0] === '마감 연도')[1]), y);
    const p = ss.getSheetByName('대상자_' + y).getProtections();
    assert(p.length === 1 && !p[0].isWarningOnly(), '마감 연도 시트는 잠김');
    as('kim@x.com');
    const b = api.apiBootstrap();
    assert.strictEqual(b.closed, true); assert(b.people.length > 0, '조회는 됨');
    throwsMsg(() => api.apiSavePerson('1001', { ehr: false }), /마감되어 조회만/);
    throwsMsg(() => api.apiAddLog('1001', '전화', 'x'), /마감되어/);
    throwsMsg(() => api.apiSaveNotice({ title: 't', body: 'b', category: '질문' }), /마감되어/);
    api.apiMarkRead(b.notices[0] ? b.notices[0].id : '1'); // 읽음 표시는 개인 기록이라 된다
    as('choi@x.com');
    throwsMsg(() => api.apiSavePerson('1001', { note2: 'x' }), /마감되어/);
    as('lead@x.com'); // 총괄은 마감된 연도도 고칠 수 있다 (마감·풀기는 관리자만)
    throwsMsg(() => api.apiCloseYear(y, false), /관리자만/);
    assert.strictEqual(api.apiSavePerson('1001', { note1: '총괄 수정' }).personPatch.note1, '총괄 수정');
    assert.strictEqual(api.apiBulkUpdate(['1001'], { owner: '김도현' }).updatedCount, 1);
    api.apiSaveEvent({ title: '마감 후 일정', start: '2027-01-02', kind: '일정' });
    as('owner@x.com');
    assert.strictEqual(api.apiSavePerson('1001', { note1: '관리자 수정' }).personPatch.note1, '관리자 수정');
    api.apiCloseYear(y, false);
    assert(ss.getSheetByName('대상자_' + y).getProtections()[0].isWarningOnly(), '풀면 원래 보호로');
    as('kim@x.com');
    assert.strictEqual(api.apiBootstrap().closed, false);
    api.apiSavePerson('1001', { note1: '' });
  });

  ok('admin save members / settings / apply', () => {
    as('owner@x.com');
    throwsMsg(() => api.apiSaveMembers([{ name: 'A', email: 'a@x.com' }, { name: 'A', email: 'b@x.com' }]), /겹칩니다/);
    throwsMsg(() => api.apiSaveMembers([{ name: 'A', email: 'bad' }]), /이메일 형식/);
    const d = api.apiSaveMembers([{ name: '정해린', email: 'lead@x.com', role: '총괄', admin: true }, { name: '김도현', email: 'kim@x.com', role: '응대담당' }, { name: '최유나', email: 'choi@x.com', role: '2차검토' }]);
    assert.strictEqual(d.members.length, 3); assert.strictEqual(d.members[0].admin, true);
    throwsMsg(() => api.apiSaveSettings({ team: 't', year: '26', folderId: '' }), /네 자리/);
    const s = api.apiSaveSettings({ team: '연말정산', year: '2026', folderId: 'https://drive.google.com/drive/folders/FOLDER?usp=sharing' });
    assert.strictEqual(s.settings.folderId, 'FOLDER'); assert.strictEqual(s.status.resources.folder.ok, true);
    const res = api.apiApplyPermissions();
    assert(res.log.some(l => /스프레드시트 편집 권한/.test(l.text)));
    assert(ss.getSheetByName('설정').getProtections().length === 1);
    assert(ss.getSheetByName('대상자_' + Y).getProtections()[0].isWarningOnly());
    as('lee@x.com'); assert.strictEqual(api.apiBootstrap().me.menus.length, 0); // 담당자에서 빠짐
  });

  ok('cache chunking works for big lists', () => {
    const big = Array.from({ length: 3000 }, (_, i) => ({ i, s: '가나다라마바사아자차'.repeat(5) }));
    api.putCache_('bigkey', big);
    let built = false;
    const got = api.cached_('bigkey', () => { built = true; return []; });
    assert(!built); assert.strictEqual(got.length, 3000);
  });
}

/* ---------- 2. 기존 시트를 그대로 쓰는 경우 (열 순서 다름, 체크박스, 24년도 열 이름) ---------- */
{
  const { api, ss, state } = makeEnv();
  withDefaults(api);
  const sh = ss.insertSheet('대상자');
  sh.insertColumnsAfter(26, 20); // 기존에 쓰던 시트: 열이 이미 35개 넘게 있다
  const hdr = ['No.', '부서', '사원번호', '성명', '사원하위그룹명', '급여영역', '직급', '전화번호', '이메일주소', '휴직여부', '담당자', '2차검토 담당자', '2차 서류검토 여부', 'E-HR 등록', '서류 도착여부', '수기서류 제출', '서류확인 및 검증', '종전근무지', '종전근무지 개수', '주택임차차입금\n(신청여부)', '주택임차차입금', '장기주택\n저당차입금\n(신청여부)', '장기주택저당차입금', '장기주택\n국세청자료 여부', '24년도 장기주택 공제여부\n(차입일)', '주택마련저축\n(신청여부)', '주택마련저축', '주택마련저축\n국세청자료 여부', '월세액\n(신청여부)', '월세액', '특이사항', '수정사항', '특이사항(2차)', '수정사항(2차)', '미비서류'];
  sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
  const row = new Array(hdr.length).fill('');
  Object.assign(row, { 0: 1, 1: '인사팀', 2: 7001, 3: '기존직원', 10: '김도현', 11: '최유나', 12: 'O', 13: true, 14: false, 17: '가나상사', 18: 1, 24: new api.CtxDate('2019-03-15T00:00:00+09:00'), 30: '기존 특이' });
  sh.getRange(2, 1, 1, hdr.length).setValues([row]);
  ok('existing sheet: only meta columns appended', () => {
    api.initialize();
    assert(!ss.getSheetByName('대상자') && ss.getSheetByName('대상자_' + String(ss.getSheetByName('설정').get(3, 2))) === sh, '예전 대상자 시트를 연도 이름으로 바꿔 씀');
    assert.strictEqual(sh.getLastColumn(), 40);
    assert.strictEqual(sh.get(1, 36), '퇴사여부');
    assert.strictEqual(sh.get(1, 37), '수정 반영');
    assert.strictEqual(sh.get(1, 38), '2차검토 완료');
    assert.strictEqual(sh.get(2, 38), 'O', '예전 「2차 서류검토 여부」 체크(=완료)를 새 열로 옮겨 적음');
    assert.strictEqual(sh.get(1, 39), '최종수정');
  });
  const mem = ss.getSheetByName('담당자');
  mem.getRange(2, 1, 5, 5).clearContent();
  mem.getRange(2, 1, 1, 5).setValues([[1, '김도현', 'kim@x.com', '응대담당', 'N']]);
  ok('existing sheet: read with header matching (줄바꿈 제목, 24년도, 숫자 사번, 날짜)', () => {
    state.user = 'kim@x.com';
    const p = api.apiBootstrap().people[0];
    assert.strictEqual(p.id, '7001'); assert.strictEqual(p.ehr, true); assert.strictEqual(p.verified, false);
    assert.strictEqual(p.prevWork, true, '회사명이 적힌 종전근무지 = 있음'); assert.strictEqual(p.note1, '기존 특이');
    assert.strictEqual(p.mortPrev, undefined); assert.strictEqual(p.manual, undefined);
    assert.strictEqual(p.review2, true); assert.strictEqual(p.done2, true, '옮겨 적은 2차검토 완료');
  });
  ok('existing sheet: checkbox cells stay boolean on save', () => {
    const r = api.apiSavePerson('7001', { rentApply: true, verified: true });
    assert.strictEqual(sh.get(2, 17), 'O');  // 빈 칸이었던 곳(예전 이름 「서류확인 및 검증」 열) → O
    assert.strictEqual(sh.get(2, 15), false, '「서류 도착여부」 열은 더 쓰지 않고 그대로 둔다');
    api.apiSavePerson('7001', { ehr: false });
    assert.strictEqual(sh.get(2, 14), false); // 체크박스 칸 → false (빈 글자가 아니라)
    assert.strictEqual(r.personPatch.rentApply, true);
    api.apiSavePerson('7001', { prevWork: true, note1: '저장' });
    assert.strictEqual(sh.get(2, 18), '가나상사', '체크 유지 시 회사명 그대로');
    api.apiSavePerson('7001', { prevWork: false });
    assert.strictEqual(sh.get(2, 18), '');
  });
  ok('퇴사여부 열이 없어도 저장하면 끝에 붙는다', () => {
    sh.getRange(1, 36).setValue('');
    state.user = 'owner@x.com';
    const r = api.apiSavePerson('7001', { retired: true });
    assert.strictEqual(sh.get(1, 41), '퇴사여부');
    assert.strictEqual(sh.get(2, 41), 'O');
    assert.strictEqual(r.personPatch.retired, true);
    assert.strictEqual(api.apiBootstrap().people[0].retired, true);
  });
  ok('일괄 체크로 「2차검토 완료」 열이 처음 생겨도 옮겨 적은 값을 지우지 않는다', () => {
    state.user = 'owner@x.com';
    const map = api.colMap_(sh);
    sh.getRange(1, map.done2).setValue(''); // 열이 없던 상태로
    sh.getRange(2, map.review2).setValue('O');
    api.apiImportPeople([{ empNo: '7003', name: '일괄대상', review2: 'O' }]);
    api.apiBulkUpdate(['7003'], { done2: false });
    const ps = api.apiBootstrap().people;
    assert.strictEqual(ps.find(p => p.empNo === '7001').done2, true, '고르지 않은 사람의 옮겨 적은 완료 값은 그대로');
    assert.strictEqual(ps.find(p => p.empNo === '7003').done2, false);
  });
  ok('업로드: 퇴사여부에 "퇴사"라고 적어도 체크', () => {
    state.user = 'owner@x.com';
    api.apiImportPeople([{ empNo: '7002', name: '퇴사자', retired: '퇴사' }, { empNo: '7001', name: '기존직원', retired: 'X' }]);
    const ps = api.apiBootstrap().people;
    assert.strictEqual(ps.find(p => p.empNo === '7002').retired, true);
    assert.strictEqual(ps.find(p => p.empNo === '7001').retired, false);
  });
}
/* ---------- 3. 담당자 8명 · 대상자 2천 명이 동시에 쓰는 경우 ---------- */
{
  const { api, ss, state, cacheStore } = makeEnv();
  withDefaults(api);
  const as = u => { state.user = u; };
  as('owner@x.com');
  api.initialize();
  const Y = String(ss.getSheetByName('설정').get(3, 2));
  const staff = ['김도현', '이수민', '박지호', '오세훈', '강민지', '최유나', '한서준', '정해린'];
  const roles = ['응대담당', '응대담당', '응대담당', '응대담당', '응대담당', '2차검토', '2차검토', '총괄'];
  const mem = ss.getSheetByName('담당자');
  mem.getRange(2, 1, 5, 6).clearContent();
  mem.getRange(2, 1, 8, 6).setValues(staff.map((n, i) => [i + 1, n, `u${i}@x.com`, roles[i], 'N', '']));
  as('u7@x.com');
  const N = 2000;
  const note = '부양가족 중복공제 확인 필요 — 모친을 형과 함께 공제하려 해서 형에게 확인 요청, 회신 오면 정정 예정. 의료비 영수증 재발급 안내함.';
  api.apiImportPeople(Array.from({ length: N }, (_, i) => ({ no: String(i + 1), empNo: String(30000 + i), name: '직원' + i, dept: '부서' + (i % 9), phone: '010-0000-' + String(1000 + i).slice(-4), email: `e${i}@example.com`,
    owner: i < N - 5 ? staff[i % 5] : '', owner2: staff[5 + (i % 2)], ehr: i % 2 ? 'O' : '', note1: note, missing: i % 7 ? '' : '의료비 영수증, 기부금 영수증' })));
  const key = 'people:' + Y;

  ok('2천 명: 한글이 많아도 캐시가 100KB 조각으로 나뉘어 저장된다', () => {
    Object.keys(cacheStore).forEach(k => delete cacheStore[k]);
    as('u0@x.com');
    const b = api.apiBootstrap();
    assert.strictEqual(b.people.length, N);
    assert(/^CHUNKS:\d+$/.test(cacheStore[key]), '조각 캐시가 있어야 함');
    Object.keys(cacheStore).filter(k => k.startsWith(key + '#')).forEach(k => assert(Buffer.byteLength(cacheStore[k]) <= 100000));
    const back = api.peekCache_(key);
    assert.strictEqual(back.length, N); assert.strictEqual(back[5].note1, note); assert.strictEqual(back[1].ehr, true); assert.strictEqual(back[0].ehr, false);
  });

  ok('같은 칸을 동시에 고치면 나중 사람은 덮어쓰지 않고 알림을 받는다', () => {
    const id = '30000'; // 김도현 담당, 2차 최유나
    as('u7@x.com');
    const r1 = api.apiSavePerson(id, { missing: '총괄이 먼저' }, { __name: '직원0', missing: '의료비 영수증, 기부금 영수증' });
    assert(!r1.conflicts);
    as('u0@x.com');
    const r2 = api.apiSavePerson(id, { missing: '' }, { __name: '직원0', missing: '의료비 영수증, 기부금 영수증' });
    assert.strictEqual(r2.conflicts.length, 1); assert.strictEqual(r2.conflicts[0].k, 'missing');
    assert.strictEqual(r2.personPatch.missing, '총괄이 먼저', '지금 값을 돌려준다');
    assert.strictEqual(api.peekCache_(key).find(p => p.id === id).missing, '총괄이 먼저');
    // 지금 값을 보고 다시 저장하면 된다
    assert(!api.apiSavePerson(id, { missing: '' }, { __name: '직원0', missing: '총괄이 먼저' }).conflicts);
  });

  ok('다른 칸·같은 값은 충돌이 아니다 (1차·2차 담당자가 동시에)', () => {
    const id = '30005'; // 김도현 담당, 2차 한서준(u6)
    as('u6@x.com');
    assert(!api.apiSavePerson(id, { note2: '2차 확인' }, { __name: '직원5', note2: '' }).conflicts);
    as('u0@x.com');
    const r = api.apiSavePerson(id, { verified: true, note1: '1차 수정' }, { __name: '직원5', verified: false, note1: note });
    assert(!r.conflicts); assert.strictEqual(r.personPatch.note2, '2차 확인'); assert.strictEqual(r.personPatch.verified, true);
    as('u7@x.com');
    assert(!api.apiSavePerson(id, { rentApply: true }, { __name: '직원5', rentApply: false }).conflicts);
    as('u0@x.com');
    assert(!api.apiSavePerson(id, { rentApply: true }, { __name: '직원5', rentApply: false }).conflicts, '이미 같은 값');
  });

  ok('둘이 동시에 「내가 담당하기」: 먼저 누른 사람만 맡는다', () => {
    const id = String(30000 + N - 1); // 담당자 없음
    as('u1@x.com');
    assert.strictEqual(api.apiSavePerson(id, { owner: '이수민', ehr: true }, { __name: '직원' + (N - 1), owner: '', ehr: false }).personPatch.owner, '이수민');
    as('u2@x.com');
    const r = api.apiSavePerson(id, { owner: '박지호', rentApply: true }, { __name: '직원' + (N - 1), owner: '', rentApply: false });
    assert.strictEqual(r.conflicts[0].k, 'owner'); assert.strictEqual(r.conflicts[0].now, '이수민');
    assert.strictEqual(api.peekCache_(key).find(p => p.id === id).rentApply, false, '아무것도 쓰지 않음');
  });

  ok('행이 밀려 다른 사람을 가리키면 저장하지 않는다', () => {
    as('u0@x.com');
    throwsMsg(() => api.apiSavePerson('30000', { note1: 'x' }, { __name: '다른사람', note1: '' }), /정보가 바뀌었습니다/);
  });

  ok('캐시를 만드는 사이 누가 저장하면 그 캐시는 버린다 (저장 전 내용으로 덮어쓰지 않음)', () => {
    Object.keys(cacheStore).forEach(k => delete cacheStore[k]);
    as('u0@x.com');
    api.cached_(key, () => { api.apiSavePerson('30010', { verified: true }); return [{ id: 'stale' }]; });
    assert(!(key in cacheStore), '오래된 캐시를 남기면 안 됨');
    const b = api.apiBootstrap();
    assert.strictEqual(b.people.find(p => p.id === '30010').verified, true);
  });

  ok('자동 새로고침: 바뀐 부분만 받는다', () => {
    as('u1@x.com');
    const b = api.apiBootstrap();
    let r = api.apiPoll(b.stamp);
    assert(r.people === undefined && r.logs === undefined, '바뀐 게 없으면 자료를 보내지 않음');
    as('u0@x.com');
    api.apiSavePerson('30000', { note1: '방금 수정' }, { __name: '직원0', note1: note });
    as('u1@x.com');
    r = api.apiPoll(r.stamp);
    assert(r.people === undefined && r.peopleSet, '대상자는 전체 목록 대신 바뀐 사람만'); assert(r.logs === undefined, '응대기록은 그대로');
    assert.strictEqual(r.peopleSet.up.length, 1, '바뀐 1명만');
    assert.strictEqual(r.peopleSet.up[0].id, '30000'); assert.strictEqual(r.peopleSet.up[0].note1, '방금 수정');
    // 여러 번 저장해도 사슬을 따라 모두 받는다
    as('u0@x.com');
    const baseOf = id => { const p = api.peekCache_(key).find(x => x.id === id); return { __name: p.name, note1: p.note1 }; };
    assert(!api.apiSavePerson('30005', { note1: '둘째' }, baseOf('30005')).conflicts);
    assert(!api.apiSavePerson('30010', { note1: '셋째' }, baseOf('30010')).conflicts);
    as('u1@x.com');
    const r2 = api.apiPoll(r.stamp);
    assert.deepStrictEqual(r2.peopleSet.up.map(p => p.id).sort().join(), '30005,30010');
    // 업로드·일괄 지정도 바뀐 사람만
    as('u7@x.com'); api.apiImportPeople([{ empNo: '30011', name: '직원11', note1: '업로드로 고침' }]);
    as('u1@x.com');
    const r2b = api.apiPoll(r2.stamp);
    assert(r2b.peopleSet && r2b.peopleSet.up.map(p => p.id).join() === '30011', '업로드한 사람만');
    // 삭제(아래 행 번호가 밀림)는 전체 목록
    as('u7@x.com'); api.apiDeletePerson(String(30000 + N - 2));
    as('u1@x.com');
    const r3 = api.apiPoll(r2b.stamp);
    assert(r3.people && !r3.peopleSet, '삭제 뒤에는 전체');
    r = api.apiPoll(r3.stamp);
    assert(r.people === undefined && r.peopleSet === undefined);
    as('u2@x.com'); api.apiAddLog('30002', '전화', '통화함');
    as('u1@x.com'); r = api.apiPoll(r.stamp);
    assert((r.logs || r.logsAdd).some(l => l.body === '통화함')); assert(r.people === undefined);
    // 응대기록도 사슬이 이어지면 새 기록만 (전체 목록 대신)
    as('u2@x.com'); api.apiAddLog('30002', '방문', '둘째 기록'); api.apiAddLog('30007', '메일', '셋째 기록');
    as('u1@x.com'); r = api.apiPoll(r.stamp);
    assert(r.logs === undefined && r.logsAdd, '새 기록만');
    assert.strictEqual(r.logsAdd.map(l => l.body).join(), '둘째 기록,셋째 기록');
    assert(r.logsAdd.every(l => l.row > 1), '행 번호도 같이');
    // 기록을 고치면(사슬 밖) 전체 목록
    as('u2@x.com'); api.apiEditLog(r.logsAdd[0], '방문', '둘째 기록 고침');
    as('u1@x.com'); r = api.apiPoll(r.stamp);
    assert(r.logs && !r.logsAdd && r.logs.some(l => l.body === '둘째 기록 고침'));
    assert.strictEqual(api.apiPoll({ year: '1999' }).people, undefined, '다른 연도 기준이면 보내지 않음');
  });

  ok('변경분 캐시가 사라지거나 목록 조각이 만료돼도 예전 값을 보이지 않는다', () => {
    as('u0@x.com');
    api.apiBootstrap(); // 목록 캐시 만들기
    api.apiSavePerson('30020', { note1: '변경분 시험' }, { __name: '직원20', __row: 22, note1: note });
    assert(String(cacheStore[key]).includes('|'), '목록 머리에 변경분 표시');
    delete cacheStore['d:' + key]; // 변경분만 사라짐
    assert.strictEqual(api.apiBootstrap().people.find(p => p.id === '30020').note1, '변경분 시험', '시트에서 다시 읽음');
    as('u1@x.com');
    api.apiSavePerson('30021', { note1: '조각 만료' }, { __name: '직원21', __row: 23, note1: note });
    delete cacheStore[key + '#0']; // 조각만 만료
    assert.strictEqual(api.apiBootstrap().people.find(p => p.id === '30021').note1, '조각 만료');
  });

  ok('화면이 알려준 행 번호가 틀려도(행이 밀림) 맞는 사람에게 저장한다', () => {
    as('u0@x.com');
    const r = api.apiSavePerson('30030', { note1: '행 확인' }, { __name: '직원30', __row: 5, note1: note }); // 5행은 다른 사람
    assert.strictEqual(r.personPatch.empNo, '30030'); assert.strictEqual(r.personPatch.note1, '행 확인');
    const other = api.apiBootstrap().people.find(p => p.row === 5);
    assert.notStrictEqual(other.note1, '행 확인', '5행 사람은 그대로');
    api.apiAddLog('30030', '전화', '행 힌트 틀림', 7);
    assert(api.apiBootstrap().logs.some(l => l.empNo === '30030' && l.body === '행 힌트 틀림'));
  });

  ok('응대기록을 연달아 남겨도 캐시에서 빠지지 않는다', () => {
    as('u0@x.com'); api.apiBootstrap();
    for (let i = 0; i < 20; i++) { as(`u${i % 5}@x.com`); api.apiAddLog(String(30000 + (i % 5)), '전화', '연속 ' + i); }
    as('u7@x.com');
    const logs = api.apiBootstrap().logs;
    for (let i = 0; i < 20; i++) assert(logs.some(l => l.body === '연속 ' + i), '연속 ' + i);
  });
}

/* ---------- 4-2. 수정 중 잠금: 한 사람이 수정 중이면 다른 사람은 열 수 없음 ---------- */
{
  const { api, ss, state } = makeEnv();
  withDefaults(api);
  state.user = 'owner@x.com';
  api.initialize();
  const mem = ss.getSheetByName('담당자');
  mem.getRange(2, 1, 3, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', ''], [3, '최유나', 'choi@x.com', '2차검토', 'N', '']]);
  state.user = 'lead@x.com';
  api.apiImportPeople([{ empNo: '7100', name: '잠금시험', owner: '김도현', owner2: '최유나' }]);
  ok('수정 중 잠금: 먼저 연 사람만 수정, 닫거나 저장하면 풀림, 총괄은 넘겨받기', () => {
    state.user = 'kim@x.com';
    assert(api.apiLockPerson('7100').ok, '김도현이 먼저 엶');
    assert(api.apiLockPerson('7100').ok, '같은 사람은 다시 열기·연장 가능');
    state.user = 'choi@x.com';
    const r = api.apiLockPerson('7100');
    assert.strictEqual(r.lockedBy, '김도현', '다른 사람은 열 수 없음');
    assert(api.apiLockPerson('7100', true).lockedBy, '담당자는 넘겨받기 불가');
    throwsMsg(() => api.apiSavePerson('7100', { note2: 'x' }), /김도현님이 .*수정 중/);
    state.user = 'kim@x.com';
    api.apiUnlockPerson('7100');
    state.user = 'choi@x.com';
    assert(api.apiLockPerson('7100').ok, '닫으면 다른 사람이 열 수 있음');
    assert.strictEqual(api.apiSavePerson('7100', { note2: '2차' }, { __name: '잠금시험', note2: '' }).personPatch.note2, '2차');
    state.user = 'kim@x.com';
    assert(api.apiLockPerson('7100').ok, '저장하면 잠금이 풀림');
    state.user = 'lead@x.com';
    const t = api.apiLockPerson('7100', true);
    assert(t.ok && t.took === '김도현', '총괄은 넘겨받기');
    state.user = 'kim@x.com';
    assert.strictEqual(api.apiLockPerson('7100').lockedBy, '정해린', '넘겨준 사람은 다시 열 수 없음');
    throwsMsg(() => api.apiSavePerson('7100', { note1: '늦은 저장' }), /정해린님이 .*수정 중/);
  });
}

/* ---------- 4-1. 체크한 대상자 한 번에 삭제 ---------- */
{
  const { api, ss, state } = makeEnv();
  withDefaults(api);
  state.user = 'owner@x.com';
  api.initialize();
  const mem = ss.getSheetByName('담당자');
  mem.getRange(2, 1, 2, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', '']]);
  state.user = 'lead@x.com';
  api.apiImportPeople(Array.from({ length: 30 }, (_, i) => ({ empNo: String(5000 + i), name: '삭제시험' + i, owner: '김도현' })));
  ok('체크한 대상자 한 번에 삭제: 총괄·관리자만, 떨어진 행도 정확히', () => {
    state.user = 'kim@x.com';
    throwsMsg(() => api.apiDeletePeople(['5000']), /총괄 또는 관리자/);
    state.user = 'lead@x.com';
    const pick = ['5000', '5001', '5002', '5010', '5015', '5016', '5029'];
    const r = api.apiDeletePeople(pick);
    assert.strictEqual(r.deleted, 7); assert.strictEqual(r.people.length, 23);
    const left = r.people.map(p => p.empNo);
    pick.forEach(e => assert(left.indexOf(e) < 0, e + ' 지워져야 함'));
    ['5003', '5009', '5011', '5014', '5017', '5028'].forEach(e => assert(left.indexOf(e) >= 0, e + ' 남아야 함'));
    // 시트 행이 데이터만큼만 있을 때(업로드로 늘어난 시트) 전부 지우기: 실제 구글 시트는 고정 행만 남기는 삭제를 막는다
    const shY = ss.getSheetByName('대상자_' + String(ss.getSheetByName('설정').get(3, 2)));
    shY.maxRows = shY.getLastRow();
    const all = api.apiDeletePeople(left);
    assert.strictEqual(all.deleted, 23); assert.strictEqual(all.people.length, 0);
    assert.strictEqual(shY.getLastRow(), 1, '제목 행만 남음');
    assert(shY.getMaxRows() >= 2, '빈 행 하나는 남김');
    // 한 명만 남았을 때 한 명 삭제도 같은 문제가 없어야 함
    api.apiImportPeople([{ empNo: '6000', name: '마지막' }]);
    shY.maxRows = shY.getLastRow();
    assert.strictEqual(api.apiDeletePerson('6000').people.length, 0);
  });
}

/* ---------- 6. 변경 이력 · 응대기록 수정/삭제 · 공지 확인 현황 · 일괄 체크 · 현황 엑셀 ---------- */
{
  const { api, ss, state, books } = makeEnv();
  withDefaults(api);
  const as = u => { state.user = u; };
  as('owner@x.com');
  api.initialize();
  const mem = ss.getSheetByName('담당자');
  mem.getRange(2, 1, 3, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', ''], [3, '이수민', 'lee@x.com', '응대담당', 'N', '']]);
  as('lead@x.com');
  api.apiImportPeople([{ empNo: '8001', name: '이력시험', owner: '김도현' }, { empNo: '8002', name: '두번째', owner: '이수민' }, { empNo: '8003', name: '세번째', owner: '김도현' }]);

  ok('변경 이력: 저장·일괄·업로드·삭제를 남기고, 열람 범위 안에서만 본다', () => {
    as('kim@x.com');
    api.apiSavePerson('8001', { note1: '첫 메모', rentApply: true }, { __name: '이력시험', note1: '', rentApply: false });
    api.apiSavePerson('8001', { note1: '고친 메모' }, { __name: '이력시험', note1: '첫 메모' });
    let h = api.apiPersonHistory('8001');
    assert.strictEqual(h[0].field, '특이사항'); assert.strictEqual(h[0].from, '첫 메모'); assert.strictEqual(h[0].to, '고친 메모'); assert.strictEqual(h[0].who, '김도현');
    assert(h.some(x => x.field === '월세액(신청여부)' && x.to === '체크'));
    assert(h.some(x => x.field === '업로드' && x.to === '추가'), '처음 업로드도 남음');
    as('lead@x.com');
    api.apiBulkUpdate(['8001', '8002'], { owner2: '이수민', verified: true });
    api.apiImportPeople([{ empNo: '8001', name: '이력시험', dept: '총무팀' }]);
    as('kim@x.com');
    h = api.apiPersonHistory('8001');
    assert(h.some(x => x.field === '2차검토 담당자' && x.to === '이수민' && x.who === '정해린'));
    assert(h.some(x => x.field === '1차검토' && x.to === '체크'));
    assert(h.some(x => x.field === '업로드' && x.to === '1칸 갱신'));
    as('lee@x.com'); // 이수민: 8002 담당. 8001은 남의 담당이지만 2차검토 담당이 되었으므로 보임
    assert(api.apiPersonHistory('8001').length > 0);
    as('lead@x.com');
    api.apiDeletePeople(['8003']);
    const hs = ss.getSheets().find(x => /^변경이력_\d{4}$/.test(x.getName()));
    assert(hs.d.some(r => r[1] === '8003' && r[3] === '대상자 삭제'));
  });

  ok('일괄 체크: 체크 칸을 한 번에 켜고 끄며, 체크박스 칸은 체크박스로', () => {
    as('kim@x.com'); throwsMsg(() => api.apiBulkUpdate(['8001'], { ehr: true }), /총괄 또는 관리자/);
    as('lead@x.com');
    let r = api.apiBulkUpdate(['8001', '8002'], { ehr: true, rentApply: true });
    assert.strictEqual(r.updatedCount, 2);
    assert(r.people.filter(p => p.ehr && p.rentApply).length === 2);
    r = api.apiBulkUpdate(['8002'], { rentApply: false });
    assert.strictEqual(r.people.find(p => p.empNo === '8002').rentApply, false);
    throwsMsg(() => api.apiBulkUpdate(['8001'], { note1: 'x' }), /골라 주세요/); // 글 칸은 일괄로 못 바꿈
  });

  ok('응대기록 수정·삭제: 쓴 사람·총괄만, 행이 밀려도 맞는 기록을', () => {
    as('kim@x.com');
    api.apiAddLog('8001', '전화', '첫 기록');
    const second = api.apiAddLog('8001', '메일', '둘째 기록').logAdded;
    assert(second.row >= 3, '추가한 기록의 행 번호를 돌려줌');
    let logs = api.apiBootstrap().logs;
    const first = logs.find(l => l.body === '첫 기록');
    as('lee@x.com'); throwsMsg(() => api.apiEditLog(first, '전화', 'x'), /쓴 사람이나 총괄/);
    as('kim@x.com');
    let r = api.apiEditLog(first, '방문', '첫 기록(수정)');
    const edited = r.logs.find(l => l.body === '첫 기록(수정)');
    assert(edited && edited.kind === '방문' && /김도현 수정/.test(edited.edited));
    r = api.apiDeleteLog(edited);
    assert(!r.logs.some(l => l.body.startsWith('첫 기록')));
    // 화면이 보던 행 번호가 낡아도(위에서 한 줄 지워짐) 같은 기록을 찾아 고친다
    as('lead@x.com');
    r = api.apiEditLog(second, '메일', '둘째(총괄 수정)');
    assert(r.logs.some(l => l.body === '둘째(총괄 수정)'));
    throwsMsg(() => api.apiDeleteLog({ row: 2, date: '2000-01-01 00:00', author: '정해린', body: '없는 기록' }), /찾을 수 없습니다/);
  });

  ok('공지 확인 현황: 처음 연 사람만 한 번 남기고, 화면에는 이름·일시만', () => {
    as('lead@x.com');
    const id = api.apiSaveNotice({ category: '공지', title: '확인 시험', body: 'b' }).savedId;
    api.apiMarkRead(id); // 쓴 사람(정해린)은 세지 않는다
    as('kim@x.com'); api.apiMarkRead(id); api.apiMarkRead(id);
    as('lee@x.com'); api.apiMarkRead(id);
    as('lead@x.com');
    const n = api.apiBootstrap().notices.find(x => x.id === id);
    assert.strictEqual(n.readers.map(r => r.name).sort().join(','), '김도현,이수민');
    assert(n.readers.every(r => !('email' in r)), '이메일은 보내지 않음');
    assert.strictEqual(ss.getSheetByName('공지확인').d.filter(r => String(r[0]) === id).length, 2, '같은 사람은 한 번만');
  });

  ok('현황 엑셀: 총괄·관리자만, 상태와 담당자별 요약', () => {
    as('kim@x.com'); throwsMsg(() => api.apiExportStatus(), /총괄 또는 관리자/);
    as('lead@x.com');
    const r = api.apiExportStatus();
    assert(/export\?format=xlsx/.test(r.url)); assert.strictEqual(r.count, 2);
    const book = Object.values(books).find(b => b.getName() === '연말정산 현황');
    const sh = book.getSheetByName('현황');
    const head = sh.d[0];
    assert(head.includes('검토 상태'));
    assert(sh.d.slice(1).every(row => ['미제출', '1차검토', '미비서류', '2차검토', '검토완료'].includes(row[head.indexOf('검토 상태')])));
    const sum = book.getSheetByName('담당자별').d;
    assert.strictEqual(sum[sum.length - 1][0], '합계'); assert.strictEqual(sum[sum.length - 1][1], 2);
    assert.strictEqual(api.apiExportStatus().sheetUrl, r.sheetUrl, '다음부터는 같은 파일');
  });
}

/* ---------- 5. 지난 연도 자료 넣기 (진행 중 연도 앞에 연도 추가) ---------- */
{
  const { api, ss, state } = makeEnv();
  withDefaults(api);
  state.user = 'owner@x.com';
  api.initialize();
  ok('지난 연도를 만들어도 기본 연도는 그대로', () => {
    const base = String(ss.getSheetByName('설정').get(3, 2));
    const past = String(Number(base) - 1);
    const r = api.apiStartYear({ year: past, from: base, carry: false, copyRules: false, makeBase: true });
    assert.strictEqual(String(r.data.settings.year), base, '기본 연도 유지');
    assert(ss.getSheetByName('대상자_' + past), '지난 연도 시트 생성');
    const next = String(Number(base) + 1);
    assert.strictEqual(String(api.apiStartYear({ year: next, from: base, makeBase: true }).data.settings.year), next, '다음 연도는 기본 연도로');
  });
  ok('새 연도에 이전 명단 가져오기: 1,000명이 넘어도 (시트 기본 1,000행)', () => {
    const base = String(ss.getSheetByName('설정').get(3, 2));
    api.apiImportPeople(Array.from({ length: 1500 }, (_, i) => ({ empNo: String(90000 + i), name: '이월' + i, owner: '김도현' })));
    const next = String(Number(base) + 1);
    const r = api.apiStartYear({ year: next, from: base, carry: true, makeBase: true });
    assert.strictEqual(r.carried, 1500);
    assert.strictEqual(ss.getSheetByName('대상자_' + next).getLastRow(), 1501);
  });
}

// 2차검토 완료 열이 없던 시트 · 검토 상태 · 작년 특이사항
{
  const { api, ss, state } = makeEnv();
  withDefaults(api);
  state.user = 'owner@x.com';
  api.initialize();
  const base = String(ss.getSheetByName('설정').get(3, 2));
  const past = String(Number(base) - 1);
  const mem = ss.getSheetByName('담당자');
  mem.getRange(2, 1, 5, 6).clearContent();
  mem.getRange(2, 1, 3, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', '김도현'], [3, '최유나', 'choi@x.com', '2차검토', 'N', '']]);
  state.user = 'lead@x.com';
  api.apiImportPeople([{ empNo: '8001', name: '갑', owner: '김도현', owner2: '최유나' }, { empNo: '8002', name: '을', owner: '이수민' }]);
  state.user = 'owner@x.com';
  api.apiStartYear({ year: past, from: base, carry: false, copyRules: false, makeBase: false });
  const psh = ss.getSheetByName('대상자_' + past);
  const map = api.colMap_(psh);
  ensureRows(psh, 3);
  psh.getRange(2, map.empNo).setValue('8001'); psh.getRange(2, map.name).setValue('갑'); psh.getRange(2, map.note1).setValue('작년 특이'); psh.getRange(2, map.note2).setValue('작년 2차');
  psh.getRange(3, map.empNo).setValue('8002'); psh.getRange(3, map.name).setValue('을'); psh.getRange(3, map.missing).setValue('작년 미비');
  state.user = 'lead@x.com';
  ok('검토 상태: 2차검토를 체크해도 2차검토 완료 전에는 「2차검토」', () => {
    const P = { missing: '', ehr: true, verified: true, review2: true, done2: false };
    assert.strictEqual(api.statusOf_(P), '2차검토');
    assert.strictEqual(api.statusOf_(Object.assign(P, { done2: true })), '검토완료');
  });
  ok('작년 특이사항: 열람 범위 안에서만, 2차 내용은 응대담당에게 안 보냄', () => {
    let r = api.apiPrevNotes();
    assert.strictEqual(r.year, past);
    assert.strictEqual(JSON.stringify(r.notes['8001']), JSON.stringify(['작년 특이', '', '', '작년 2차', '']));
    assert.strictEqual(JSON.stringify(r.notes['8002']), JSON.stringify(['', '', '작년 미비', '', '']));
    state.user = 'kim@x.com';
    r = api.apiPrevNotes();
    assert.strictEqual(JSON.stringify(r.notes['8001']), JSON.stringify(['작년 특이', '', '', '', '']));
    assert(!r.notes['8002'], '다른 담당자 사람은 안 보냄');
    state.user = 'choi@x.com';
    assert.strictEqual(api.apiPrevNotes().notes['8001'][3], '작년 2차');
  });
  ok('작년 시트를 직접 고치면 작년 특이사항도 새로 읽는다', () => {
    state.user = 'lead@x.com';
    psh.getRange(2, map.fix1).setValue('작년 수정');
    api.onEdit({ range: { getSheet: () => psh } });
    assert.strictEqual(api.apiPrevNotes().notes['8001'][1], '작년 수정');
  });
}

// 시트를 직접 고친 경우: 웹앱 캐시(6시간)를 onEdit가 지운다
{
  const { api, ss, state, cacheStore } = makeEnv();
  state.user = 'owner@x.com';
  api.initialize();
  const Y = String(ss.getSheetByName('설정').get(3, 2));
  const mem = ss.getSheetByName('담당자');
  mem.getRange(2, 1, 5, 6).clearContent();
  mem.getRange(2, 1, 2, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', '']]);
  state.user = 'lead@x.com';
  api.apiImportPeople([{ empNo: '1', name: '가', note1: '처음' }]);
  const sh = ss.getSheetByName('대상자_' + Y);
  const col = sh.getRange('1:1').getValues()[0].indexOf(api.COLS.find(c => c.k === 'note1').l) + 1;
  const note = () => { const b = api.apiBootstrap(); const k = b.people.k.indexOf('note1'); return b.people.r[0][k + 3]; };
  const edit = s => api.onEdit({ range: { getSheet: () => s } });
  ok('캐시는 오래 둔다 (시트를 직접 고쳐도 onEdit 전에는 캐시 값)', () => {
    assert.strictEqual(note(), '처음');
    sh.getRange(2, col, 1, 1).setValues([['직접 고침']]);
    assert.strictEqual(note(), '처음');
  });
  ok('대상자 시트를 직접 고치면 onEdit가 그 캐시를 지우고 자동 새로고침에도 잡힌다', () => {
    const stamp = api.apiBootstrap().stamp;
    edit(sh);
    const r = api.apiPoll(stamp);
    assert(r.people, '자동 새로고침이 대상자를 다시 받음');
    assert.strictEqual(note(), '직접 고침');
  });
  ok('담당자 시트를 직접 고치면 설정 캐시만 지우고 대상자 목록 캐시는 남긴다', () => {
    mem.getRange(3, 2, 1, 1).setValues([['김도현2']]);
    const b0 = api.apiBootstrap();
    assert(b0.staff.some(s => s.name === '김도현'));
    edit(mem);
    assert(cacheStore['people:' + Y], '대상자 목록 캐시는 그대로');
    const b1 = api.apiBootstrap();
    assert(b1.staff.some(s => s.name === '김도현2'));
    assert(b1.stamp.people !== b0.stamp.people, '열린 화면은 다시 받도록 버전은 바뀜');
  });
  ok('기록 시트는 쓰는 열만 남긴다 (한 파일 1,000만 칸 한도)', () => {
    const lg = ss.getSheetByName('응대기록_' + Y), ev = ss.getSheetByName('일정_' + Y);
    assert.strictEqual(lg.getMaxColumns(), 7); assert.strictEqual(ev.getMaxColumns(), 8);
    state.user = 'lead@x.com';
    api.apiSavePerson('1', { note1: '이력 만들기' }, { __name: '가', note1: note() });
    assert.strictEqual(ss.getSheetByName('변경이력_' + Y).getMaxColumns(), 7);
  });
  ok('변경 이력: 이력 시트에서 그 사람 행만 찾아 읽는다', () => {
    state.user = 'lead@x.com';
    api.apiImportPeople([{ empNo: '2', name: '나' }]);
    api.apiSavePerson('2', { note1: '나의 이력' }, { __name: '나', note1: '' });
    const h = api.apiPersonHistory('1');
    assert(h.length && h.every(x => x.to !== '나의 이력'), '다른 사람 이력은 빠짐');
    assert(api.apiPersonHistory('2').some(x => x.to === '나의 이력'));
  });
  ok('변경이력 시트 편집은 캐시를 건드리지 않는다', () => {
    const n = Object.keys(cacheStore).length;
    edit(ss.getSheetByName('변경이력_' + Y));
    assert.strictEqual(Object.keys(cacheStore).length, n);
  });
  ok('메뉴 「웹앱 자료 새로 읽기」: 행을 지운 뒤에도 새로 읽는다', () => {
    const before = api.apiBootstrap().people.r.length;
    sh.deleteRows(2, 1);
    assert.strictEqual(api.apiBootstrap().people.r.length, before, '행 삭제는 onEdit가 모른다');
    api.refreshWebAppData();
    assert.strictEqual(api.apiBootstrap().people.r.length, before - 1);
  });
}

// 공지 글쓰기 예시
{
  const { api, ss, state } = makeEnv();
  state.user = 'owner@x.com'; api.initialize();
  const mem = ss.getSheetByName('담당자'); mem.getRange(2, 1, 5, 6).clearContent();
  mem.getRange(2, 1, 2, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', '']]);
  ok('공지 글쓰기 예시: 기본값, 총괄만 저장, 저장하면 모두에게 반영', () => {
    state.user = 'kim@x.com';
    const t = api.apiBootstrap().noticeTemplates;
    assert(['공지', '응대지침', '자료', '질문'].every(c => t[c] && t[c].title));
    throwsMsg(() => api.apiSaveNoticeTemplates({ '질문': { title: 'x', body: 'y' } }), /총괄 또는 관리자/);
    state.user = 'lead@x.com';
    const map = Object.assign({}, t, { '질문': { title: '[질문] 새 양식', body: '■ 사번:' } });
    assert.strictEqual(api.apiSaveNoticeTemplates(map).noticeTemplates['질문'].title, '[질문] 새 양식');
    state.user = 'kim@x.com';
    assert.strictEqual(api.apiBootstrap().noticeTemplates['질문'].body, '■ 사번:');
    assert.strictEqual(ss.getSheetByName('공지양식').getMaxColumns(), 3);
  });
}

// 페이퍼리스: 제출 명단으로 시스템 등록만 갱신, 캐시 미리 채우기, 첫 화면 데이터에 // 없음
{
  const { api, ss, state, cacheStore } = makeEnv();
  state.user = 'owner@x.com'; api.initialize();
  const mem = ss.getSheetByName('담당자'); mem.getRange(2, 1, 5, 6).clearContent();
  mem.getRange(2, 1, 2, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', '']]);
  state.user = 'lead@x.com';
  api.apiImportPeople([{ empNo: '1', name: '가', owner: '김도현' }, { empNo: '2', name: '나', owner: '김도현' }]);
  ok('제출 명단(사원번호 + 시스템 등록)만 올려도 이미 있는 사람은 갱신, 없는 사원번호는 건너뜀, 안 바뀐 사람은 최종 수정자 유지', () => {
    state.user = 'kim@x.com';
    api.apiSavePerson('2', { note1: '김도현이 고침' }, { __name: '나', note1: '' });
    state.user = 'lead@x.com';
    const r = api.apiImportPeople([{ empNo: '1', ehr: 'O' }, { empNo: '2', ehr: 'X' }, { empNo: '999', ehr: 'O' }]);
    assert.strictEqual(r.updated, 1); assert.strictEqual(r.unchanged, 1); assert.strictEqual(r.skipped, 1); assert.strictEqual(r.added, 0);
    const list = api.decodePeople_(api.apiBootstrap().people);
    const p1 = list.find(p => p.id === '1'), p2 = list.find(p => p.id === '2');
    assert.strictEqual(p1.ehr, true); assert.strictEqual(p1.name, '가', '성명은 그대로');
    assert.strictEqual(p2.editor, '김도현', '바뀐 게 없으면 최종 수정자 그대로');
    assert(!list.some(p => p.id === '999'));
  });
  ok('캐시 미리 채우기: 비어 있던 캐시를 기본 연도 기준으로 채운다', () => {
    Object.keys(cacheStore).forEach(k => delete cacheStore[k]);
    api.warmCaches(true);
    const Y = String(ss.getSheetByName('설정').get(3, 2));
    ['ctx', 'menus', 'owner', 'people:' + Y, 'logs:' + Y, 'notices:' + Y, 'rules:' + Y, 'files:' + Y, 'events:' + Y].forEach(k => assert(cacheStore[k] !== undefined, k));
    state.user = 'kim@x.com';
    const O = require('./gas_sim').OPS, before = O.read;
    api.apiBootstrap();
    assert.strictEqual(O.read, before, '채운 뒤 첫 화면은 시트를 읽지 않음');
  });
  ok("첫 화면 데이터에 '//'가 없다 (배포된 웹앱이 // 뒤를 주석처럼 지워도 잘리지 않게)", () => {
    state.user = 'owner@x.com';
    api.apiSaveNotice({ category: '공지', title: '링크', body: '자세한 내용 https://www.nts.go.kr/ 참고 /* 별표 */' });
    api.doGet();
    const boot = state.lastTemplate.boot;
    assert(boot.indexOf('//') < 0 && boot.indexOf('/*') < 0);
    const b = JSON.parse(boot);
    assert(b.sheetUrl && b.notices.some(n => n.body.indexOf('https://www.nts.go.kr/') >= 0), '읽으면 원래 글자');
  });
}

// script.google.com에서 따로 만든 프로젝트: 연결된 시트·문서 캐시·문서 잠금이 없다
{
  const { api, ss, state, scriptProps } = makeEnv({ standalone: true });
  state.user = 'owner@x.com';
  ok('따로 만든 프로젝트: initialize 전에는 첫 화면에 이유를 넣어 보낸다', () => {
    api.doGet();
    assert(/initialize/.test(JSON.parse(state.lastTemplate.boot).bootError));
  });
  ok('따로 만든 프로젝트: initialize가 시트를 만들어 연결하고 저장·조회가 된다', () => {
    api.initialize();
    assert(scriptProps.SHEET_ID, '시트 ID 저장');
    const mem = ss.getSheetByName('담당자');
    mem.getRange(2, 1, 5, 6).clearContent();
    mem.getRange(2, 1, 2, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', '']]);
    state.user = 'lead@x.com';
    api.apiImportPeople([{ empNo: '1', name: 'a', owner: '김도현' }]);
    state.user = 'kim@x.com';
    api.apiAddLog('1', '전화', '통화');
    const b = api.apiBootstrap();
    assert.strictEqual(b.me.name, '김도현');
    assert.strictEqual(b.logs.length, 1);
    api.doGet();
    assert(JSON.parse(state.lastTemplate.boot).me, '첫 화면 데이터 포함');
  });
}

console.log(`\n${pass} passed${process.exitCode ? ' (with failures)' : ''}`);
