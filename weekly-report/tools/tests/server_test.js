/**
 * 서버 전체 흐름 테스트: dist/Code.gs 를 가짜 Apps Script 위에서 돌린다.
 * 실행: TZ=Asia/Seoul node tools/tests/server_test.js   (weekly-report 폴더에서, 먼저 python3 build.py)
 * 끝에 주요 호출의 서비스 호출 수(캐시·속성·시트 읽기 등)를 표로 보여준다.
 */
'use strict';
const fs = require('fs');
const path = require('path');
const { createRuntime } = require('./gas_fake');

const root = path.join(__dirname, '..', '..');
const code = fs.readFileSync(path.join(root, 'dist', 'Code.gs'), 'utf8');
const ADMIN = 'admin@x.com', LEADER = 'leader@x.com', MINJI = 'minji@x.com', JUNHO = 'junho@x.com', HAEUN = 'haeun@x.com';
const rt = createRuntime({ code, owner: ADMIN });
rt.state.now = new Date(2026, 11, 1, 10, 0); // 2026-12-01 (화) 10:00
rt.state.calendars['team@group'] = { id: 'team@group', name: '인사팀 공유', events: [] };
rt.state.calendars['rec@group'] = { id: 'rec@group', name: '인사팀 채용', events: [], viewers: [HAEUN, LEADER, ADMIN] };
rt.state.calendars['family@group'] = { id: 'family@group', name: '가족 일정', events: [], viewers: [MINJI] };
rt.state.folders.fold1 = { name: '첨부', owner: ADMIN, editors: [] };

let fails = 0, passes = 0;
function ok(cond, label) {
  if (cond) { passes++; } else { fails++; console.log('  ✗ ' + label); }
}
const metricsRows = [];
function call(label, fn, args, user, o) {
  if (process.env.TRACE_READS || process.env.TRACE_CACHE) console.log('>> ' + label);
  const r = rt.exec(fn, args || [], Object.assign({ user }, o || {}));
  if (o && o.measure) metricsRows.push([label, r.metrics]);
  return r.result;
}
function expectError(fn, args, user, pattern, label) {
  const r = rt.exec(fn, args || [], { user, allowError: true });
  ok(r.error && pattern.test(String(r.error.message)), `${label} → 오류가 나야 함 (${r.error ? r.error.message : '오류 없음'})`);
}

/* ---------- 설치 ---------- */
call('initialize', 'initialize', [], ADMIN);
ok(!!rt.ss.getSheetByName('팀원') && !!rt.ss.getSheetByName('휴가') && !!rt.ss.getSheetByName('인사현황'), '기본 시트 생성');
ok(!!rt.ss.getSheetByName('코스트센터') && !!rt.ss.getSheetByName('계정과목') && !rt.ss.getSheetByName('예산과목'), '예산: 코스트센터·계정과목 목록을 바로 만들고 예전 [예산과목]은 만들지 않음');
const saved = call('팀원 저장', 'apiSaveMembers', [[
  { order: 1, name: '오세진', email: LEADER, role: '팀장', write: false },
  { order: 2, name: '김민지', email: MINJI, role: '팀원', write: true },
  { order: 3, name: '이준호', email: JUNHO, role: '팀원', write: true, notify: 'junho@company.co.kr' },
  { order: 4, name: '정하은', email: HAEUN, role: '팀원', write: true, recruit: true },
]], ADMIN);
ok(saved.members.length === 4, '팀원 4명 저장');
call('설정 저장', 'apiSaveSettings', [{ team: '인사팀', deadlineHour: 14, remindHours: 3, calendarId: 'team@group', extraCalendars: '', recruitCalendarId: 'rec@group', folderId: 'fold1' }], ADMIN, { measure: true });
const applied = call('권한 적용', 'apiApplyPermissions', [], ADMIN);
ok(applied.log.some(l => /입력시트/.test(l.text)), '권한 적용 로그');
ok(!!rt.ss.getSheetByName('입력_김민지') && !!rt.ss.getSheetByName('입력_정하은'), '입력시트 생성');

/* ---------- 첫 화면 ---------- */
const boot = call('첫 화면 (캐시 없음)', 'apiBootstrap', [], MINJI, { measure: true });
ok(boot.me.name === '김민지' && boot.me.writer, '접속자 = 김민지');
ok(boot.members.length === 3, '주간보고 작성자 3명');
ok(Array.isArray(boot.me.menus) && boot.me.menus.indexOf('calendar') >= 0, '메뉴 권한');
const boot2 = call('첫 화면 (캐시 있음)', 'apiBootstrap', [], MINJI, { measure: true });
ok(JSON.stringify(boot2.members) === JSON.stringify(boot.members), '캐시에서 같은 내용');
const bootLeader = call('첫 화면 (팀장)', 'apiBootstrap', [], LEADER);
ok(bootLeader.me.isLeader && !bootLeader.me.writer, '팀장');
// 캐시가 차 있으면 첫 화면 데이터를 페이지에 실어 보내고, 비었으면 시트를 읽지 않고 페이지부터 보낸다
const page = (label, prep) => { if (prep) prep(); const r = rt.exec('doGet', [], { user: MINJI }); return { html: r.result.getContent(), m: r.metrics }; };
const warmPage = page();
ok(/window\.__BOOT__ = \{/.test(warmPage.html) && warmPage.html.indexOf('window.__WHO__ = "minji@x.com"') >= 0 && warmPage.m.sheetReads === 0, '페이지 열기 (캐시 있음): 첫 화면 데이터를 같이 보냄, 접속자 이메일 포함');
ok(warmPage.html.indexOf('/*BOOT*/') < 0 && warmPage.html.indexOf('/*WHO*/') < 0, '페이지 열기: 자리표시 모두 바뀜');
const onePart = page('한 부분만 빔', () => rt.state.docCache.delete('board'));
ok(/window\.__BOOT__ = \{/.test(onePart.html), '페이지 열기 (한 부분만 빔): 그냥 읽어서 같이 보냄');
const coldPage = page('캐시 없음', () => rt.state.docCache.clear());
ok(/window\.__BOOT__ = null;/.test(coldPage.html) && coldPage.html.indexOf('window.__WHO__ = "minji@x.com"') >= 0 && coldPage.m.sheetReads === 0, '페이지 열기 (캐시 없음): 시트를 읽지 않고 페이지부터 (데이터는 화면이 따로 받음)');
const twoParts = page('두 부분 빔', () => { call('캐시 채우기', 'apiBootstrap', [], MINJI); rt.state.docCache.delete('board'); rt.state.docCache.delete('rules'); });
ok(/window\.__BOOT__ = null;/.test(twoParts.html), '페이지 열기 (두 부분 넘게 빔): 페이지부터');
call('캐시 다시 채우기', 'apiBootstrap', [], MINJI);

/* ---------- 내 주간업무 ---------- */
const week = { thisWeek: [{ task: '연말정산 안내문 작성', due: '2026-12-03', imp: true }, { task: '급여 마감', due: '지속' }], nextWeek: [{ task: '1월 급여 변동 취합', due: '2026-12-10' }], note: '12/4 반차', done: true };
const p = call('내 주간업무 저장', 'apiSaveMyWeek', [week], MINJI, { measure: true });
ok(p.memberPatch && p.memberPatch.thisWeek.length === 2 && p.memberPatch.thisWeek[0].imp, '저장 결과 (중요 표시 포함)');
ok(p.memberPatch.done === true && p.memberPatch.note === '12/4 반차', '작성완료·특이사항');
const after = call('저장 뒤 첫 화면', 'apiBootstrap', [], JUNHO);
ok(after.members.find(m => m.name === '김민지').thisWeek[0].task === '연말정산 안내문 작성', '다른 사람 화면에도 반영');
const pre = call('다음 주 미리 쓰기', 'apiSavePreWeek', [{ thisWeek: [{ task: '1월 업무', due: '' }], nextWeek: [], note: '' }], MINJI);
ok(pre.memberPatch.pre.exists && pre.memberPatch.pre.thisWeek.length === 1, '미리 쓰기 저장');
expectError('apiSaveMyWeek', [week], LEADER, /작성 대상/, '팀장은 주간업무 작성 대상 아님');
const px = call('관리자 대신 작성', 'apiSaveMyWeek', [Object.assign({}, week, { as: '이준호', done: false, thisWeek: [{ task: '관리자가 대신 쓴 업무', due: '지속' }] })], ADMIN);
ok(px.memberPatch && px.memberPatch.name === '이준호' && px.memberPatch.thisWeek[0].task === '관리자가 대신 쓴 업무', '관리자: 다른 팀원 주간업무 대신 작성');
expectError('apiSaveMyWeek', [Object.assign({}, week, { as: '이준호' })], MINJI, /관리자만 대신/, '팀원은 남의 주간업무 대신 작성 못 함');

/* ---------- 자동 갱신 ---------- */
const r1 = call('자동 갱신 (주간업무만 바뀜)', 'apiRefresh', [boot2.ver || {}], JUNHO, { measure: true });
ok(r1 && r1.ver && r1.members && !r1.board && !r1.minutes, '자동 갱신: 바뀐 주간업무만 다시 보내고 나머지는 지문만');
const r2 = call('자동 갱신 (변화 없음)', 'apiRefresh', [r1.ver], JUNHO, { measure: true });
ok(r2.ver && Object.keys(r2).length === 1, '자동 갱신: 바뀐 게 없으면 지문만');

/* ---------- 휴가 ---------- */
const lv = call('휴가 등록', 'apiAddLeave', [{ type: '연차', start: '2026-12-04', end: '', memo: '' }], MINJI, { measure: true });
ok(lv.memberPatch && lv.memberPatch.leaves.some(l => l.type === '연차'), '휴가 → 휴무계획');
ok(rt.state.calendars['team@group'].events.some(e => e.title === '연차] 민지'), '팀 캘린더에 "연차] 민지"');
const lvRec = call('채용담당 휴가', 'apiAddLeave', [{ type: '기타', start: '2026-12-02', end: '', memo: '외부 교육' }], HAEUN);
ok(rt.state.calendars['rec@group'].events.some(e => /기타\] 하은 \(외부 교육\)/.test(e.title)), '채용 캘린더에도 (기타는 사유 포함)');
// 캘린더에 직접 넣은 휴가 → 맞추기
rt.state.calendars['team@group'].events.push({ id: 'manual1@google.com', title: '오전반차] 준호', start: new Date(2026, 11, 3), end: new Date(2026, 11, 4), allDay: true, creators: [JUNHO] });
const sync = call('휴가 맞추기', 'apiSyncLeaves', [], JUNHO, { measure: true });
ok(sync.changed === true, '캘린더에서 넣은 휴가를 가져옴');
const sync2 = call('휴가 맞추기 (바로 다시)', 'apiSyncLeaves', [], MINJI, { measure: true });
ok(sync2.changed === false, '바로 다시 맞추면 바뀐 것 없음');
const junho = call('준호 화면', 'apiBootstrap', [], JUNHO).members.find(m => m.name === '이준호');
ok(junho.leaves.some(l => l.type === '오전반차'), '준호 휴무계획에 오전반차');
expectError('apiDeleteLeave', [lvRec.memberPatch.leaves[0].id], MINJI, /본인 휴가만/, '남의 휴가 삭제 막기');

/* ---------- 달력 ---------- */
const cal = call('달력 (이번 달)', 'apiCalendar', ['2026-11-29T00:00:00+09:00', '2027-01-10T00:00:00+09:00', false], MINJI, { measure: true });
ok(cal.events.some(e => e.kind === 'leave' && e.title === '연차] 민지'), '달력에 휴가');
ok(cal.events.some(e => e.kind === 'holiday'), '달력에 공휴일');
call('달력 (캐시)', 'apiCalendar', ['2026-11-29T00:00:00+09:00', '2027-01-10T00:00:00+09:00', false], MINJI, { measure: true });
call('일정 추가', 'apiAddEvent', [{ title: '노사협의회', date: '2026-12-08', allDay: false, startTime: '10:00', endTime: '11:00', target: 'team' }], MINJI);
ok(rt.state.calendars['team@group'].events.some(e => e.title === '김민지) 노사협의회'), '팀 일정 "이름) 제목"');
const choices = call('내 캘린더 고르기', 'apiMyCalendarChoices', [], MINJI);
ok(choices.list.some(c => c.id === 'family@group'), '고를 수 있는 내 캘린더');
call('내 캘린더 저장', 'apiSaveMyCalendars', [['family@group']], MINJI);
const cal2 = call('달력 (내 캘린더 포함)', 'apiCalendar', ['2026-11-29T00:00:00+09:00', '2027-01-10T00:00:00+09:00', false], MINJI);
ok((cal2.ownCalendars || []).length === 1, '내가 추가한 캘린더');

/* ---------- 인사현황 ---------- */
const hr = call('인사현황 등록', 'apiSaveHr', [{ category: '입사', target: '홍길동(영업팀) 신입', start: '2026-12-02', end: '', memo: 'OJT' }], MINJI, { measure: true });
ok(hr.hr.thisWeek.some(x => x.target === '홍길동(영업팀) 신입'), '인사현황 금주');
const hist = call('지난 내역', 'apiHrHistory', ['2026-12'], MINJI);
ok(hist.items.length >= 1 && hist.months.length >= 1, '지난 내역 조회');
const iv = call('인터뷰 등록', 'apiSaveHr', [{ category: '인터뷰', target: '경력직 면접', start: '2026-12-02', end: '', memo: '' }], HAEUN);
ok(rt.state.calendars['rec@group'].events.some(e => e.title === '인터뷰] 경력직 면접'), '인터뷰는 채용 캘린더에');
ok(!rt.state.calendars['team@group'].events.some(e => e.title === '인터뷰] 경력직 면접'), '인터뷰는 팀 캘린더에 없음');

/* ---------- 채용 캘린더 → 인사현황 · 휴가 (채용담당이 넣은 일정만) / 팀 캘린더에서 고친 인사현황 ---------- */
const recCal = rt.state.calendars['rec@group'];
recCal.events.push({ id: 'rc1@google.com', title: '[인터뷰] 신입 후보 A', start: new Date(2026, 11, 9, 14, 0), end: new Date(2026, 11, 9, 15, 0), allDay: false, location: '3층', creators: [HAEUN] });
recCal.events.push({ id: 'rc2@google.com', title: '[입사] 남이 넣은 입사', start: new Date(2026, 11, 10), end: new Date(2026, 11, 11), allDay: true, creators: ['someone@x.com'] });
recCal.events.push({ id: 'rc3@google.com', title: '연차] 하은', start: new Date(2026, 11, 11), end: new Date(2026, 11, 12), allDay: true, creators: [HAEUN] });
const hrAll = h => h.thisWeek.concat(h.nextWeek, h.later || []);
const rs = call('채용 캘린더 맞추기', 'apiSyncLeaves', [true], HAEUN, { measure: true });
ok(rs.changed === true && rs.hr, '채용 캘린더 → 바뀐 것 있음');
ok(hrAll(rs.hr).some(x => x.category === '인터뷰' && x.target === '신입 후보 A'), '채용담당이 넣은 인터뷰를 인사현황으로');
ok(!hrAll(rs.hr).some(x => /남이 넣은/.test(x.target)), '채용담당이 아닌 사람이 넣은 일정은 안 가져옴');
ok(rs.members && rs.members.find(m => m.name === '정하은').leaves.some(l => l.type === '연차'), '채용 캘린더의 채용담당 휴가 → 휴무계획');
const rsAgain = call('채용 캘린더 맞추기 (다시)', 'apiSyncLeaves', [true], HAEUN, { measure: true });
ok(rsAgain.changed === false, '다시 맞추면 바뀐 것 없음 (만든 사람은 기억해 둔 것을 씀)');
recCal.events.find(e => e.id === 'rc1@google.com').start = new Date(2026, 11, 16, 14, 0);
recCal.events.find(e => e.id === 'rc1@google.com').end = new Date(2026, 11, 16, 15, 0);
const rsMove = call('채용 캘린더 날짜 옮김', 'apiSyncLeaves', [true], HAEUN);
ok(hrAll(rsMove.hr).some(x => x.target === '신입 후보 A' && x.start === '2026-12-16'), '캘린더에서 옮긴 날짜를 따라감');
recCal.events = recCal.events.filter(e => e.id !== 'rc1@google.com');
const rsDel = call('채용 캘린더에서 지움', 'apiSyncLeaves', [true], HAEUN);
ok(!hrAll(rsDel.hr).some(x => x.target === '신입 후보 A'), '캘린더에서 지우면 인사현황에서도 지움');
const teamHrEv = rt.state.calendars['team@group'].events.find(e => /홍길동\(영업팀\) 신입/.test(e.title));
ok(!!teamHrEv, '인사현황 → 팀 캘린더 일정');
teamHrEv.title = teamHrEv.title.replace('신입', '경력');
const ts = call('팀 캘린더에서 고친 인사현황', 'apiSyncLeaves', [true], MINJI);
ok(ts.hr && hrAll(ts.hr).some(x => x.target === '홍길동(영업팀) 경력'), '팀 캘린더에서 고친 제목을 따라감');
const thr = call('맞추기 (3분 안, 새로고침 아님)', 'apiSyncLeaves', [], JUNHO, { measure: true });
ok(thr.changed === false, '3분 안에는 팀 전체에서 한 번만 맞춘다');

/* ---------- 게시판 · 회사 기준 · 회의록 · 예산 ---------- */
const post = call('글 쓰기', 'apiAddPost', [{ title: '연말 일정', body: '확인 부탁', category: '일반', link: 'javascript:alert(1)' }], MINJI);
ok(post.board.length === 1 && post.savedId === post.board[0].id, '게시판 글 (새 글 번호를 돌려줌)');
ok(!/^javascript:/i.test(post.board[0].link), '링크: javascript: 는 저장하지 않음');
call('댓글', 'apiAddComment', [post.board[0].id, '확인했습니다'], JUNHO);
{
  const pid = post.board[0].id;
  const ed = call('글 수정', 'apiUpdatePost', [{ id: pid, title: '연말 일정 (수정)', body: '확인 부탁드립니다', category: '자료', link: '', pinned: true }], MINJI, { measure: true });
  const ep = ed.board.find(p => p.id === pid);
  ok(ep.title === '연말 일정 (수정)' && ep.category === '자료' && ep.edited && !ep.pinned && ep.comments.length === 1, '글 수정: 쓴 사람 (팀원은 상단 고정 못 바꿈, 댓글 그대로)');
  expectError('apiUpdatePost', [{ id: pid, title: 'x', body: 'y', category: '일반' }], JUNHO, /쓴 사람이나 팀장/, '남의 글은 못 고침');
  ok(call('글 수정 (팀장)', 'apiUpdatePost', [{ id: pid, title: '연말 일정', body: '확인 부탁', category: '일반', pinned: false }], LEADER).board.find(p => p.id === pid).title === '연말 일정', '팀장은 고칠 수 있음');
  const c2 = call('댓글 2', 'apiAddComment', [pid, '저도 확인'], MINJI).board.find(p => p.id === pid).comments;
  ok(c2.length === 2 && c2.every(c => c.row >= 2), '댓글마다 번호(row)');
  expectError('apiDeleteComment', [pid, c2[0].row], MINJI, /쓴 사람이나 팀장/, '남의 댓글은 못 지움');
  expectError('apiDeleteComment', ['999', c2[0].row], JUNHO, /찾을 수 없/, '글번호가 다르면 못 지움');
  const dc = call('댓글 지우기', 'apiDeleteComment', [pid, c2[0].row], JUNHO).board.find(p => p.id === pid).comments;
  ok(dc.length === 1 && dc[0].body === '저도 확인', '댓글 지우기 (쓴 사람)');
  expectError('apiDeleteComment', [pid, c2[0].row], JUNHO, /이미 지워졌/, '지운 댓글은 다시 못 지움');
  ok(rt.ss.getSheetByName('댓글').getRange(c2[0].row, 5).getValue() === 'Y', '시트에는 삭제(Y)로 남음');
}
expectError('apiAddPost', [{ title: '공지', body: 'x', category: '공지' }], MINJI, /공지는/, '팀원은 공지 못 씀');
const rule = call('회사 기준', 'apiSaveRule', [{ category: '기타', title: '재택 기준', body: '주 1회', link: 'https://example.com/a' }], LEADER);
ok(rule.rules.length === 1 && rule.rules[0].link === 'https://example.com/a', '회사 기준 등록 (https 링크 유지)');
const ruleM = call('회사 기준 (팀원)', 'apiSaveRule', [{ category: '기타', title: '팀원 등록 기준', body: '팀원도 씀' }], MINJI);
ok(ruleM.rules.some(r => r.title === '팀원 등록 기준'), '팀원도 회사 기준 등록·수정');
ok(rule.savedId === rule.rules[0].id && ruleM.savedId === ruleM.rules.find(r => r.title === '팀원 등록 기준').id, '회사 기준: 새 번호를 돌려줌');
const ruleE = call('회사 기준 수정', 'apiSaveRule', [{ id: rule.savedId, category: '기타', title: '재택 기준 (개정)', body: '주 2회', changeNote: '횟수 변경' }], MINJI);
ok(ruleE.savedId === rule.savedId && ruleE.rules.find(r => r.id === rule.savedId).history[0].note === '횟수 변경', '회사 기준 수정: 같은 번호, 개정 이력');
expectError('apiDeleteRule', [ruleM.rules.find(r => r.title === '팀원 등록 기준').id], MINJI, /팀장 또는 관리자/, '회사 기준 삭제는 팀장·관리자만');
const mins = call('회의록', 'apiSaveMinutes', [{ date: '2026-12-01', time: '13:30', place: '회의실', attendees: '오세진, 김민지', vision: '', items: [{ cat: '채용', sub: '', content: '공고', owner: '김민지', due: '2026-12-05', status: '진행중' }, { cat: '노사', sub: '', content: '보고', owner: '', due: '', status: '완료' }] }], MINJI);
ok(mins.minutesPatch && mins.minutesPatch.put.id === mins.savedId && mins.minutesPatch.put.items.length === 2 && !mins.minutes, '회의록 저장: 바뀐 한 건만 돌려줌');
// 예산: 편성 예산 없이 코스트센터·계정과목 목록의 조합으로 신청 (금액 한도 없음)
const bd = call('예산전용 신청', 'apiSubmitBudget', [{ month: '2026-12', fromCost: '1100', from: '복리후생비', toCost: '1100', to: '채용비', amount: '50,000', reason: '채용 행사' }], MINJI, { measure: true });
ok(bd.budget.requests.length === 1 && /^BT-2026-001$/.test(bd.newId), '예산전용 신청');
const bd2 = call('예산 첫 화면', 'apiBootstrap', [], MINJI);
ok(bd2.budget.requests.length === 1, '예산 내역');
const big = call('예산전용 큰 금액', 'apiSubmitBudget', [{ month: '2026-12', fromCost: '1100', from: '복리후생비', toCost: '1100', to: '채용비', amount: '999,999,999', reason: '한도 없음' }], MINJI);
ok(big.budget.requests.length === 2 && !('current' in (big.budget.accounts[0] || {})), '편성 예산 없음: 금액 한도 없이 신청');
expectError('apiSubmitBudget', [{ month: '2026-12', fromCost: '1100', from: '없는계정', toCost: '1100', to: '채용비', amount: '1', reason: 'x' }], MINJI, /목록에 없습니다/, '목록에 없는 계정과목은 신청 못 함');
const lists = call('예산 설정 (목록만)', 'apiSaveAccounts', [{ costs: [{ code: '1100', name: '인사팀' }], accts: [{ code: '52100', name: '복리후생비' }, { code: '52300', name: '채용비' }, { code: '52900', name: '새계정' }] }], ADMIN);
ok(lists.budget.accounts.some(a => a.cost === '1100' && a.name === '새계정') && lists.budget.accounts.length === 3, '목록만 저장하면 조합으로 바로 신청 가능');

/* ---------- 첫 화면에는 최근 것만 (회의록 12 · 게시판 고정+40 · 예산 6개월), 나머지는 apiOlder ---------- */
{
  const pad = n => String(n).padStart(2, '0');
  for (let i = 0; i < 13; i++) {
    const d = new Date(2025, 0, 7 + 7 * i);
    call('지난 회의록', 'apiSaveMinutes', [{ date: `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`, time: '', vision: '', items: [{ cat: '지난', sub: '', content: '지난 항목 ' + i, owner: '', due: '', status: '완료' }] }], MINJI);
  }
  for (let i = 0; i < 41; i++) call('글 여러 개', 'apiAddPost', [{ title: '글 ' + i, body: '내용', category: '일반' }], MINJI);
  call('고정 공지', 'apiAddPost', [{ title: '필독 공지', body: '내용', category: '공지', pinned: true }], LEADER);
  call('지난 달 예산', 'apiSubmitBudget', [{ month: '2026-03', fromCost: '1100', from: '복리후생비', toCost: '1100', to: '채용비', amount: '1000', reason: '지난 달 1' }], MINJI);
  call('지난 달 예산', 'apiSubmitBudget', [{ month: '2026-03', fromCost: '1100', from: '복리후생비', toCost: '1100', to: '채용비', amount: '2000', reason: '지난 달 2' }], MINJI);
  call('지난 달 예산', 'apiSubmitBudget', [{ month: '2026-05', fromCost: '1100', from: '복리후생비', toCost: '1100', to: '채용비', amount: '3000', reason: '지난 달 3' }], MINJI);

  const b = call('첫 화면 (쌓인 뒤)', 'apiBootstrap', [], MINJI, { measure: true });
  ok(b.minutes.length === 12 && b.more.minutes.n === 2 && b.minutes[0].date === '2026-12-01', '첫 화면 회의록: 최근 12개만 (덜 보낸 개수 같이)');
  ok(b.board.length === 41 && b.board[0].pinned && b.more.board.n === 2 && b.more.board.by['일반'] === 2, '첫 화면 게시판: 고정 글 + 최근 40개 (분류별 덜 보낸 개수)');
  ok(b.budget.requests.length > 0 && b.budget.requests.every(r => r.month >= '2026-07') && b.more.budget.n === 3 && b.more.budget.months['2026-03'] === 2 && b.more.budget.cut === '2026-07' && b.budget.accounts.length > 0, '첫 화면 예산: 최근 6개월만 (달별 덜 보낸 건수)');
  const om = call('이전 회의록', 'apiOlder', ['minutes'], MINJI, { measure: true });
  ok(om.minutes.length === 14 && om.ver.minutes === b.ver.minutes, 'apiOlder: 회의록 전부 (지문 같음)');
  const ob = call('이전 글', 'apiOlder', ['board'], MINJI);
  ok(ob.board.length === 43 && ob.board.some(p => p.title === '연말 일정'), 'apiOlder: 게시판 전부');
  const obu = call('이전 예산', 'apiOlder', ['budget'], MINJI);
  ok(obu.budget.requests.length === b.budget.requests.length + 3, 'apiOlder: 예산 신청 내역 전부');
  expectError('apiOlder', ['members'], MINJI, /알 수 없는/, 'apiOlder: 정해진 목록만');
  const rAll = call('자동 갱신 (처음부터)', 'apiRefresh', [{}], MINJI);
  ok(rAll.minutes.length === 12 && rAll.more.minutes.n === 2 && rAll.board.length === 41, '자동 갱신도 최근 것만');

  // 회의록 저장: 시트를 다시 읽지 않고 한 건만 고쳐 돌려준다 (지문 전·후)
  const latest = b.minutes[0];
  const s1 = call('회의록 고치기', 'apiSaveMinutes', [Object.assign({}, latest, { vision: '방향 수정' })], MINJI, { measure: true });
  ok(s1.minutesPatch.put.id === latest.id && s1.minutesPatch.put.vision === '방향 수정' && s1.minutesVer.before === b.ver.minutes && s1.minutesVer.after !== b.ver.minutes, '회의록 고치기: 바뀐 한 건 + 지문(전·후)');
  const rAfter = call('저장 뒤 자동 갱신', 'apiRefresh', [Object.assign({}, b.ver, { minutes: s1.minutesVer.after })], MINJI);
  ok(!rAfter.minutes, '지문을 맞추면 회의록 전체를 다시 받지 않음');
  const fresh = rt.exec(c => c.readMinutes_(c.SpreadsheetApp.getActive()), [], { user: MINJI }).result;
  ok(JSON.stringify(fresh.find(x => x.id === latest.id)) === JSON.stringify(s1.minutesPatch.put), '고친 한 건 = 시트에서 새로 읽은 것과 같음');
  const del = call('회의록 지우기', 'apiDeleteMinutes', [om.minutes[13].id], MINJI);
  ok(del.minutesPatch.remove === om.minutes[13].id && del.minutesVer.before === s1.minutesVer.after, '회의록 지우기: 지운 번호만');
  const p2 = call('글 쓰기 (지문)', 'apiAddPost', [{ title: '지문 확인', body: '내용', category: '일반' }], MINJI);
  const rBoard = call('글 쓴 뒤 자동 갱신', 'apiRefresh', [Object.assign({}, rAll.ver, { board: p2.ver.board, minutes: del.minutesVer.after })], MINJI);
  ok(p2.board.length === 41 && p2.more.board.n === 3 && !rBoard.board && !rBoard.minutes, '저장 결과도 최근 것만 + 지문 → 다음 자동 갱신 때 다시 받지 않음');
}

/* ---------- 예전 [예산과목]만 있는 스프레드시트: 목록 시트가 없을 때만 그걸로 목록을 만든다 ---------- */
{
  const rt2 = createRuntime({ code, owner: ADMIN });
  rt2.exec('initialize', [], { user: ADMIN });
  const lists = rt2.exec(c => {
    const ss = c.SpreadsheetApp.getActive();
    ss.deleteSheet(ss.getSheetByName('코스트센터')); ss.deleteSheet(ss.getSheetByName('계정과목'));
    const sh = ss.insertSheet('예산과목');
    sh.getRange(1, 1, 1, 3).setValues([['코스트', '계정코드', '계정과목']]);
    sh.getRange(2, 1, 2, 3).setValues([['1100', '52100', '복리후생비'], ['1100', '52300', '채용비']]);
    return c.readBudgetLists_(ss);
  }, [], { user: ADMIN });
  ok(lists.result.costs.length === 1 && lists.result.costs[0].code === '1100' && lists.result.acctList.length === 2, '예전 [예산과목]으로 목록 만들기 (목록 시트가 없을 때)');
  const lists2 = rt2.exec(c => { const ss = c.SpreadsheetApp.getActive(); c.writeBudgetList_(ss, '코스트센터', ['코드', '이름'], [['9900', '']]); c.writeBudgetList_(ss, '계정과목', ['계정코드', '계정과목'], [['1', '가']]); return c.readBudgetLists_(ss); }, [], { user: ADMIN });
  ok(lists2.result.costs[0].code === '9900' && lists2.metrics.sheetReads === 2, '목록 시트가 있으면 예전 시트는 읽지 않음 (시트 읽기 2번)');
}

/* ---------- 알림 메일 설정 ---------- */
const mp = call('알림 메일 설정', 'apiSaveMailPrefs', [['remind'], ['junho@company.co.kr', 'jh@naver.com'], ['jh@naver.com']], JUNHO);
ok(mp.mail.off[0] === 'remind' && mp.mail.to.length === 2, '알림 메일 설정 저장');
const admin = call('관리 화면', 'apiAdminData', [false], ADMIN, { measure: true });
ok(admin.mailPrefs.find(x => x.name === '이준호').off[0] === 'remind', '관리자: 팀원 알림 설정 보기');
expectError('apiAdminData', [false], MINJI, /관리자만/, '관리자 화면은 관리자만');

/* ---------- 내 메모 ---------- */
call('메모 저장', 'apiSaveMemo', ['2026-12-01', '면접 평가표 취합'], MINJI);
const memo = call('메모 불러오기', 'apiMemos', [], MINJI);
ok(memo.memos['2026-12-01'] === '면접 평가표 취합', '내 메모');
const memoOther = call('남의 메모', 'apiMemos', [], JUNHO);
ok(!memoOther.memos['2026-12-01'], '메모는 본인 것만');

/* ---------- 대시보드 꾸미기 ---------- */
const dp = call('대시보드 저장', 'apiSaveDash', [{ order: ['memo', 'upcoming', 'BAD ID!'], hide: ['board'], size: { memo: 12, upcoming: 13, 'k-off': 5, board: 8 }, h: { memo: 4, board: 20, todo: 1 } }], MINJI);
ok(dp.order.join() === 'memo,upcoming' && dp.hide[0] === 'board' && dp.size.memo === 12 && !('upcoming' in dp.size) && !('k-off' in dp.size) && dp.size.board === 8 && dp.h.memo === 4 && !('board' in dp.h) && !('todo' in dp.h), '대시보드 설정 저장 (이상한 값은 버림)');
ok(call('대시보드 다시 열기', 'apiBootstrap', [], MINJI).dash.order[0] === 'memo', '첫 화면에 내 대시보드 설정');
ok(call('남의 대시보드', 'apiBootstrap', [], JUNHO).dash === null, '대시보드 설정은 사람마다');
call('대시보드 처음으로', 'apiSaveDash', [null], MINJI);
ok(call('대시보드 처음으로 확인', 'apiBootstrap', [], MINJI).dash === null, '대시보드 처음 상태로');

/* ---------- 매시간 자동 실행 · 주간보고 ---------- */
call('보고서 새로고침', 'generateReport', [], ADMIN);
const rep = rt.ss.getSheetByName('주간보고');
const repText = rep._data.map(r => (r || []).join('|')).join('\n');
ok(/김민지/.test(repText) && /연말정산 안내문 작성/.test(repText), '주간보고 시트에 업무');
ok(/인사 현황/.test(repText), '주간보고 아래 인사현황 표');
call('매시간 (목 13:00, 마감 전 알림)', 'hourlyCheck', [], ADMIN, { now: new Date(2026, 11, 3, 13, 0), measure: true });
const reminded = rt.state.mails.filter(m => /작성 요청/.test(m.subject)).map(m => m.to);
ok(reminded.length >= 1 && reminded.indexOf('jh@naver.com') < 0 && reminded.indexOf('junho@company.co.kr') < 0, '미작성 알림 (끈 사람 제외)');
/* ---------- 캐시를 낮 동안 늘 채워 두기 ---------- */
{
  const ttl = rt.state.docCache.ttl;
  ok(ttl.get('ctx') === 7200 && ttl.get('menus') === 7200 && ttl.get('owner') === 21600 && [...ttl.keys()].some(k => /^members:/.test(k) && ttl.get(k) === 7200) && ttl.get('minutes') === 7200,
    '매시간: 첫 화면 캐시(설정·팀원·메뉴 권한·주간업무·회의록)를 2시간 담아 둠');
  // 30분이 지나 설정·메뉴 캐시가 비었다고 치고 → 매시간 실행이 다시 채운다 → 첫 화면은 시트를 읽지 않는다
  ['ctx', 'menus', 'owner'].forEach(k => rt.state.docCache.delete(k));
  rt.exec('hourlyCheck', [], { user: ADMIN, now: new Date(2026, 11, 3, 13, 30) });
  ok(rt.state.docCache.has('ctx') && rt.state.docCache.has('menus') && rt.state.docCache.has('owner'), '매시간: 비어 있던 설정·메뉴 권한·소유자 캐시를 다시 채움');
  const warmBoot = rt.exec('apiBootstrap', [], { user: MINJI, now: new Date(2026, 11, 3, 13, 40) });
  ok(warmBoot.metrics.sheetReads === 0, '매시간 실행 뒤 첫 화면: 시트를 한 번도 안 읽음 (' + warmBoot.metrics.sheetReads + ')');
}
call('매시간 (목 15:00, 마감 후)', 'hourlyCheck', [], ADMIN, { now: new Date(2026, 11, 3, 15, 0) });
ok(rt.state.mails.some(m => /취합 완료/.test(m.subject) && m.to === LEADER), '팀장에게 취합 완료 메일');
call('매시간 (밤 3시)', 'hourlyCheck', [], ADMIN, { now: new Date(2026, 11, 4, 3, 0), measure: true });
call('월 7시 (화요일 회의 전이라 그대로)', 'weeklyStart', [], ADMIN, { now: new Date(2026, 11, 7, 7, 0) });
const monView = call('월요일 화면', 'apiBootstrap', [], MINJI, { now: new Date(2026, 11, 7, 9, 0) });
ok(monView.week.key === '2026-11-30', '화요일 회의까지는 지난주 주간보고가 그대로');
ok(monView.hr && Array.isArray(monView.hr.thisWeek) && monView.hr.thisWeek.every(x => !x.start || x.start < '2026-12-07'), '인사현황도 같은 주차 기준 (월·화는 11/30 주가 금주)');
call('화 23시 (아직 그대로)', 'hourlyCheck', [], ADMIN, { now: new Date(2026, 11, 8, 23, 0) });
ok(call('화요일 밤 화면', 'apiBootstrap', [], MINJI, { now: new Date(2026, 11, 8, 23, 30) }).week.key === '2026-11-30', '화요일 밤까지 지난주');
const minBefore = call('목요일 회의록 확인', 'apiBootstrap', [], MINJI, { now: new Date(2026, 11, 8, 23, 30) }).minutes;
ok(minBefore.some(m => m.date === '2026-12-08' && m.editor === '자동 이월'), '회의(12/1)가 지나면 다음 회의(12/8) 회의록을 매시간 점검에서 미리 만든다');
call('수 6시 (회의 다음 날 주차 넘기기)', 'hourlyCheck', [], ADMIN, { now: new Date(2026, 11, 9, 6, 0) });
const next = call('새 주 첫 화면', 'apiBootstrap', [], MINJI, { now: new Date(2026, 11, 9, 9, 0) });
ok(next.week.key === '2026-12-07', '회의 다음 날(수) 아침 새 주차로 넘어감');
ok(next.members.find(m => m.name === '김민지').thisWeek.some(t => t.task === '1월 업무'), '미리 쓴 내용이 금주로');

/* ---------- 회의록 주간 이월 ---------- */
const nm = (next.minutes || []).find(m => m.date === '2026-12-15');
ok(nm && nm.items.length === 1 && nm.items[0].content === '공고' && nm.items[0].status === '진행중', '다음 회의 회의록 자동 생성 (같은 요일, 이미 지난 회의면 다음 주, 완료 항목은 빼고 이월)');
ok(nm && nm.place === '회의실' && nm.attendees === '오세진, 김민지' && nm.editor === '자동 이월', '일시·장소·참석자 이어받음');
const again = rt.exec(c => c.carryMinutes_(c.getContext()), [], { user: ADMIN });
ok(again.result === null, '그 주 회의록이 있으면 다시 만들지 않음');

/* ---------- 지난 주간보고 (보관_ 시트) ---------- */
ok((next.pastWeeks || []).some(w => w.key === '2026-11-30' && /11월/.test(w.label)), '지난 주간보고 목록에 지난주');
const past = call('지난 주간보고', 'apiPastReport', ['2026-11-30'], JUNHO, { measure: true });
const pm = past.members.find(m => m.name === '김민지');
ok(pm && pm.thisWeek[0].task === '연말정산 안내문 작성' && pm.thisWeek[0].bold === true, '지난 보고: 업무와 중요 표시(굵게)');
ok(pm.thisWeek.length === 2 && pm.thisWeek[1].bold === false, '지난 보고: 중요 아닌 업무는 보통 글씨');
ok(pm.done === true && past.members.find(m => m.name === '이준호').done === false, '지난 보고: 작성완료 여부');
ok(/12\/4/.test(pm.note), '지난 보고: 휴무계획/특이사항');
ok(past.thisLabel && past.nextLabel && /주간업무/.test(past.title), '지난 보고: 주차 제목');
ok(past.hr.groups.some(g => g.category === '입사' && g.items.some(x => x.a && /홍길동/.test(x.a.target))), '지난 보고: 인사현황 표');
call('지난 주간보고 (캐시)', 'apiPastReport', ['2026-11-30'], MINJI, { measure: true });
expectError('apiPastReport', ['2020-01-06'], JUNHO, /보관된 주간보고가 없습니다/, '보관본이 없는 주');

/* ---------- 연차 현황 ---------- */
const ls = call('연차 현황 (팀장)', 'apiLeaveStats', [2026], LEADER, { measure: true });
const lr = name => ls.rows.find(r => r.name === name);
ok(ls.canEdit && ls.rows.length >= 4, '팀장은 전체를 본다');
ok(lr('김민지').used === 1 && lr('김민지').full === 1, '김민지: 연차 1일');
ok(lr('이준호').used === 0.5 && lr('이준호').half === 1, '이준호: 오전반차 0.5일');
ok(lr('정하은').used === 1 && lr('정하은').other['기타'] === 1, '정하은: 연차 1일 + 기타 1일 (기타는 연차에서 빼지 않음)');
ok(lr('김민지').granted === null && lr('김민지').remain === null, '부여 일수가 없으면 남은 연차는 비움');
const lsMine = call('연차 현황 (팀원)', 'apiLeaveStats', [2026], MINJI);
ok(lsMine.rows.length === 1 && lsMine.rows[0].name === '김민지' && !lsMine.canEdit, '팀원은 본인 것만');
expectError('apiSaveLeaveGrants', [2026, [{ name: '김민지', days: 15 }]], MINJI, /팀장·관리자만/, '팀원은 부여 일수를 못 넣음');
expectError('apiSaveLeaveGrants', [2026, [{ name: '김민지', days: 'abc' }]], LEADER, /0~100/, '부여 일수 숫자 검사');
const lsSaved = call('부여 일수 저장', 'apiSaveLeaveGrants', [2026, [{ name: '김민지', days: 15 }, { name: '이준호', days: '16.5' }]], LEADER);
ok(lsSaved.rows.find(r => r.name === '김민지').remain === 14, '남은 연차 = 부여 - 사용');
ok(lsSaved.rows.find(r => r.name === '이준호').remain === 16, '반차는 0.5일로 뺀다');
const lsMine2 = call('연차 현황 (팀원, 부여 후)', 'apiLeaveStats', [2026], MINJI);
ok(lsMine2.rows[0].granted === 15 && lsMine2.rows[0].remain === 14, '팀원도 본인 부여·남은 연차를 본다');
call('부여 일수 지우기', 'apiSaveLeaveGrants', [2026, [{ name: '이준호', days: '' }]], ADMIN);
ok(call('연차 현황 (관리자)', 'apiLeaveStats', [2026], ADMIN).rows.find(r => r.name === '이준호').granted === null, '부여 일수를 비우면 지워진다');

/* ---------- 결과 ---------- */
console.log(`\n${passes} 통과, ${fails} 실패`);
console.log('\n호출 수 (캐시 / 속성 / 시트읽기 / 시트쓰기 / 캘린더읽기 / 잠금)');
metricsRows.forEach(([label, m]) => console.log(`  ${label.padEnd(26)} ${String(m.cacheCalls).padStart(3)} / ${String(m.propCalls).padStart(3)} / ${String(m.sheetReads).padStart(3)} / ${String(m.sheetWrites).padStart(3)} / ${String(m.calReads).padStart(3)} / ${m.locks}`));
process.exit(fails ? 1 : 0);
