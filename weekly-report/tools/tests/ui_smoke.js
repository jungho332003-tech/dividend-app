/**
 * 화면 점검 (데모 페이지, 가짜 서버): 사람마다 모든 메뉴·탭을 열고 주요 흐름을 눌러 본다. 스크립트 오류가 하나라도 나면 실패.
 * 실행 (weekly-report 폴더에서):
 *   python3 build.py && python3 tools/build_demo.py <폴더>
 *   NODE_PATH=$(npm root -g) node tools/tests/ui_smoke.js <폴더>/hr-app-test.html
 */
'use strict';
const { chromium } = require('playwright');

(async () => {
  const file = process.argv[2];
  if (!file) throw new Error('데모 파일 경로를 주세요.');
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1360, height: 900 } });
  const errors = [];
  page.on('pageerror', e => errors.push('pageerror: ' + e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push('console: ' + m.text()); });
  page.on('dialog', d => d.accept());
  let passes = 0, fails = 0;
  const ok = (cond, label) => { if (cond) passes++; else { fails++; console.log('  ✗ ' + label); } };
  const idle = () => page.waitForTimeout(250);

  await page.goto('file://' + file);
  await page.waitForFunction(() => typeof D !== 'undefined' && D && document.querySelector('#main').children.length);
  const users = await page.evaluate(() => MockApi.users());
  ok(users.length >= 3, '데모 사용자 목록');

  const asUser = async email => {
    await page.evaluate(e => { const sel = document.querySelector('#demoUser'); sel.value = e; sel.dispatchEvent(new Event('change')); }, email);
    await page.waitForFunction(e => typeof D !== 'undefined' && D && D.me.email === e, email);
    await idle();
  };

  // 1) 모든 사람 × 모든 메뉴 (주간업무보고는 탭까지)
  for (const u of users) {
    await asUser(u.email);
    const menus = await page.evaluate(() => D.me.menus);
    for (const m of menus) {
      await page.evaluate(k => go(k), m);
      await idle();
      const html = await page.evaluate(() => document.querySelector('#main').innerHTML.length);
      ok(html > 200, `${u.name}: ${m} 화면이 그려짐`);
      if (m === 'weekly') {
        for (const t of ['mine', 'pre', 'team', 'hr', 'min']) {
          await page.evaluate(t2 => setTab('weekly', t2), t);
          await page.waitForTimeout(80);
        }
      }
    }
  }

  // 2) 자동 갱신: 지문(D.ver)을 보내고, 안 바뀌었으면 지문만 온다
  await asUser(users.find(u => u.role === '팀원').email);
  const ver = await page.evaluate(() => D.ver);
  ok(ver && ver.members && ver.board, '첫 화면에 지문(ver)이 있음');
  const again = await page.evaluate(() => MockApi.apiRefresh(D.ver));
  ok(again.ver && !again.members && !again.board, '바뀐 게 없으면 데이터 없이 지문만');
  await page.evaluate(() => liveRefresh(true));
  await idle();

  // 3) 내 주간업무 저장 → 화면에 반영
  await page.evaluate(() => { go('weekly'); setTab('weekly', 'mine'); });
  await idle();
  const saveBtn = await page.$('#main button.primary');
  ok(!!saveBtn, '내 주간업무 저장 단추');

  // 4) 팀장: 팀 주간보고가 바로 보이고, 회의 모드·팀원 상세 창이 열린다
  const leader = users.find(u => u.role === '팀장');
  if (leader) {
    await asUser(leader.email);
    await page.evaluate(() => go('weekly'));
    await idle();
    ok(await page.evaluate(() => !!document.querySelector('#main table.report')), '팀장: 주간업무보고 → 팀 주간보고');
    await page.evaluate(() => openMeeting(0));
    await idle();
    ok(await page.evaluate(() => !document.querySelector('#meet').hidden && document.querySelector('#meet').innerHTML.length > 100), '회의 모드 열림');
    await page.keyboard.press('Escape');
    await page.evaluate(() => { if (typeof closeMeeting === 'function') closeMeeting(); else document.querySelector('#meet').hidden = true; });
    await page.evaluate(() => showMember(D.members[0].name));
    await idle();
    ok(await page.evaluate(() => !document.querySelector('#scrim').hidden), '팀원 상세 창 열림');
    await page.keyboard.press('Escape');
    await idle();
    ok(await page.evaluate(() => document.querySelector('#scrim').hidden), 'Esc 로 창 닫힘');
  }

  // 5) 일정: [새로고침] 이 휴가 맞추기를 바로(force) 부른다
  await asUser(users[0].email);
  if (await page.evaluate(() => D.me.menus.indexOf('calendar') >= 0)) {
    await page.evaluate(() => go('calendar'));
    await page.waitForTimeout(600);
    const forced = await page.evaluate(() => new Promise(res => {
      const orig = MockApi.apiSyncLeaves;
      MockApi.apiSyncLeaves = function (force) { MockApi.apiSyncLeaves = orig; res(force === true); return orig.apply(this, arguments); };
      calRefresh();
      setTimeout(() => res('not-called'), 3000);
    }));
    ok(forced === true, '일정 [새로고침] → apiSyncLeaves(force=true)');
  }

  // 7) 대시보드 내 할 일: 최근 회의록에서 담당이 나이고 끝나지 않은 일만
  const minji = users.find(u => u.name === '김민지');
  await asUser(minji.email);
  await page.evaluate(() => go('dash'));
  await idle();
  const todo = await page.evaluate(() => {
    const panel = [...document.querySelectorAll('#main .panel')].find(p => /내 할 일/.test(p.textContent));
    return panel ? [...panel.querySelectorAll('.todo-row .t')].map(t => t.textContent) : null;
  });
  ok(todo && todo.length === 3, '내 할 일: 김민지 담당 3건 (완료 항목 빼고)' + (todo ? ` [${todo.join(' | ')}]` : ''));
  ok(todo && todo.some(t => /KPI 목표/.test(t)) && !todo.some(t => /임원 KPI 지급/.test(t)), '여러 명 담당도 포함, 완료는 뺌');
  await page.click('#main .todo-row');
  await idle();
  ok(await page.evaluate(() => page === 'weekly' && weeklyTab === 'min'), '내 할 일을 누르면 회의록으로');

  // 8) 지난 주간보고: 주차를 고르면 보관본(읽기 전용)이 보이고, 이번 주로 돌아온다
  await page.evaluate(() => { go('weekly'); setTab('weekly', 'team'); });
  await idle();
  ok(await page.evaluate(() => !!document.querySelector('#main .week-pick')), '팀 주간보고에 주차 고르기');
  await page.selectOption('#main .week-pick', '2026-09-14');
  await page.waitForFunction(() => /지난 주간보고/.test(document.querySelector('#main h1').textContent) && document.querySelector('#main table.report.team tbody tr'));
  const pastInfo = await page.evaluate(() => ({
    rows: document.querySelectorAll('#main table.report.team tbody tr').length,
    bold: document.querySelectorAll('#main table.report.team td.task.b').length,
    hr: document.querySelectorAll('#main table.report.hr tbody tr').length,
    banner: !!document.querySelector('#main .past-banner'),
  }));
  ok(pastInfo.rows >= 11 && pastInfo.bold >= 1 && pastInfo.banner, '지난 주간보고 표 (중요 업무 굵게, 보관본 안내)');
  ok(pastInfo.hr >= 1, '지난 주간보고 인사현황 표');
  await page.evaluate(() => pickWeek(''));
  await idle();
  ok(await page.evaluate(() => /팀 주간보고/.test(document.querySelector('#main h1').textContent)), '이번 주로 돌아옴');
  // 9) 팀 주간보고 머리: 인쇄·시트에서 열기·굵은 글씨 안내 없음, 미작성자 알림은 팀장만 (제목 옆 작은 단추)
  ok(await page.evaluate(() => !/인쇄|시트에서 열기|☆ 체크/.test(document.querySelector('#main').textContent) && !/미작성자 알림/.test(document.querySelector('#main .head').textContent)), '팀원: 인쇄·시트·☆ 안내·미작성자 알림 없음');
  if (leader) {
    await asUser(leader.email);
    await page.evaluate(() => { go('weekly'); setTab('weekly', 'team'); });
    await idle();
    ok(await page.evaluate(() => !!document.querySelector('#main .head h1 button.small') && /미작성자 알림/.test(document.querySelector('#main .head h1').textContent)), '팀장: 제목 옆 작은 미작성자 알림 단추');
    await asUser(minji.email);
  }

  // 10) 통합 검색: Ctrl+K → 낱말 → 묶음별 결과 → 누르면 그 글로
  await page.evaluate(() => go('dash'));
  await idle();
  await page.keyboard.press('Control+k');
  await idle();
  ok(await page.evaluate(() => !!document.querySelector('#searchIn') && document.activeElement.id === 'searchIn'), 'Ctrl+K 로 검색 창');
  await page.fill('#searchIn', '연말정산');
  await idle();
  const groups = await page.evaluate(() => [...document.querySelectorAll('#searchOut .s-group h4')].map(h => h.textContent.trim()));
  ok(groups.length >= 1 && groups.some(g => /이번 주 업무/.test(g)), '검색 결과 묶음: ' + groups.join(', '));
  ok(await page.evaluate(() => document.querySelectorAll('#searchOut mark').length > 0), '찾은 낱말 강조');
  await page.fill('#searchIn', '경조사 신청서');
  await idle();
  ok(await page.evaluate(() => /회사 기준/.test(document.querySelector('#searchOut').textContent)), '여러 낱말 (첨부 이름까지) 검색');
  await page.click('#searchOut .s-hit');
  await idle();
  ok(await page.evaluate(() => page === 'rules' && document.querySelector('#scrim').hidden && !!document.querySelector('#main .rule-body')), '검색 결과를 누르면 그 기준이 펼쳐짐');
  await page.keyboard.press('/');
  await idle();
  await page.fill('#searchIn', '없는낱말zz');
  await idle();
  ok(await page.evaluate(() => /해당하는 내용이 없습니다/.test(document.querySelector('#searchOut').textContent)), '결과 없음 안내');
  await page.keyboard.press('Escape');

  // 11) 연차 현황: 팀원은 본인 것만, 팀장은 전체 + 부여 일수 저장
  await page.evaluate(() => go('calendar'));
  await page.waitForTimeout(500);
  await page.evaluate(() => openLeaveStats());
  await page.waitForFunction(() => document.querySelector('#lvBox .lv-kpis'));
  const mineLv = await page.evaluate(() => [...document.querySelectorAll('#lvBox .lv-kpis b')].map(b => b.textContent));
  ok(mineLv.length === 3 && mineLv[0] === '15', '팀원: 본인 부여·사용·남음 ' + mineLv.join('/'));
  await page.keyboard.press('Escape');
  if (leader) {
    await asUser(leader.email);
    await page.evaluate(() => go('calendar'));
    await page.waitForTimeout(500);
    await page.evaluate(() => openLeaveStats());
    await page.waitForFunction(() => document.querySelector('#lvBox table.lv-table tbody tr'));
    const nRows = await page.evaluate(() => document.querySelectorAll('#lvBox table.lv-table tbody tr').length);
    ok(nRows >= 10, '팀장: 전체 팀원 연차 표');
    await page.click('#lvBox .lv-name');
    await idle();
    ok(await page.evaluate(() => !!document.querySelector('#lvBox .lv-detail .lv-items li')), '이름을 누르면 휴가 내역');
    await page.fill('#lvBox input.lv-in[data-name="임채원"]', '15');
    await page.click('#lvSave');
    await page.waitForFunction(() => { const tr = [...document.querySelectorAll('#lvBox tbody tr')].find(t => /임채원/.test(t.textContent)); return tr && /14\.5/.test(tr.textContent); });
    ok(true, '부여 일수 저장 → 남은 연차 14.5');
    await page.keyboard.press('Escape');
  }

  // 12) 회의록 붙여넣기: 여러 형태를 읽고, 창에서 확인 → 편집 화면 → 저장
  await asUser(minji.email);
  const parsed = await page.evaluate(() => {
    const run = (h, t) => { const r = mpParse(h || '', t || ''); return { mode: r.mode, head: r.head, items: mpItems(r) }; };
    return {
      tsv: run('', '구분\t세부\t내용\t담당\t기한\t진행상태\n공유사항\t사업계획\t인건비 계획\t\t-\t진행중\n\t\t사업계획 예산\t민지\t09/30 (수)\t진행 중\n\t평가/보상\tKPI 목표\t김민지, 이준호\t10/02\t완료\n'),
      html: run('<table><tr><td>일 시</td><td>2026. 9. 28.(월) 13:30~15:00</td><td>장 소</td><td>10층</td></tr><tr><td>참석자</td><td colspan="3">오세진, 김민지</td></tr></table><table><tr><th colspan="2">구분</th><th>내용</th><th>담당</th><th>기한</th><th>상태</th></tr><tr><td rowspan="2">공유</td><td rowspan="2">계획</td><td>A 업무</td><td>민지</td><td>10/2</td><td>예정</td></tr><tr><td>B 업무</td><td>이준호</td><td>-</td><td>완료</td></tr><tr><td colspan="2">기타</td><td>C 업무</td><td>최도윤</td><td>12월 중</td><td>보류</td></tr></table>', 'x'),
      memo: run('', '주간회의 (9/28 월 13:30, 10층 1번 회의실)\n참석: 오세진, 김민지\n■ 사업계획\n- 인건비 계획 수립 (김민지, ~10/10) 진행중\n- 생산성 분석 → 이준호 / 10월 중\n■ 채용\n1) 공채\n- 가이드 작성 (담당: 정하은, 기한: 10/12)\n- 면접관 교육 [완료]\n'),
      num: run('', '9/28 주간회의\n1. 평가/보상\n - KPI 목표 설정 : 김민지, 이준호 / 10/2\n2. 노사\n - 보고자료 보완 완료\n'),
    };
  });
  const it = (r, i) => r.items[i] || {};
  ok(parsed.tsv.mode === 'grid' && parsed.tsv.items.length === 3 && it(parsed.tsv, 1).cat === '공유사항' && it(parsed.tsv, 1).sub === '사업계획' && it(parsed.tsv, 2).sub === '평가/보상', '붙여넣기(엑셀 표): 합친 칸은 위 구분·세부를 이어 씀');
  ok(it(parsed.tsv, 1).owner === '김민지' && it(parsed.tsv, 1).due === '2026-09-30' && it(parsed.tsv, 1).status === '진행중' && it(parsed.tsv, 0).due === '', '붙여넣기(엑셀 표): 담당 이름·기한 날짜·진행상태 맞춤');
  ok(parsed.html.head.date === '2026-09-28' && parsed.html.head.time === '13:30~15:00' && parsed.html.head.place === '10층' && parsed.html.head.attendees === '오세진, 김민지', '붙여넣기(워드 표): 일시·장소·참석자');
  ok(parsed.html.items.length === 3 && it(parsed.html, 1).sub === '계획' && it(parsed.html, 2).cat === '기타' && it(parsed.html, 2).sub === '' && it(parsed.html, 2).status === '보류' && it(parsed.html, 0).status === '진행예정', '붙여넣기(워드 표): 세로·가로로 합친 칸');
  ok(parsed.memo.mode === 'text' && parsed.memo.head.date === '2026-09-28' && parsed.memo.head.place === '10층 1번 회의실' && parsed.memo.items.length === 4, '붙여넣기(메모 글): 제목 줄의 일자·장소, 항목 4개');
  ok(it(parsed.memo, 0).owner === '김민지' && it(parsed.memo, 0).due === '2026-10-10' && it(parsed.memo, 1).owner === '이준호' && it(parsed.memo, 1).due === '10월 중' && it(parsed.memo, 2).sub === '공채' && it(parsed.memo, 2).owner === '정하은' && it(parsed.memo, 2).due === '2026-10-12' && it(parsed.memo, 3).status === '완료', '붙여넣기(메모 글): 괄호·화살표·담당:·기한:·[완료]');
  ok(parsed.num.items.length === 2 && it(parsed.num, 0).cat === '평가/보상' && it(parsed.num, 0).owner === '김민지, 이준호' && it(parsed.num, 0).due === '2026-10-02' && it(parsed.num, 1).status === '완료' && it(parsed.num, 1).content === '보고자료 보완', '붙여넣기(번호 목록)');
  // 이 화면의 회의록을 그대로 복사해도 같은 항목으로
  await page.evaluate(() => { go('weekly'); setTab('weekly', 'min'); });
  await idle();
  const round = await page.evaluate(() => { const el = document.querySelector('.min-side'); const r = mpParse(el.outerHTML, el.innerText); const a = mpItems(r), b = minCur().items; return a.length === b.length && a.every((x, i) => x.content === b[i].content && x.cat === b[i].cat && x.sub === b[i].sub && x.status === b[i].status); });
  ok(round, '붙여넣기: 이 앱의 회의록을 복사하면 항목이 그대로');
  // 창: 붙여넣기 → 미리 보기 → 열 맞추기 바꾸기 → 편집 화면 → 저장
  const before = await page.evaluate(() => D.minutes.length);
  await page.click('#main .min-actions button:has-text("붙여넣기")');
  await idle();
  const paste = (html, text, sel) => page.evaluate(([h, t, s]) => { const dt = new DataTransfer(); if (h) dt.setData('text/html', h); dt.setData('text/plain', t); document.querySelector(s).dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true })); }, [html, text, sel]);
  await paste('', '일시\t2026-09-29 10:00\n구분\t내용\t담당\t기한\n채용\t면접 일정 조율\t정하은\t10/5\n\t합격자 안내\t정하은\t10/7\n', '#mpIn');
  await idle();
  ok(await page.evaluate(() => document.querySelectorAll('#mpOut .mp-prev tbody tr').length === 2 && /09\/29/.test(document.querySelector('#mpOut .mp-sum').textContent)), '붙여넣기 창: 미리 보기 2줄, 일자 9/29');
  ok(await page.evaluate(() => !document.querySelector('#mpOut .mp-map') && !document.querySelector('#mpOut .mp-h')), '붙여넣기 창: 일자·참석자 칸과 열 맞추기는 숨김');
  await page.click('#mpEdit');
  await idle();
  ok(await page.evaluate(() => !!minDraft && minDraft.items.length === 2 && minDraft.items[1].cat === '채용' && minDraft.date === '2026-09-29' && !!document.querySelector('#main table.m-edit')), '편집 화면으로 가져옴');
  // 편집 표 칸에 엑셀 여러 칸 붙여넣기 → 그 자리에 항목으로
  await paste('', '노사\t노동청 보고자료 보완\t이준호\t10/8\t진행중\n', 'table.m-edit textarea[data-i="1"]');
  await idle();
  ok(await page.evaluate(() => minDraft.items.length === 3 && minDraft.items[2].cat === '노사' && minDraft.items[2].owner === '이준호'), '편집 표에 엑셀 한 줄 붙여넣기 → 항목 추가');
  await page.click('#minSave');
  await page.waitForTimeout(1600);
  ok(await page.evaluate(n => D.minutes.length === n + 1 && D.minutes.some(m => m.date === '2026-09-29' && m.items.length === 3), before), '저장 → 회의록 목록에 들어감');
  // 바로 저장 (일자를 못 찾으면 넣으라고 한다)
  await page.click('#main .min-actions button:has-text("붙여넣기")');
  await idle();
  await paste('', '- 연말 워크숍 장소 섭외 (최도윤)\n- 송년회 일정 공지\n', '#mpIn');
  await idle();
  await page.click('#mpSave');
  await page.waitForTimeout(1600);
  ok(await page.evaluate(() => D.minutes.some(m => m.date === '2026-09-28' && m.items.length === 2 && m.items[0].owner === '최도윤')), '바로 저장: 일자가 없으면 오늘로 저장');

  // 13) 회의록 보기에서 두 번 눌러 고치기 (예시 회의록 9/28)
  await page.evaluate(() => { minSel = '1'; go('weekly'); setTab('weekly', 'min'); });
  await idle();
  await page.dblclick('table.minutes.dbl-edit tbody tr[data-i="1"] td.m-content');
  await idle();
  ok(await page.evaluate(() => !!document.querySelector('#miForm') && document.querySelector('#miContent').value === minCur().items[1].content), '두 번 누르면 항목 고치기 창');
  await page.fill('#miContent', '27년 인사팀 사업계획 예산 (수정)');
  await page.fill('#miDue', '20261015');
  await page.selectOption('#miStatus', '완료');
  await page.click('#miForm button[type="submit"]');
  await page.waitForTimeout(1600);
  ok(await page.evaluate(() => { const x = minCur().items[1]; return x.content === '27년 인사팀 사업계획 예산 (수정)' && x.due === '2026-10-15' && x.status === '완료'; }), '항목 고쳐서 저장 (기한 날짜·진행상태)');
  await page.dblclick('table.minutes.dbl-edit tbody td.m-sub');
  await idle();
  const span = await page.evaluate(() => Number(document.querySelector('table.minutes.dbl-edit tbody td.m-sub').dataset.span));
  await page.fill('#mgVal', '사업계획(26)');
  await page.click('#mgForm button[type="submit"]');
  await page.waitForTimeout(1600);
  ok(await page.evaluate(n => minCur().items.filter(x => x.sub === '사업계획(26)').length === n, span), '합쳐진 세부 칸: 묶음 이름 한꺼번에 바꾸기');
  const cnt = await page.evaluate(() => minCur().items.length);
  await page.dblclick('table.minutes.dbl-edit tbody tr[data-i="0"] td.m-content');
  await idle();
  await page.click('#miDel');
  await page.waitForTimeout(1600);
  ok(await page.evaluate(n => minCur().items.length === n - 1, cnt), '항목 삭제');

  // 14) 회의 모드 회의록: 주간보고 표 모양, 두 번 눌러 고치기, 표로 고치기 ↔ 보기
  await page.evaluate(() => { minSel = '1'; openMeeting(D.members.length + 1); });
  await idle();
  ok(await page.evaluate(() => !!document.querySelector('#meet table.mm-view td.m-cat') && !document.querySelector('#meet .mm-in')), '회의 모드 회의록: 표 모양 보기 (구분 칸 합침)');
  await page.dblclick('#meet table.mm-view tbody tr[data-i="2"] td.task');
  await idle();
  ok(await page.evaluate(() => !document.querySelector('#scrim').hidden && !!document.querySelector('#miForm')), '회의 모드에서 두 번 누르면 고치기 창');
  await page.fill('#miContent', '생산성 분석 (회의 중 수정)');
  await page.click('#miForm button[type="submit"]');
  await page.waitForTimeout(1600);
  ok(await page.evaluate(() => /회의 중 수정/.test(document.querySelector('#meet table.mm-view').textContent) && minCur().items[2].content === '생산성 분석 (회의 중 수정)'), '고친 내용이 회의 모드 표에 바로 보임');
  await page.click('#meet button:has-text("표로 고치기")');
  await idle();
  ok(await page.evaluate(() => !!document.querySelector('#meet .mm-table .mm-in')), '표로 고치기 → 입력 칸');
  await page.click('#meet button:has-text("보기로")');
  await idle();
  ok(await page.evaluate(() => !!document.querySelector('#meet table.mm-view')), '보기로 돌아옴');
  await page.evaluate(() => closeMeeting());

  // 15) 휴대폰 회의 모드: 옆에 띄우기 없음, 회의록은 카드, 카드를 누르면 고치기 창
  await page.setViewportSize({ width: 390, height: 844 });
  await page.evaluate(() => { meetSplit = true; minSel = '1'; openMeeting(0); });
  await idle();
  ok(await page.evaluate(() => !document.querySelector('#meet .meet-body.split') && getComputedStyle(document.querySelector('#meet .meet-split-btn')).display === 'none'), '휴대폰 회의 모드: 회의록 옆에 띄우기 꺼짐');
  ok(await page.evaluate(() => document.querySelectorAll('#meetSwipe > .meet-pane').length === 3 && !!document.querySelector('#meetSwipe .meet-pane:nth-child(2) .mm-cards') && !!document.querySelector('#meetSwipe .meet-pane:nth-child(3) .meet-hr .mcards') && [...document.querySelectorAll('#meet .meet-seg button')].map(b => b.textContent).join('/') === '주간업무/회의록/인사현황'), '휴대폰 회의 모드: 주간업무 / 회의록 / 인사현황 세 칸');
  await page.evaluate(() => { const el = document.querySelector('#meetSwipe'); el.scrollLeft = el.clientWidth; });
  await page.waitForTimeout(300);
  ok(await page.evaluate(() => meetPane === 1 && document.querySelector('#meet .meet-seg button.on').textContent === '회의록'), '옆으로 밀면 회의록으로 넘어가고 위 탭도 바뀜');
  await page.evaluate(() => meetGo(1));
  await idle();
  ok(await page.evaluate(() => meetPane === 0 && document.querySelector('#meetSwipe').scrollLeft === 0), '다른 사람으로 넘기면 개인 업무부터');
  await page.evaluate(() => meetPaneGo(2));
  await page.waitForTimeout(700);
  ok(await page.evaluate(() => meetPane === 2 && document.querySelector('#meet .meet-seg button.on').textContent === '인사현황'), '위 탭을 누르면 인사현황 칸으로');
  await page.evaluate(() => meetGo(D.members.length + 1));
  await idle();
  ok(await page.evaluate(() => { const c = document.querySelector('#meet .mm-cards'); const t = document.querySelector('#meet .min-tbl'); return c && getComputedStyle(c).display !== 'none' && getComputedStyle(t).display === 'none' && c.querySelectorAll('.mc-item').length === minCur().items.length; }), '휴대폰 회의록: 카드로 보임 (표 숨김)');
  ok(await page.evaluate(() => document.querySelector('#meet').scrollWidth <= window.innerWidth), '휴대폰 회의 모드: 옆으로 넘치지 않음');
  await page.click('#meet .mm-cards .mc-item >> nth=1');
  await idle();
  ok(await page.evaluate(() => !document.querySelector('#scrim').hidden && !!document.querySelector('#miForm')), '휴대폰 회의록: 카드를 누르면 고치기 창');
  await page.evaluate(() => { closeModal(); meetGo(D.members.length); });
  await idle();
  ok(await page.evaluate(() => getComputedStyle(document.querySelector('#meet .meet-hr .mcards')).display !== 'none'), '휴대폰 회의 모드 인사현황: 카드로 보임');
  await page.evaluate(() => closeMeeting());
  await page.setViewportSize({ width: 1360, height: 900 });

  // 17) 내 주간업무: 목록 화면 → 주차를 누르면 입력(보기) 화면
  await page.evaluate(() => { go('weekly'); setTab('weekly', 'my'); });
  await idle();
  ok(await page.evaluate(() => { const l = [...document.querySelectorAll('.wk-rows .wk-row')]; return l.length === 2 + (D.pastWeeks || []).length && /이번 주/.test(l[0].textContent) && /다음 주/.test(l[1].textContent) && !document.querySelector('#main textarea') && ![...document.querySelectorAll('.subtabs button')].some(b => /미리 쓰기/.test(b.textContent)); }), '내 주간업무: 목록 화면 (입력칸 없음, 미리 쓰기 탭은 목록으로)');
  await page.click('.wk-rows .wk-row >> nth=0');
  await idle();
  ok(await page.evaluate(() => weeklyTab === 'mine' && !!document.querySelector('#saveMine') && !!document.querySelector('.wk-back')), '목록에서 이번 주 → 입력 화면');
  await page.click('.wk-back button');
  await idle();
  await page.click('.wk-rows .wk-row >> nth=1');
  await idle();
  ok(await page.evaluate(() => weeklyTab === 'pre' && !!document.querySelector('#savePre')), '목록에서 다음 주 미리 쓰기');
  await page.evaluate(() => history.back()); await page.waitForTimeout(250);
  ok(await page.evaluate(() => weeklyTab === 'my' && !!document.querySelector('.wk-rows')), '뒤로가기: 입력 화면 → 목록');
  await page.click('.wk-rows .wk-row >> nth=2');
  await page.waitForTimeout(800);
  ok(await page.evaluate(() => weeklyTab === 'past' && !!document.querySelector('.past-mine .msec li') && !document.querySelector('#main input.field-in, #main textarea')), '목록에서 지난주: 내 업무만 읽기 전용');
  await page.evaluate(() => setTab('weekly', 'my'));
  await idle();
  ok(await page.evaluate(() => !document.querySelector('.wk-rows .wk-row-sub, .wk-rows .wk-row-prev') && !/금주 \d+건/.test(document.querySelector('.wk-rows').textContent)), '목록에 건수·미리보기 줄 없음');

  // 18) 휴대폰: 이름 → 화면 모드, 달력 날짜 → 일정 팝업
  await page.setViewportSize({ width: 390, height: 844 });
  await page.evaluate(() => go('calendar'));
  await page.waitForTimeout(700);
  ok(await page.evaluate(() => !document.querySelector('.cal-side')), '휴대폰 달력: 아래 상세 칸 없음');
  await page.click('.cal-day:not(.out) >> nth=10');
  await idle();
  ok(await page.evaluate(() => !document.querySelector('#scrim').hidden && !!document.querySelector('#modal .day-pop') && !!document.querySelector('#modal .add-day')), '휴대폰 달력: 날짜를 누르면 일정 팝업');
  await page.evaluate(() => closeModal());
  await page.click('.top-user');
  await idle();
  ok(await page.evaluate(() => document.querySelectorAll('#modal .theme-opt').length === 3), '휴대폰: 이름을 누르면 화면 모드 고르기');
  ok(await page.evaluate(() => document.documentElement.getAttribute('data-theme') === 'light' && document.querySelector('#modal .theme-opt.on').textContent.includes('밝은 모드')), '기본은 밝은 모드');
  await page.click('#modal .theme-opt >> nth=1');
  ok(await page.evaluate(() => document.documentElement.getAttribute('data-theme') === 'dark' && localStorage.getItem('theme') === 'dark' && getComputedStyle(document.body).backgroundColor !== 'rgb(244, 246, 251)'), '다크 모드 선택 → 바로 적용·저장');
  await page.click('#modal .theme-opt >> nth=2');
  ok(await page.evaluate(() => !document.documentElement.hasAttribute('data-theme') && localStorage.getItem('theme') === 'auto'), '자동 선택 (휴대폰 설정 따라)');
  await page.click('#modal .theme-opt >> nth=0');
  ok(await page.evaluate(() => document.documentElement.getAttribute('data-theme') === 'light' && getComputedStyle(document.body).backgroundColor === 'rgb(244, 246, 251)'), '밝은 모드로 되돌림');
  await page.evaluate(() => closeModal());
  await page.setViewportSize({ width: 1360, height: 900 });
  await page.evaluate(() => go('dash'));

  // 19) 대시보드 설정: 화면에서 바로 (끌어서 위치, − + 너비, × 숨기기)
  await page.evaluate(() => go('dash'));
  await idle();
  const dashIds = () => page.evaluate(() => [...document.querySelectorAll('#dgrid > .dcell')].map(c => c.dataset.id + ':' + c.style.getPropertyValue('--span')));
  const dashBefore = await dashIds();
  await page.click('button:has-text("대시보드 설정")');
  await idle();
  ok(await page.evaluate(() => !!dashEdit && document.querySelectorAll('#dgrid .dedit .dh').length === document.querySelectorAll('#dgrid .dcell').length && !document.querySelector('#scrim:not([hidden])')), '대시보드 설정: 창 없이 화면에서 편집');
  // 메모 칸을 맨 앞(첫 요약 숫자 위)으로 끌기
  const hMemo = await page.$('#dgrid .dcell[data-id="memo"] .dh');
  const first = await page.$('#dgrid .dcell:first-child');
  const hb = await hMemo.boundingBox(), fb = await first.boundingBox();
  await page.mouse.move(hb.x + hb.width / 2, hb.y + hb.height / 2);
  await page.mouse.down();
  await page.mouse.move(fb.x + 10, fb.y + fb.height / 2, { steps: 8 });
  await page.mouse.up();
  ok(await page.evaluate(() => document.querySelector('#dgrid .dcell').dataset.id === 'memo' && dashEdit.order[0] === 'memo'), '끌어서 메모 칸을 맨 앞으로');
  await page.evaluate(() => { dashEdit.size.memo = 12; render(); });
  ok(await page.evaluate(() => document.querySelector('#dgrid .dcell[data-id="memo"]').style.getPropertyValue('--span') === '12'), '너비 전체로');
  // 오른쪽 테두리 끌어 너비 조절: 줄 왼쪽에 있는 1/2 칸을 오른쪽 끝까지
  const rsId = await page.evaluate(() => { const g = document.querySelector('#dgrid').getBoundingClientRect(); const c = [...document.querySelectorAll('#dgrid .dcell')].find(x => x.style.getPropertyValue('--span') === '6' && Math.abs(x.getBoundingClientRect().left - g.left) < 4); return c.dataset.id; });
  const rsEl = await page.$(`#dgrid .dcell[data-id="${rsId}"] .drs`);
  await rsEl.scrollIntoViewIfNeeded();
  const rs = await rsEl.boundingBox();
  const gb = await (await page.$('#dgrid')).boundingBox();
  await page.mouse.move(rs.x + rs.width / 2, rs.y + rs.height / 2);
  await page.mouse.down();
  await page.mouse.move(gb.x + gb.width + 40, rs.y + rs.height / 2, { steps: 10 });
  await page.mouse.up();
  ok(await page.evaluate(id => dashEdit.size[id] === 12 && !document.querySelector('.dsz'), rsId), '테두리를 끌어 너비 조절 (끝까지 → 전체)');
  await page.mouse.move(gb.x + 5, 5);
  // 아래 테두리를 끌어 높이 조절 (칸 단위)
  const bEl = await page.$(`#dgrid .dcell[data-id="${rsId}"] .drs-b`);
  await bEl.scrollIntoViewIfNeeded();
  const bb = await bEl.boundingBox();
  await page.mouse.move(bb.x + bb.width / 2, bb.y + bb.height / 2);
  await page.mouse.down();
  await page.mouse.move(bb.x + bb.width / 2, bb.y + bb.height / 2 - 170, { steps: 8 });
  await page.mouse.up();
  ok(await page.evaluate(id => { const r = dashEdit.h[id]; const c = document.querySelector(`#dgrid .dcell[data-id="${id}"]`); const gap = parseFloat(getComputedStyle(c.parentNode).rowGap); return r === 3 && Math.abs(c.getBoundingClientRect().height - (r * 64 + (r - 1) * gap)) < 2; }, rsId), '아래 테두리를 끌어 높이 조절 (5칸 → 3칸)');
  // 크기별 내용 맞춤: 3칸이면 간단히, 요약 숫자 1칸이면 한 줄
  await page.evaluate(id => { dashEdit.h[id] = 2; dashEdit.h['k-report'] = 4; render(); }, rsId);
  ok(await page.evaluate(id => document.querySelector(`#dgrid .dcell[data-id="${id}"]`).classList.contains('tiny') && document.querySelector('#dgrid .dcell[data-id="k-report"]').classList.contains('k-big'), rsId), '크기별 내용 맞춤 (낮은 칸은 간단히)');
  await page.dblclick(`#dgrid .dcell[data-id="${rsId}"] .drs-b`);
  ok(await page.evaluate(id => !dashEdit.h[id] && document.querySelector(`#dgrid .dcell[data-id="${id}"]`).style.getPropertyValue('--rows') === '5', rsId), '아래 테두리 두 번 → 기본 높이');
  await page.click('#dgrid .dcell[data-id="upcoming"] .dx');
  ok(await page.evaluate(() => !document.querySelector('#dgrid .dcell[data-id="upcoming"]') && /다가오는 일정/.test(document.querySelector('.dtray').textContent)), '× 로 숨기면 숨긴 칸 목록에');
  await page.click('button:has-text("저장")');
  await page.waitForTimeout(400);
  ok(await page.evaluate(() => !dashEdit && !document.querySelector('#upcoming') && document.querySelector('#dgrid .dcell').dataset.id === 'memo' && D.dash.size.memo === 12), '저장 → 편집 끝, 설정 그대로');
  await page.click('button:has-text("대시보드 설정")');
  await page.click('.dtray button');
  ok(await page.evaluate(() => !!document.querySelector('#dgrid .dcell[data-id="upcoming"]')), '숨긴 칸 다시 보이기');
  await page.evaluate(() => dashReset());
  await page.waitForTimeout(400);
  ok(JSON.stringify(await dashIds()) === JSON.stringify(dashBefore), '처음 상태로 되돌림');

  // 20) 회사 기준: 팀원도 등록·수정 (삭제 단추는 팀장·관리자만)
  await page.evaluate(() => { go('rules'); });
  await idle();
  ok(await page.evaluate(() => !D.me.isLeader && !D.me.isAdmin && [...document.querySelectorAll('#main button')].some(b => /기준 등록/.test(b.textContent))), '팀원: [기준 등록] 단추 보임');
  await page.evaluate(() => { openRule = D.rules[0].id; render(); });
  ok(await page.evaluate(() => [...document.querySelectorAll('#main .rule button')].some(b => b.textContent.trim() === '수정') && ![...document.querySelectorAll('#main .rule button')].some(b => b.textContent.trim() === '삭제')), '팀원: 수정은 되고 삭제 단추는 없음');
  await page.evaluate(() => go('dash'));

  // 21) 관리자: 다른 팀원 주간업무 대신 작성
  await asUser('sejin.oh@example.com');
  await page.evaluate(() => { go('weekly'); setTab('weekly', 'my'); });
  await idle();
  ok(await page.evaluate(() => !!document.querySelector('.as-pick select') && !!weeklyAs), '관리자: 작성자 고르기 (작성 대상이 아니면 첫 팀원부터)');
  const proxyName = await page.evaluate(() => D.members[1].name);
  await page.selectOption('.as-pick select', proxyName);
  await idle();
  await page.click('.wk-rows .wk-row >> nth=0');
  await idle();
  ok(await page.evaluate(n => !!document.querySelector('.as-banner') && document.querySelector('.as-banner').textContent.includes(n) && !!document.querySelector('#saveMine'), proxyName), '대신 작성 화면 (안내 띠)');
  await page.evaluate(() => { const t = document.querySelector('#list-thisWeek textarea.task-in'); t.value = '대신 쓴 업무 (예시)'; t.dispatchEvent(new Event('input', { bubbles: true })); });
  await page.click('#saveMine');
  await page.waitForTimeout(1500);
  ok(await page.evaluate(n => D.members.find(m => m.name === n).thisWeek[0].task === '대신 쓴 업무 (예시)', proxyName), '대신 작성 저장 → 그 팀원 주간업무에 반영');
  await asUser(minji.email);
  await page.evaluate(() => go('dash'));

  // 22) 화요일 회의 전(월·화)에도 아직 넘기지 않은 주차가 "이번 주" (수~화가 한 주), 지난 주간업무는 주차만
  await page.evaluate(() => { D.__wk = D.week.key; D.week.key = '2026-09-21'; go('weekly'); setTab('weekly', 'my'); });
  await idle();
  ok(await page.evaluate(() => [...document.querySelectorAll('.wk-rows')[0].querySelectorAll('.wk-row b')].map(b => b.textContent).join('/') === '이번 주/다음 주'), '회의 전(월·화)도 이번 주 · 다음 주');
  await page.evaluate(() => { D.week.key = D.__wk; setTab('weekly', 'my'); });
  await idle();
  ok(await page.evaluate(() => { const b = [...document.querySelectorAll('.wk-rows')[1].querySelectorAll('.wk-row b')].map(x => x.textContent); return b.length && b.every(t => /월 \d주/.test(t) && !/지난/.test(t)); }), '지난 주간업무: "지난주" 없이 주차만');
  await page.evaluate(() => go('dash'));

  // 23) 편성 예산 없음: 예산 설정은 목록만, 신청 창에 현재예산 표시 없음
  await asUser('sejin.oh@example.com');
  await page.evaluate(() => { go('budget'); setTab('budget', 'setup'); });
  await idle();
  ok(await page.evaluate(() => !/편성/.test(document.querySelector('#main').textContent) && /코스트센터/.test(document.querySelector('#main').textContent)), '예산 설정: 편성 예산 없이 코스트센터·계정과목 목록만');
  await page.evaluate(() => { setTab('budget', 'list'); openBudgetForm(); });
  await idle();
  ok(await page.evaluate(() => !/현재예산/.test(document.querySelector('#modal').textContent) && document.querySelectorAll('#bFrom option').length > 1), '예산전용 신청: 현재예산 표시 없이 목록에서 고르기');
  await page.evaluate(() => closeModal());
  await asUser(minji.email);
  await page.evaluate(() => go('dash'));

  // 24) 회의록 수정: 체크박스로 한 번에 지우기, 버튼 순서(붙여넣기·삭제·저장·취소)
  await page.evaluate(() => { minSel = '1'; go('weekly'); setTab('weekly', 'min'); minEdit(false); });
  await idle();
  ok(await page.evaluate(() => [...document.querySelectorAll('#main .head-actions button')].map(b => b.textContent.trim()).join('/') === '붙여넣기/삭제/저장/취소'), '회의록 수정 버튼 순서: 붙여넣기·삭제·저장·취소');
  const n0 = await page.evaluate(() => minDraft.items.length);
  await page.click('#main .m-sel[data-i="0"]');
  await page.click('#main .m-sel[data-i="1"]');
  ok(await page.evaluate(() => !document.querySelector('#mBulkDel').disabled && /\(2\)/.test(document.querySelector('#mBulkDel').textContent)), '체크하면 [선택 항목 삭제 (2)]');
  await page.click('#mBulkDel');
  ok(await page.evaluate(n => minDraft.items.length === n - 2 && !minDraft.items.some(x => x._chk), n0), '선택 항목 한 번에 삭제');
  await page.click('#mSelAll');
  ok(await page.evaluate(() => minDraft.items.every(x => x._chk)), '머리줄 체크: 모두 선택');
  await page.evaluate(() => { minDraft = null; setTab('weekly', 'mine'); });
  await idle();
  ok(await page.evaluate(() => !document.querySelector('#main .head p')), '이번 주 주간업무: 주차·마감 문구 없음');
  await page.evaluate(() => go('dash'));

  // 25) 회의록: 장소·참석자 안 보임 (보기·수정·회의 모드)
  await page.evaluate(() => { minSel = '1'; go('weekly'); setTab('weekly', 'min'); });
  await idle();
  ok(await page.evaluate(() => !/장 소|참석자/.test(document.querySelector('.min-side').textContent)), '회의록 보기: 장소·참석자 없음');
  await page.evaluate(() => minEdit(false));
  await idle();
  ok(await page.evaluate(() => !document.querySelector('.m-top[data-f="place"], .m-top[data-f="attendees"]')), '회의록 수정: 장소·참석자 칸 없음');
  await page.evaluate(() => { minDraft = null; openMeeting(D.members.length + 1); });
  await idle();
  ok(await page.evaluate(() => !/장소|참석자/.test(document.querySelector('#meet .mm-info').textContent)), '회의 모드 회의록: 장소·참석자 없음');
  await page.evaluate(() => closeMeeting());
  await page.evaluate(() => go('dash'));

  // 26) 게시판·회사 기준: 저장을 기다리지 않고 바로 반영 (실패하면 되돌리고 쓴 내용 그대로 창을 다시 연다)
  await page.evaluate(() => { MockApi.delay.apiAddPost = 1500; MockApi.delay.apiSaveRule = 1500; MockApi.delay.apiDeletePost = 1500; MockApi.delay.apiDeleteRule = 1500; go('board'); openPostForm(); });
  await idle();
  await page.fill('#pTitle', '바로 보이는 글 (예시)');
  await page.fill('#pBody', '서버 응답 전에 목록에 보여야 합니다.');
  await page.click('#pOk');
  await page.waitForTimeout(100);
  ok(await page.evaluate(() => document.querySelector('#scrim').hidden && D.board.some(p => p.pending && p.title === '바로 보이는 글 (예시)') && /등록 중/.test(document.querySelector('.post.pending').textContent)), '글 등록: 창이 바로 닫히고 목록에 "등록 중…"으로 보임');
  await page.waitForTimeout(1700);
  const postId = await page.evaluate(() => { const p = D.board.find(x => x.title === '바로 보이는 글 (예시)'); return p && !p.pending && /^\d+$/.test(p.id) && !document.querySelector('.post.pending') ? p.id : null; });
  ok(!!postId, '글 등록: 서버 응답 뒤 진짜 번호로 바뀜');
  await page.evaluate(() => { window.__addPost = MockApi.apiAddPost; MockApi.apiAddPost = () => { throw new Error('시트 오류 (예시)'); }; openPostForm(); });
  await idle();
  await page.fill('#pTitle', '실패할 글 (예시)');
  await page.fill('#pBody', '내용은 남아야 합니다.');
  await page.click('#pOk');
  await page.waitForTimeout(1800);
  ok(await page.evaluate(() => !document.querySelector('#scrim').hidden && document.querySelector('#pTitle').value === '실패할 글 (예시)' && document.querySelector('#pBody').value === '내용은 남아야 합니다.' && /시트 오류/.test(document.querySelector('#pErr').textContent) && !D.board.some(p => p.pending)), '글 등록 실패: 목록에서 빠지고 쓴 내용 그대로 창이 다시 열림');
  await page.evaluate(() => { MockApi.apiAddPost = window.__addPost; closeModal(); });
  await page.evaluate(id => { openPost = id; render(); deletePost(id); }, postId);
  await idle();
  await page.click('#askOk');
  await page.waitForTimeout(100);
  ok(await page.evaluate(id => document.querySelector('#scrim').hidden && !D.board.some(p => p.id === id) && !document.querySelector(`.post[data-post="${id}"]`), postId), '글 삭제: 바로 목록에서 빠짐');
  await page.waitForTimeout(1700);
  ok(await page.evaluate(id => !D.board.some(p => p.id === id) && !MockApi.apiBootstrap().board.some(p => p.id === id), postId), '글 삭제: 서버에서도 지워짐');

  await page.evaluate(() => { go('rules'); openRuleForm(); });
  await idle();
  await page.fill('#rTitle', '바로 보이는 기준 (예시)');
  await page.fill('#rBody', '기준 내용');
  await page.click('#rOk');
  await page.waitForTimeout(100);
  ok(await page.evaluate(() => document.querySelector('#scrim').hidden && /^tmp-/.test(openRule) && D.rules.some(r => r.pending && r.id === openRule) && /저장 중/.test(document.querySelector('.rule.pending').textContent) && !document.querySelector('.rule.pending .rule-body button')), '기준 등록: 바로 목록에 펼쳐져 보임 (저장 중엔 수정 단추 없음)');
  await page.waitForTimeout(1700);
  const ruleId = await page.evaluate(() => { const r = D.rules.find(x => x.title === '바로 보이는 기준 (예시)'); return r && !r.pending && openRule === r.id && /^\d+$/.test(r.id) ? r.id : null; });
  ok(!!ruleId, '기준 등록: 서버 응답 뒤 진짜 번호로, 펼친 채 그대로');
  await page.evaluate(id => { window.__saveRule = MockApi.apiSaveRule; MockApi.apiSaveRule = () => { throw new Error('저장 실패 (예시)'); }; openRuleForm(id); }, ruleId);
  await idle();
  await page.fill('#rTitle', '고친 제목 (예시)');
  await page.fill('#rNote', '제목 수정');
  await page.click('#rOk');
  await page.waitForTimeout(100);
  ok(await page.evaluate(id => D.rules.find(r => r.id === id).title === '고친 제목 (예시)', ruleId), '기준 수정: 바로 반영');
  await page.waitForTimeout(1700);
  ok(await page.evaluate(id => !document.querySelector('#scrim').hidden && document.querySelector('#rTitle').value === '고친 제목 (예시)' && document.querySelector('#rNote').value === '제목 수정' && /저장 실패/.test(document.querySelector('#rErr').textContent) && D.rules.find(r => r.id === id).title === '바로 보이는 기준 (예시)' && !D.rules.some(r => r.pending), ruleId), '기준 수정 실패: 원래대로 되돌리고 고친 내용 그대로 창이 다시 열림');
  await page.evaluate(() => { MockApi.apiSaveRule = window.__saveRule; closeModal(); });
  await page.evaluate(() => { for (const k of ['apiAddPost', 'apiSaveRule', 'apiDeletePost', 'apiDeleteRule']) delete MockApi.delay[k]; go('dash'); });
  await idle();

  // 27) 서버 캐시가 비어 데이터 없이 온 첫 화면: 같은 계정의 마지막 화면을 먼저(읽기만), 최신 데이터가 오면 바꿔 그림
  await page.evaluate(() => snapSave());
  ok(await page.evaluate(e => { const ks = Object.keys(localStorage).filter(k => k.indexOf('snap:') === 0); return ks.length === 1 && ks[0] === 'snap:' + e; }, minji.email), '마지막 화면 보관: 지금 계정 것 하나만');
  await page.evaluate(() => {
    MockApi.delay.apiBootstrap = 1500;
    MockApi.apiAddPost({ category: '일반', title: '새로 올라온 글 (예시)', body: '다른 사람이 쓴 글', link: '' });
    window.__WHO__ = D.me.email; D = null; page = 'board'; load();
  });
  await page.waitForTimeout(150);
  ok(await page.evaluate(() => stale && !document.querySelector('#staleBar').hidden && document.querySelector('#main').classList.contains('stale') && D && !D.board.some(p => p.title === '새로 올라온 글 (예시)') && !!document.querySelector('#main .post')), '첫 화면: 마지막으로 본 화면을 바로 보여줌 (불러오는 중 표시)');
  await page.click('#main .head-actions button');
  ok(await page.evaluate(() => document.querySelector('#scrim').hidden && /불러오는 중/.test(document.querySelector('#toast').textContent)), '마지막 화면에서는 눌러도 아무것도 안 함 (안내만)');
  await page.waitForTimeout(1700);
  ok(await page.evaluate(() => !stale && document.querySelector('#staleBar').hidden && !document.querySelector('#main').classList.contains('stale') && D.board.some(p => p.title === '새로 올라온 글 (예시)') && !!document.querySelector('#main .post')), '최신 데이터가 오면 바꿔 그림');
  await page.waitForTimeout(3300);
  ok(await page.evaluate(e => JSON.parse(localStorage.getItem('snap:' + e)).d.board.some(p => p.title === '새로 올라온 글 (예시)'), minji.email), '마지막 화면 보관도 새 내용으로');
  // 불러오기 실패: 마지막 화면은 그대로, [다시 시도]
  await page.evaluate(() => { window.__boot = MockApi.apiBootstrap; MockApi.apiBootstrap = () => { throw new Error('서버 오류 (예시)'); }; D = null; load(); });
  await page.waitForTimeout(1700);
  ok(await page.evaluate(() => stale && /불러오지 못했습니다/.test(document.querySelector('#staleBar').textContent) && !!document.querySelector('#staleBar button')), '불러오기 실패: 마지막 화면 유지 + 다시 시도 단추');
  await page.evaluate(() => { MockApi.apiBootstrap = window.__boot; MockApi.delay.apiBootstrap = 200; });
  await page.click('#staleBar button');
  await page.waitForTimeout(500);
  ok(await page.evaluate(() => !stale && document.querySelector('#staleBar').hidden), '다시 시도 → 최신 데이터');
  // 다른 계정이면 보관한 화면을 쓰지 않는다
  await page.evaluate(() => { window.__WHO__ = 'someone.else@example.com'; D = null; load(); });
  ok(await page.evaluate(() => !stale && D === null), '다른 계정: 마지막 화면을 보여주지 않음');
  await page.waitForTimeout(400);
  await page.evaluate(() => { window.__WHO__ = ''; delete MockApi.delay.apiBootstrap; go('dash'); });
  await idle();

  // 28) 첫 화면에는 최근 것만 (회의록·게시판·예산): [더 보기]·검색·이전 달에서 전체를 받아 합친다
  await page.evaluate(() => {
    MockApi.TRIM = { minutes: 1, board: 1, budgetMonths: 1 };
    MockApi.apiSaveMinutes({ date: '2026-08-31', time: '', vision: '', items: [{ cat: '지난', sub: '', content: '오래된 회의 안건 (예시)', owner: '', due: '', status: '완료' }] });
    MockApi.apiSaveMinutes({ date: '2026-09-14', time: '', vision: '', items: [{ cat: '지난', sub: '', content: '조금 지난 안건 (예시)', owner: '', due: '', status: '진행중' }] });
    window.__full = MockApi.apiBootstrap(true);
  });
  await page.evaluate(() => load());
  await page.waitForTimeout(400);
  const full = await page.evaluate(() => ({ min: __full.minutes.length, board: __full.board.length, pinned: __full.board.filter(p => p.pinned).length, budget: __full.budget.requests.length }));
  ok(await page.evaluate(f => D.minutes.length === 1 && D.more.minutes.n === f.min - 1 && D.board.length === f.pinned + 1 && D.more.board.n === f.board - f.pinned - 1 && D.more.budget.cut === '2026-09' && D.more.budget.months['2026-08'] >= 1, full), '첫 화면: 최근 것만 + 덜 받은 개수');
  await page.evaluate(() => { go('weekly'); setTab('weekly', 'min'); });
  await idle();
  ok(await page.evaluate(f => new RegExp(`회의록\\s*${f.min}`).test(document.querySelector('.tabs, [role=tablist]').textContent) && /이전 회의록 \d+개 더 보기/.test(document.querySelector('.min-list').textContent), full), '회의록: 전체 개수 표시 + [이전 회의록 더 보기]');
  await page.evaluate(() => openSearch());
  await page.fill('#searchIn', '오래된 회의 안건');
  await page.waitForTimeout(600);
  ok(await page.evaluate(() => loadedAll.minutes && loadedAll.board && /오래된 회의 안건/.test(document.querySelector('#searchOut').textContent) && !/찾는 중/.test(document.querySelector('#searchOut').textContent)), '검색: 이전 회의록·글까지 받아서 찾음');
  await page.evaluate(() => closeModal());
  await page.waitForTimeout(450); // 창이 닫힌 뒤 다시 그린다
  ok(await page.evaluate(f => D.minutes.length === f.min && !/더 보기/.test(document.querySelector('.min-list').textContent), full), '이전 회의록을 받으면 [더 보기] 사라짐');
  await page.evaluate(() => { go('board'); boardFilter = '자료'; render(); });
  await idle();
  ok(await page.evaluate(f => D.board.length === f.board && D.board.filter(p => p.category === '자료').length >= 2 && document.querySelectorAll('#main .post').length === D.board.filter(p => p.category === '자료').length && !document.querySelector('#main .more-row'), full), '게시판: 받아 둔 이전 글까지 보임 (더 보기 없음)');
  await page.evaluate(() => { MockApi.apiAddPost({ category: '일반', title: '자동 갱신 새 글 (예시)', body: '내용', link: '' }); boardFilter = 'all'; liveAt = 0; liveRefresh(true); });
  await page.waitForTimeout(500);
  ok(await page.evaluate(f => D.board.length === f.board + 1 && D.board.some(p => p.title === '자동 갱신 새 글 (예시)'), full), '자동 갱신으로 최근 것만 와도 받아 둔 이전 글은 그대로');
  // 예산: 첫 화면에서 뺀 이전 달을 고르면 그때 받는다
  await page.evaluate(() => { go('budget'); setTab('budget', 'list'); setBudgetMonth('2026-08'); });
  ok(await page.evaluate(() => /이전 신청 내역을 불러오는 중/.test(document.querySelector('#main').textContent) || loadedAll.budget), '예산 이전 달: 불러오는 중 표시');
  await page.waitForTimeout(500);
  ok(await page.evaluate(() => loadedAll.budget && document.querySelectorAll('#main tbody tr').length >= 1 && !/불러오는 중|신청 내역이 없습니다/.test(document.querySelector('#main tbody').textContent)), '예산 이전 달: 받아서 보여줌');
  ok(await page.evaluate(f => D.budget.requests.length === f.budget, full), '예산: 전체 내역');
  await page.evaluate(() => { budgetMonth = null; });
  // 회의록 한 건 고치기: 한 건만 오고 지문도 맞춘다
  await page.evaluate(() => { const old = D.minutes.find(m => m.date === '2026-08-31'); minQuickSave(old.id, m => { m.items[0].content = '고친 지난 안건 (예시)'; }, '고쳤습니다.'); });
  await page.waitForTimeout(1500);
  ok(await page.evaluate(f => D.minutes.length === f.min && D.minutes.find(m => m.date === '2026-08-31').items[0].content === '고친 지난 안건 (예시)' && D.ver.minutes === MockApi.apiBootstrap(true).ver.minutes, full), '회의록 고치기: 한 건만 받아 고치고 지문 맞춤');
  // 이전 것 불러오기가 실패해도 다시 그릴 때마다 또 부르지 않는다 (30초 동안)
  await page.evaluate(() => {
    window.__olderCalls = 0; window.__older = MockApi.apiOlder;
    MockApi.apiOlder = () => { window.__olderCalls++; throw new Error('불러오기 실패 (예시)'); };
    load();
  });
  await page.waitForTimeout(400);
  await page.evaluate(() => { go('budget'); setTab('budget', 'list'); setBudgetMonth('all'); });
  await page.waitForTimeout(800);
  await page.evaluate(() => { render(); openSearch(); });
  await page.fill('#searchIn', '안건');
  await page.waitForTimeout(800);
  ok(await page.evaluate(() => window.__olderCalls === 3 && /불러오지 못했습니다/.test(document.querySelector('#main tbody').textContent)), '불러오기 실패: 목록마다 한 번만 부르고 안내 (반복 호출 없음)');
  await page.evaluate(() => { closeModal(); MockApi.apiOlder = window.__older; budgetMonth = null; MockApi.TRIM = { minutes: 12, board: 40, budgetMonths: 6 }; load(); });
  await page.waitForTimeout(400);
  await page.evaluate(() => go('dash'));
  await idle();

  // 29) 주간업무 쓰기: 손잡이를 끌거나 Alt+↑↓로 순서 바꾸기, 금주↔차주로 옮기기
  await asUser(minji.email);
  await page.evaluate(() => { draft = draftMine = null; go('weekly'); setTab('weekly', 'mine'); });
  await idle();
  const wTasks = k => page.evaluate(k => draft[k].map(x => x.task), k);
  const wShown = k => page.evaluate(k => [...document.querySelectorAll(`#list-${k} .item textarea.task-in`)].map(t => t.value), k);
  const wt0 = await wTasks('thisWeek'), wn0 = await wTasks('nextWeek');
  ok(wt0.length >= 3 && wn0.length >= 2 && await page.evaluate(() => document.querySelectorAll('#list-thisWeek .item .drag-h').length === draft.thisWeek.length), '업무마다 순서 바꾸기 손잡이');
  await page.click('#list-thisWeek .item:nth-child(1) textarea.task-in');
  await page.keyboard.press('Alt+ArrowDown');
  ok(JSON.stringify(await wTasks('thisWeek')) === JSON.stringify([wt0[1], wt0[0]].concat(wt0.slice(2))) && await page.evaluate(() => document.activeElement.dataset.i === '1' && document.activeElement.dataset.k === 'thisWeek'), 'Alt+↓: 한 칸 아래로 (쓰던 칸에 그대로)');
  await page.keyboard.press('Alt+ArrowUp');
  ok(JSON.stringify(await wTasks('thisWeek')) === JSON.stringify(wt0), 'Alt+↑: 다시 위로');
  const wlast = wt0.length - 1;
  await page.click(`#list-thisWeek .item:nth-child(${wlast + 1}) textarea.task-in`);
  await page.keyboard.press('Alt+ArrowDown');
  ok((await wTasks('nextWeek'))[0] === wt0[wlast] && (await wTasks('thisWeek')).length === wt0.length - 1 && await page.evaluate(() => document.activeElement.dataset.k === 'nextWeek' && document.activeElement.dataset.i === '0'), 'Alt+↓ (금주 맨 아래): 차주 맨 위로');
  await page.keyboard.press('Alt+ArrowUp');
  ok(JSON.stringify(await wTasks('thisWeek')) === JSON.stringify(wt0) && JSON.stringify(await wTasks('nextWeek')) === JSON.stringify(wn0), 'Alt+↑ (차주 맨 위): 금주 맨 아래로');
  // 마우스로 끌기: 첫 줄을 둘째 줄 아래로
  const dragItem = async (from, to, frac) => {
    const h = await (await page.$(from)).boundingBox(), r = await (await page.$(to)).boundingBox();
    await page.mouse.move(h.x + h.width / 2, h.y + h.height / 2);
    await page.mouse.down();
    await page.mouse.move(h.x + h.width / 2 + 2, r.y + r.height * frac, { steps: 10 });
    await page.mouse.move(r.x + 30, r.y + r.height * frac, { steps: 4 });
    await page.mouse.up();
    await page.waitForTimeout(100);
  };
  await dragItem('#list-thisWeek .item:nth-child(1) .drag-h', '#list-thisWeek .item:nth-child(2)', 0.8);
  ok(JSON.stringify(await wTasks('thisWeek')) === JSON.stringify([wt0[1], wt0[0]].concat(wt0.slice(2))) && JSON.stringify(await wShown('thisWeek')) === JSON.stringify(await wTasks('thisWeek')), '끌어서 순서 바꾸기');
  await dragItem('#list-thisWeek .item:nth-child(1) .drag-h', '#list-nextWeek .item:nth-child(2)', 0.2);
  ok((await wTasks('nextWeek'))[1] === wt0[1] && !(await wTasks('thisWeek')).includes(wt0[1]) && (await wTasks('nextWeek')).length === wn0.length + 1, '끌어서 차주로 옮기기');
  ok(await page.evaluate(() => !document.querySelector('.item.dragging') && !document.body.classList.contains('item-dragging')), '놓으면 끌기 표시 사라짐');
  // 빈 줄 하나뿐인 목록으로 옮기면 그 빈 줄은 빠진다
  await page.evaluate(() => { draft.nextWeek = [blank()]; redrawItems(['nextWeek']); });
  const wtw = await wTasks('thisWeek');
  await page.click('#list-thisWeek .item:nth-child(1) .drag-h'); // 손잡이를 누르면 ↑↓만으로 옮긴다
  ok(await page.evaluate(() => document.activeElement.classList.contains('drag-h')), '손잡이를 누르면 키보드로 옮길 수 있게 포커스');
  for (let i = 0; i < wtw.length; i++) await page.keyboard.press('ArrowDown');
  ok(JSON.stringify(await wTasks('nextWeek')) === JSON.stringify([wtw[0]]) && JSON.stringify(await wTasks('thisWeek')) === JSON.stringify(wtw.slice(1)), '빈 줄뿐인 목록으로 옮기면 빈 줄 대신 들어감');
  // 저장하면 그 순서대로
  const wantOrder = { thisWeek: (await wTasks('thisWeek')).filter(Boolean), nextWeek: (await wTasks('nextWeek')).filter(Boolean) };
  await page.click('#saveMine');
  await page.waitForTimeout(1500);
  ok(await page.evaluate(w => { const m = D.members.find(x => x.name === D.me.name); return JSON.stringify(m.thisWeek.map(x => x.task)) === JSON.stringify(w.thisWeek) && JSON.stringify(m.nextWeek.map(x => x.task)) === JSON.stringify(w.nextWeek); }, wantOrder), '저장: 바꾼 순서 그대로');
  await page.evaluate(() => go('dash'));
  await idle();

  // 30) 게시판: 글 수정(쓴 사람·팀장·관리자), 댓글 지우기
  await asUser(minji.email);
  const myPost = await page.evaluate(() => { const r = MockApi.apiAddPost({ category: '일반', title: '고칠 글 (예시)', body: '처음 내용', link: '' }); return r.savedId; });
  await page.evaluate(id => { load(); }, myPost);
  await page.waitForTimeout(400);
  await page.evaluate(id => { boardFilter = 'all'; openPost = id; go('board'); }, myPost);
  await idle();
  ok(await page.evaluate(id => /글 수정/.test(document.querySelector(`.post[data-post="${id}"]`).textContent), myPost), '내 글: [글 수정] 단추');
  ok(await page.evaluate(() => { openPost = '5'; render(); const el = document.querySelector('.post[data-post="5"]'); const cm = [...el.querySelectorAll('.cmt')]; return !/글 수정/.test(el.textContent) && cm.some(c => /윤수아/.test(c.textContent) && !c.querySelector('.cmt-del')) && cm.some(c => /김민지/.test(c.textContent) && c.querySelector('.cmt-del')); }), '남의 글: 수정 없음 · 남의 댓글은 지우기 없음, 내 댓글만 지우기');
  await page.evaluate(id => { MockApi.delay.apiUpdatePost = 1200; openPost = id; render(); }, myPost);
  await page.click(`.post[data-post="${myPost}"] .post-acts .btn:not(.danger)`);
  await idle();
  ok(await page.evaluate(() => /글 수정/.test(document.querySelector('#modal h3').textContent) && document.querySelector('#pTitle').value === '고칠 글 (예시)' && document.querySelector('#pOk').textContent.trim() === '저장'), '글 수정 창: 원래 내용이 채워짐');
  await page.fill('#pTitle', '고친 글 (예시)');
  await page.click('#pOk');
  await page.waitForTimeout(100);
  ok(await page.evaluate(id => document.querySelector('#scrim').hidden && D.board.find(p => p.id === id).title === '고친 글 (예시)' && /저장 중/.test(document.querySelector(`.post[data-post="${id}"]`).textContent), myPost), '글 수정: 바로 반영 (저장 중…)');
  await page.waitForTimeout(1400);
  ok(await page.evaluate(id => { const p = D.board.find(x => x.id === id); return p.title === '고친 글 (예시)' && !p.saving && /수정됨/.test(document.querySelector(`.post[data-post="${id}"]`).textContent); }, myPost), '글 수정: 저장 뒤 "수정됨"');
  await page.evaluate(() => { delete MockApi.delay.apiUpdatePost; });
  await page.fill('#cmtIn', '지울 댓글 (예시)');
  await page.click('.cmt-form button');
  await page.waitForTimeout(500);
  ok(await page.evaluate(id => !!document.querySelector(`.post[data-post="${id}"] .cmt-del`), myPost), '내 댓글: 지우기 단추 (저장된 뒤)');
  await page.click(`.post[data-post="${myPost}"] .cmt-del`);
  await page.click('#askOk');
  await page.waitForTimeout(400);
  ok(await page.evaluate(id => D.board.find(p => p.id === id).comments.length === 0 && !MockApi.apiBootstrap().board.find(p => p.id === id).comments.length, myPost), '댓글 지우기');
  await page.evaluate(() => go('dash'));
  await idle();

  // 31) 지난 주간보고로 회의 모드 (보관본, 보기만)
  await page.evaluate(() => { go('weekly'); setTab('weekly', 'team'); pickWeek(D.pastWeeks[0].key); });
  await page.waitForTimeout(500);
  await page.click('#main .head-actions button.primary');
  await idle();
  ok(await page.evaluate(() => { const r = pastData[pastKey], m = r.members[0]; return !document.querySelector('#meet').hidden && /지난 주간보고/.test(document.querySelector('.meet-title').textContent) && document.querySelectorAll('#meet .mp:not(.hr)').length === r.members.length && document.querySelector('#meet .meet-who h2').textContent === m.name && (!m.thisWeek.length || document.querySelector('#meet .wk-this li .t').textContent === m.thisWeek[0].task) && !document.querySelector('#meet li.markable'); }), '지난 주 회의 모드: 그 주 보관본 사람·업무 (굵게 표시하기 없음)');
  await page.evaluate(() => meetGo(pastData[pastKey].members.length));
  ok(await page.evaluate(() => !!document.querySelector('#meet .meet-hr table.report.hr')), '지난 주 회의 모드: 그 주 인사현황');
  await page.evaluate(() => closeMeeting());
  await page.evaluate(() => { pickWeek(''); openMeeting(0); });
  ok(await page.evaluate(() => !/지난 주간보고/.test(document.querySelector('.meet-title').textContent) && document.querySelectorAll('#meet .mp:not(.hr)').length === D.members.length), '닫고 다시 열면 이번 주');
  await page.evaluate(() => { closeMeeting(); setTab('weekly', 'my'); go('dash'); });
  await idle();

  // 16) 휴대폰 뒤로가기: 창부터 닫고, 이전 메뉴·탭으로
  const back = async () => { await page.evaluate(() => history.back()); await page.waitForTimeout(250); };
  await page.evaluate(() => { go('dash'); go('weekly'); setTab('weekly', 'team'); go('calendar'); });
  await idle();
  await back();
  ok(await page.evaluate(() => page === 'weekly' && weeklyTab === 'team'), '뒤로가기: 일정 → 팀 주간보고');
  await page.evaluate(() => openSearch());
  await idle();
  await back();
  ok(await page.evaluate(() => document.querySelector('#scrim').hidden && page === 'weekly'), '뒤로가기: 떠 있는 창만 닫힘');
  await page.evaluate(() => openMeeting(0));
  await idle();
  await back();
  ok(await page.evaluate(() => document.querySelector('#meet').hidden && page === 'weekly'), '뒤로가기: 회의 모드 닫힘');
  await back();
  ok(await page.evaluate(() => page === 'weekly' && weeklyTab !== 'team'), '뒤로가기: 이전 탭으로');
  await page.evaluate(() => go('dash'));

  // 6) 링크: http(s) 가 아니면 링크로 그리지 않는다
  const safe = await page.evaluate(() => [okUrl('https://a.com'), okUrl('http://a.com'), okUrl('javascript:alert(1)'), okUrl('data:text/html,1'), okUrl('')]);
  ok(JSON.stringify(safe) === JSON.stringify([true, true, false, false, false]), '링크 검사 okUrl');

  ok(errors.length === 0, '스크립트 오류 없음' + (errors.length ? ':\n    ' + errors.slice(0, 8).join('\n    ') : ''));
  console.log(`\n화면 점검: ${passes} 통과, ${fails} 실패`);
  await browser.close();
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
