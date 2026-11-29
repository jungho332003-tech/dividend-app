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
  // 9) 인쇄 미리 보기 (지난 주) → 회의록은 이번 주만, Esc 로 닫기
  await page.evaluate(() => openPrint());
  await idle();
  ok(await page.evaluate(() => !document.querySelector('#printView').hidden && document.querySelectorAll('#printView .p-table tbody.p-mem').length >= 11), '인쇄 미리 보기 (사람마다 묶음)');
  await page.keyboard.press('Escape');
  ok(await page.evaluate(() => document.querySelector('#printView').hidden && !document.body.classList.contains('printing')), 'Esc 로 인쇄 미리 보기 닫힘');
  await page.evaluate(() => pickWeek(''));
  await idle();
  ok(await page.evaluate(() => /팀 주간보고/.test(document.querySelector('#main h1').textContent)), '이번 주로 돌아옴');
  await page.evaluate(() => openPrint());
  await idle();
  await page.click('#printView .print-bar label:nth-of-type(2) input');
  await idle();
  ok(await page.evaluate(() => /회의록/.test(document.querySelector('#printView .print-page').textContent) && document.querySelectorAll('#printView .p-table').length >= 4), '인쇄: 회의록 포함 선택');
  await page.evaluate(() => closePrint());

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

  // 6) 링크: http(s) 가 아니면 링크로 그리지 않는다
  const safe = await page.evaluate(() => [okUrl('https://a.com'), okUrl('http://a.com'), okUrl('javascript:alert(1)'), okUrl('data:text/html,1'), okUrl('')]);
  ok(JSON.stringify(safe) === JSON.stringify([true, true, false, false, false]), '링크 검사 okUrl');

  ok(errors.length === 0, '스크립트 오류 없음' + (errors.length ? ':\n    ' + errors.slice(0, 8).join('\n    ') : ''));
  console.log(`\n화면 점검: ${passes} 통과, ${fails} 실패`);
  await browser.close();
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
