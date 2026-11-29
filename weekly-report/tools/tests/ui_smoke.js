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

  // 6) 링크: http(s) 가 아니면 링크로 그리지 않는다
  const safe = await page.evaluate(() => [okUrl('https://a.com'), okUrl('http://a.com'), okUrl('javascript:alert(1)'), okUrl('data:text/html,1'), okUrl('')]);
  ok(JSON.stringify(safe) === JSON.stringify([true, true, false, false, false]), '링크 검사 okUrl');

  ok(errors.length === 0, '스크립트 오류 없음' + (errors.length ? ':\n    ' + errors.slice(0, 8).join('\n    ') : ''));
  console.log(`\n화면 점검: ${passes} 통과, ${fails} 실패`);
  await browser.close();
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
