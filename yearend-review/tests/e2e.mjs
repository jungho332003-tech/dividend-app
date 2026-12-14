// 실제 서버 코드(dist/Code.gs, 시뮬레이터) + 실제 붙여넣는 화면(dist/App.html)을 브라우저에서 함께 돌린다.
// 예시용 MockApi를 쓰지 않으므로 "실제 웹앱에서만 생기는" 화면 오류를 잡는다.
// 쓰는 법: python3 build.py && node tests/e2e.mjs
//   따로 만든(script.google.com) 프로젝트: STANDALONE=1 node tests/e2e.mjs
//   업데이트 재현: FROM=<예전 Code.gs 경로> node tests/e2e.mjs  (예전 코드로 설치·사용한 뒤 새 코드로 바꿔 싣고 확인)
import { chromium } from '/opt/node22/lib/node_modules/playwright/index.mjs';
import fs from 'fs';
import path from 'path';
import { createRequire } from 'module';
const require = createRequire(import.meta.url);
const here = path.dirname(new URL(import.meta.url).pathname);
const { makeEnv } = require('./gas_sim.js');

const { api, ss, state, swapCode, setStrict } = makeEnv({ codePath: process.env.FROM, standalone: !!process.env.STANDALONE });
if (process.env.FROM) setStrict(false); // 예전 코드는 시트 크기를 맞추지 않고 썼다 (새 코드로 바꾼 뒤 다시 켠다)
state.user = 'owner@x.com';
api.initialize();
const mem = ss.getSheetByName('담당자');
mem.getRange(2, 1, 5, 6).clearContent();
mem.getRange(2, 1, 3, 6).setValues([[1, '정해린', 'lead@x.com', '총괄', 'N', ''], [2, '김도현', 'kim@x.com', '응대담당', 'N', ''], [3, '최유나', 'choi@x.com', '2차검토', 'N', '']]);
state.user = 'lead@x.com';
api.apiImportPeople(Array.from({ length: 40 }, (_, i) => ({ empNo: String(9000 + i), name: '직원' + i, dept: '부서' + (i % 4), owner: i % 2 ? '김도현' : '', owner2: '최유나', note1: i % 3 ? '' : '메모 <b>태그</b> "따옴표" \'작은\' \\역슬래시' })));
api.apiAddLog('9001', '전화', '첫 통화');
api.apiSaveNotice({ category: '공지', title: '시험 공지', body: '본문 https://www.nts.go.kr/ 링크' });
if (process.env.FROM && !process.env.KEEP) { for (const u of ['lead@x.com', 'kim@x.com']) { state.user = u; api.apiBootstrap(); } swapCode(); setStrict(true); }

const users = process.argv.slice(2).length ? process.argv.slice(2) : ['owner@x.com', 'lead@x.com', 'kim@x.com', 'choi@x.com', 'nobody@x.com'];
const html = fs.readFileSync(path.join(here, '..', 'dist', 'App.html'), 'utf8');
const b = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium' });
let bad = 0;
for (const u of users) {
  state.user = u;
  api.doGet();
  // 실제 Apps Script 배포는 화면 스크립트 줄의 '//' 뒤를 주석처럼 지우는 경우가 있다 → 그렇게 지워도 화면이 떠야 한다
  const page = html.replace('<?!= boot ?>', () => state.lastTemplate.boot)
    .replace(/<script([^>]*)>([\s\S]*?)<\/script>/g, (m, attr, js) => `<script${attr}>` + js.split('\n').map(l => l.replace(/\/\/.*$/, '').replace(/\/\*.*$/, '')).join('\n') + '</script>');
  const file = path.join('/tmp', `e2e_${u.replace(/\W/g, '_')}.html`);
  fs.writeFileSync(file, page);
  const pg = await b.newPage({ viewport: { width: 1300, height: 900 } });
  const errs = [];
  pg.on('pageerror', e => errs.push(e.message));
  // google.script.run 흉내: 브라우저에서 부르면 Node의 시뮬레이터 서버 함수를 실행
  await pg.exposeFunction('__gas', (fn, args) => { state.user = u; try { return { ok: JSON.parse(JSON.stringify(api[fn](...args) ?? null)) }; } catch (e) { return { err: e.message }; } });
  await pg.addInitScript(() => {
    const mk = () => { let ok = () => {}, bad = () => {}; const p = new Proxy({}, { get: (t, k) => k === 'withSuccessHandler' ? f => { ok = f; return p; } : k === 'withFailureHandler' ? f => { bad = f; return p; } : (...a) => { window.__gas(k, a).then(r => r.err ? bad(new Error(r.err)) : ok(r.ok)); } }); return p; };
    window.google = { script: { get run() { return mk(); } } };
  });
  await pg.goto('file://' + file);
  await pg.waitForTimeout(1500);
  const main = (await pg.textContent('#main')).trim().slice(0, 60);
  const stuck = /불러오는 중/.test(main);
  // 페이지에 넣어 보낸 첫 화면 데이터를 바로 썼는지 (못 쓰면 서버에 한 번 더 묻느라 느리다)
  const bootUsed = await pg.evaluate(() => !!(window.__boot && window.__boot.ok));
  const toast = await pg.evaluate(() => { const t = document.getElementById('toast'); return t && !t.hidden ? t.textContent : ''; });
  // 화면 몇 곳 돌아보기
  let walk = '';
  if (!stuck) {
    for (const p of ['review', 'notice', 'rules', 'files', 'admin', 'dash']) {
      const ok = await pg.evaluate(p => { if (!can(p)) return 'skip'; go(p); return 'ok'; }, p).catch(e => 'ERR ' + e.message);
      await pg.waitForTimeout(p === 'admin' ? 600 : 100);
      walk += `${p}:${ok} `;
    }
  }
  const fail = stuck || errs.length || !bootUsed;
  if (fail) bad++;
  console.log(`${fail ? '✗' : '✓'} ${u.padEnd(14)} ${bootUsed ? '' : '[첫 화면 데이터 못 씀] '}main="${main}" ${toast ? 'toast="' + toast + '"' : ''} ${walk} ${errs.length ? 'errors=' + JSON.stringify(errs) : ''}`);
  await pg.close();
}
await b.close();
process.exitCode = bad ? 1 : 0;
