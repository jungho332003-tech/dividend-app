// 서버 호출 비용 측정: python3 build.py 후 node tests/perf.js [대상자 수]
// 담당자 8명·대상자 N명·응대기록 300건 기준으로, 요청마다 시트·캐시·사용자 속성 호출 횟수를 센다.
const { makeEnv, OPS } = require('./gas_sim');
const N = Number(process.argv[2] || 2000);
const { api, ss, state, cacheStore } = makeEnv();
state.user = 'owner@x.com';
api.initialize();
const staff = ['김도현', '이수민', '박지호', '오세훈', '강민지', '최유나', '한서준', '정해린'];
const roles = ['응대담당', '응대담당', '응대담당', '응대담당', '응대담당', '2차검토', '2차검토', '총괄'];
const mem = ss.getSheetByName('담당자');
mem.getRange(2, 1, 5, 6).clearContent();
mem.getRange(2, 1, 8, 6).setValues(staff.map((n, i) => [i + 1, n, `u${i}@x.com`, roles[i], 'N', '']));
state.user = 'u7@x.com';
api.apiImportPeople(Array.from({ length: N }, (_, i) => ({ empNo: String(30000 + i), name: '직원' + i, dept: '부서' + (i % 9), owner: staff[i % 5], owner2: staff[5 + (i % 2)], ehr: i % 2 ? 'O' : '', note1: i % 3 ? '' : '부양가족 중복공제 확인 필요, 회신 대기' })));
for (let i = 0; i < 300; i++) api.apiAddLog(String(30000 + (i % N)), '전화', '응대 내용 ' + i);
const clear = () => Object.keys(cacheStore).forEach(k => delete cacheStore[k]);
const rows = [];
const measure = (label, fn) => {
  const o = Object.assign({}, OPS);
  const r = fn();
  rows.push([label, OPS.read - o.read, OPS.write - o.write, OPS.meta - o.meta, OPS.cache - o.cache, Math.round((OPS.cacheBytes - o.cacheBytes) / 1024), OPS.props - o.props, OPS.open - o.open, r ? Math.round(JSON.stringify(r).length / 1024) : 0]);
  return r;
};
state.user = 'u0@x.com';
clear(); measure('첫 화면 (캐시 없음)', () => api.apiBootstrap());
measure('첫 화면 (캐시 있음)', () => api.apiBootstrap());
api.apiSavePerson('30005', { note1: '버전 만들기' }, { __name: '직원5', note1: '' }); // 평소처럼 저장·기록이 한 번 이상 있었던 상태
api.apiAddLog('30005', '전화', '버전 만들기');
const b = api.apiBootstrap();
measure('자동 새로고침 (변경 없음)', () => api.apiPoll(b.stamp));
measure('수정 화면 열기 (잠금)', () => api.apiLockPerson('30000'));
measure('대상자 저장', () => api.apiSavePerson('30000', { verified: true, note1: '확인' }, { __name: '직원0', __row: 2, verified: false, note1: '부양가족 중복공제 확인 필요, 회신 대기' }));
measure('응대기록 추가', () => api.apiAddLog('30005', '전화', '새 기록', 7));
measure('자동 새로고침 (대상자 바뀜)', () => api.apiPoll(b.stamp));
console.log(`대상자 ${N}명`);
console.log('요청'.padEnd(22), '시트읽기 시트쓰기 크기조회  캐시호출 캐시KB 사용자속성 시트열기 응답KB');
rows.forEach(r => console.log(String(r[0]).padEnd(22), r.slice(1).map(x => String(x).padStart(7)).join(' ')));
