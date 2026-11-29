/**
 * 주간보고 시트 생성 (보고 양식 그대로 조립)
 *
 *  이 름 | 금주 주요업무 | 기한 | 차주 주요업무 | 기한 | 휴무계획/특이사항
 *  그 아래에 인사현황 표 (Personnel.gs)
 */

/** 메뉴 [주간보고 새로고침]: 내용이 같아도 다시 만든다 */
function generateReport() {
  withReportLock_(ctx => buildReport_(ctx));
}

/** 매시간 자동 새로고침: 내용이 바뀌었을 때만 다시 그린다 (시트 쓰기 수십 번을 아낀다). ctx: 이미 읽은 컨텍스트 */
function refreshReportIfChanged_(ctx) {
  withReportLock_(c => buildReport_(c, true), ctx);
}

function withReportLock_(fn, ctx) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    fn(ctx || getContext());
  } finally {
    lock.releaseLock();
  }
}

/** 보고서를 만든다. onlyIfChanged 면 지난번과 내용이 같을 때 건너뛰고 false 를 돌려준다. */
function buildReport_(ctx, onlyIfChanged) {
  const ss = ctx.ss;
  const existing = ss.getSheetByName(SHEET.REPORT);
  const sh = existing || ss.insertSheet(SHEET.REPORT, 0);
  const title = `■ ${ctx.cfg[CFG.TEAM] || ''} 주간업무 ${deadlineText(ctx)}`;

  // 본문 (쓰기 전에 먼저 모은다)
  const rows = [];
  const blocks = [];
  const bold = []; // 팀장이 굵게 표시한 업무 칸 (A1)
  const marks = marksOf_(ctx);
  let row = REPORT.FIRST_ROW;
  ctx.members.filter(m => m.write).forEach(m => {
    const input = readInput(ss, m.name);
    const mk = marks[m.name] || { thisWeek: [], nextWeek: [] };
    const n = Math.max(REPORT.MIN_BLOCK_ROWS, input.thisWeek.length, input.nextWeek.length);
    for (let i = 0; i < n; i++) {
      const a = input.thisWeek[i];
      const b = input.nextWeek[i];
      // 담당자가 중요(★)로 표시했거나 팀장이 굵게 표시한 업무
      if (a && (a.imp || mk.thisWeek.indexOf(a.task) >= 0)) bold.push('B' + (row + i));
      if (b && (b.imp || mk.nextWeek.indexOf(b.task) >= 0)) bold.push('D' + (row + i));
      rows.push([
        i === 0 ? m.name : '',
        a ? a.task : '', a ? formatDue(a.due) : '',
        b ? b.task : '', b ? formatDue(b.due) : '',
        i === 0 ? combineNote_(memberLeaves_(ctx, m.name, ctx.thisWeek.monday, 2), input.note) : '',
      ]);
    }
    blocks.push({ row: row, n: n, done: input.done });
    row += n;
  });
  const hrTable = hrTable_(readHr_(ctx));

  const props = PropertiesService.getDocumentProperties();
  const digest = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,
    JSON.stringify([title, ctx.thisWeek.label, ctx.nextWeek.label, rows, blocks, bold, hrTable]), Utilities.Charset.UTF_8));
  if (onlyIfChanged && existing && props.getProperty(PROP.REPORT_WEEK) === ctx.thisWeek.key
    && props.getProperty(PROP.REPORT_HASH) === digest) return false;

  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clear();

  // 제목
  sh.getRange('A1').setValue(title).setFontSize(13).setFontWeight('bold');
  sh.getRange('A2').setValue(`※ 이름 칸이 붉으면 작성완료 미체크  |  갱신 ${fmt(new Date(), 'M/dd HH:mm')}`)
    .setFontColor('#b45309');

  // 헤더 (2줄)
  const h = REPORT.HEADER_ROW;
  sh.getRange(h, 1, 2, REPORT.COLS).setValues([
    ['이 름', ctx.thisWeek.label, '', ctx.nextWeek.label, '', '휴무계획/특이사항'],
    ['', '금주 주요업무', '기한', '차주 주요업무', '기한', ''],
  ]);
  ['A', 'F'].forEach(c => sh.getRange(`${c}${h}:${c}${h + 1}`).merge());
  sh.getRange(h, 2, 1, 2).merge();
  sh.getRange(h, 4, 1, 2).merge();
  sh.getRange(h, 1, 2, REPORT.COLS)
    .setBackground('#efefef').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  if (rows.length) {
    const body = sh.getRange(REPORT.FIRST_ROW, 1, rows.length, REPORT.COLS);
    body.setNumberFormat('@').setValues(rows).setVerticalAlignment('middle').setWrap(true);
    [3, 5].forEach(c => sh.getRange(REPORT.FIRST_ROW, c, rows.length, 1).setHorizontalAlignment('center'));

    if (bold.length) sh.getRangeList(bold).setFontWeight('bold');
    blocks.forEach(b => {
      [1, 6].forEach(c => sh.getRange(b.row, c, b.n, 1).merge());
      sh.getRange(b.row, 1, b.n, 1).setHorizontalAlignment('center').setBackground(b.done ? null : '#fde2e2');
    });
  }

  const table = sh.getRange(h, 1, 2 + rows.length, REPORT.COLS);
  table.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  blocks.forEach(b => sh.getRange(b.row, 1, b.n, REPORT.COLS)
    .setBorder(true, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM));

  // 인사현황 표 (입사·휴직·복직·퇴사·인터뷰·기타)
  writeHrTable_(sh, ctx, h + 2 + rows.length + 2, hrTable);

  [110, 330, 95, 330, 95, 170].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(h + 1);
  // 예전 보고서에서 숨겼던 팀장 코멘트 칸(G)은 다시 보이게 (이제 쓰지 않아 비어 있다)
  if (sh.getMaxColumns() > REPORT.COLS && sh.isColumnHiddenByUser(REPORT.COLS + 1)) sh.showColumns(REPORT.COLS + 1);

  const saved = {};
  saved[PROP.REPORT_WEEK] = ctx.thisWeek.key;
  saved[PROP.REPORT_HASH] = digest;
  props.setProperties(saved);
  return true;
}

/* ---------- 지난 주간보고 (보관_ 시트) ----------
 * 매주 월요일 주차를 넘길 때 만든 "보관_yyyy-MM-dd" 시트를 읽어 웹앱에서 보여 준다 (읽기만).
 * 보관본은 바뀌지 않으므로 목록·내용을 6시간 캐시한다 (새로 보관하면 그 주 캐시를 지운다).
 */
const PAST_TTL = 21600;
const PAST_UNDONE_BG = '#fde2e2'; // 보고서에서 작성완료 미체크자 이름 칸 색

/** 'yyyy-MM-dd' → 그날 0시 */
function dateOfKey_(k) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(k || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

/** 보관된 주 목록 (최근 주부터): [{ key: '2026-11-23', label: '11월 4주 (11/23~11/27)' }] */
function listPastWeeks_(ctx) {
  const pre = SHEET.ARCHIVE_PREFIX;
  return ctx.ss.getSheets()
    .map(sh => sh.getName())
    .filter(n => n.indexOf(pre) === 0 && dateOfKey_(n.slice(pre.length)))
    .map(n => n.slice(pre.length))
    .sort().reverse()
    .map(k => ({ key: k, label: getWeekInfo(dateOfKey_(k), ctx.holidays).label }));
}

/** 지난 주간보고 한 주 (팀원별 업무·중요 표시·작성완료·휴무, 인사현황 표) */
function apiPastReport(key) {
  const ctx = getContext();
  requireMenu_(currentMember_(ctx.members), 'weekly');
  if (!dateOfKey_(key)) throw new Error('주차를 골라 주세요.');
  return cached_('past:' + key, () => readPastReport_(ctx, key), PAST_TTL);
}

/**
 * 보관 시트 → 화면용. 이름 칸·휴무 칸은 사람마다 합쳐져 있어 첫 줄에만 값이 있다.
 * 굵은 글씨 = 중요 업무, 이름 칸이 붉으면 작성완료 미체크. 예전 양식(팀장 코멘트 칸이 있던 7칸)도 읽는다.
 */
function readPastReport_(ctx, key) {
  const sh = ctx.ss.getSheetByName(SHEET.ARCHIVE_PREFIX + key);
  if (!sh) throw new Error('그 주의 보관된 주간보고가 없습니다.');
  const last = sh.getLastRow();
  const v = last >= 1 ? sh.getRange(1, 1, last, REPORT.COLS).getValues() : [];
  const str = x => (x instanceof Date ? fmt(x, 'MM/dd') : String(x == null ? '' : x)).trim();
  const empty = r => !r.some(x => str(x));
  // 머리글("이 름") 줄을 찾는다 (양식이 바뀌어도 읽히게)
  let h = v.findIndex(r => /^이\s*름$/.test(str(r[0])));
  if (h < 0) h = REPORT.HEADER_ROW - 1;
  const first = h + 2; // 0부터 센 본문 첫 줄
  const hrAt = v.findIndex(r => str(r[0]).indexOf('■ 인사 현황') === 0);
  let end = first;
  while (end < v.length && end !== hrAt && !empty(v[end])) end++;
  const n = end - first;
  const weights = n > 0 ? sh.getRange(first + 1, 2, n, 4).getFontWeights() : [];
  const bgs = n > 0 ? sh.getRange(first + 1, 1, n, 1).getBackgrounds() : [];

  const members = [];
  for (let i = 0; i < n; i++) {
    const r = v[first + i];
    if (str(r[0])) {
      members.push({ name: str(r[0]), done: String(bgs[i][0]).toLowerCase() !== PAST_UNDONE_BG, note: str(r[5]), thisWeek: [], nextWeek: [] });
    }
    const m = members[members.length - 1];
    if (!m) continue;
    if (str(r[1])) m.thisWeek.push({ task: str(r[1]), due: str(r[2]), bold: weights[i][0] === 'bold' });
    if (str(r[3])) m.nextWeek.push({ task: str(r[3]), due: str(r[4]), bold: weights[i][2] === 'bold' });
  }

  // 인사현황 표: "■ 인사 현황" 아래 머리글 두 줄, 그다음부터 구분별 줄 (구분 칸도 합쳐져 있다)
  const hr = { thisLabel: '', nextLabel: '', groups: [] };
  if (hrAt >= 0) {
    hr.thisLabel = str((v[hrAt + 1] || [])[1]);
    hr.nextLabel = str((v[hrAt + 1] || [])[3]);
    let g = null;
    for (let i = hrAt + 3; i < v.length; i++) {
      const r = v[i];
      if (empty(r)) continue;
      if (str(r[0])) { g = { category: str(r[0]), items: [] }; hr.groups.push(g); }
      if (!g) continue; // "등록된 인사현황이 없습니다" 줄
      const item = {
        a: str(r[1]) ? { target: str(r[1]), when: str(r[2]) } : null,
        b: str(r[3]) ? { target: str(r[3]), when: str(r[4]) } : null,
        memo: str(r[5]),
      };
      if (item.a || item.b || item.memo) g.items.push(item);
    }
    hr.groups = hr.groups.filter(x => x.items.length);
  }

  const upd = /갱신\s*([\d/]+\s+[\d:]+)/.exec(str((v[1] || [])[0]));
  return {
    key: key,
    label: getWeekInfo(dateOfKey_(key), ctx.holidays).label,
    title: str((v[0] || [])[0]).replace(/^■\s*/, ''),
    thisLabel: str((v[h] || [])[1]),
    nextLabel: str((v[h] || [])[3]),
    updated: upd ? upd[1] : '',
    members: members,
    hr: hr,
  };
}
