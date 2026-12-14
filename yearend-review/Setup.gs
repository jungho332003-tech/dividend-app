/**
 * 메뉴 / 초기 설정 / 시트 보호
 */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🧾 연말정산')
    .addItem('🌐 검토 관리 웹앱 열기', 'showWebAppLink')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('⚙️ 관리자 설정')
      .addItem('1. 기본 시트 만들기', 'initialize')
      .addItem('2. 시트 보호 적용', 'setupProtections')
      .addItem('3. 웹앱 자료 새로 읽기 (시트에서 행을 지우거나 옮긴 뒤)', 'refreshWebAppData'))
    .addToUi();
}

/**
 * 시트를 직접 고치면 웹앱 캐시에서 그 부분을 지운다 (웹앱은 6시간 캐시를 쓰므로).
 * 웹앱이 저장한 내용에는 실행되지 않는다. 행 삭제·이동은 onEdit가 모르므로 메뉴 「웹앱 자료 새로 읽기」를 쓴다.
 */
function onEdit(e) {
  try {
    const name = e && e.range ? e.range.getSheet().getName() : '';
    const m = /^(.+)_(\d{4})$/.exec(name);
    const part = m && { [SHEET.PEOPLE]: 'people', [SHEET.LOGS]: 'logs', [SHEET.EVENTS]: 'events' }[m[1]];
    if (part === 'people') removeCache_(`prev:${m[2]}`); // 다음 해 화면의 「작년 특이사항」
    if (part) return dropCache_(`${part}:${m[2]}`); // 버전도 바뀌어 열려 있는 화면도 자동 새로고침 때 받아 간다
    if (m) return;                                    // 변경이력 등: 화면 캐시와 상관없다
    // 그 시트의 캐시만 지운다 (대상자 1만 명 넘는 목록까지 다시 읽지 않게)
    const p = { [NOTICE.SHEET]: 'notices', [NOTICE.COMMENTS]: 'notices', [NOTICE.READS]: 'notices', [RULES.SHEET]: 'rules', [RULES.HISTORY]: 'rules', [FILES.SHEET]: 'files' }[name];
    if (p) return dropParts_([p]);
    // 설정·담당자·메뉴 권한: 설정 캐시만 지우고, 열려 있는 화면은 바뀐 열람 범위로 다시 받게 버전만 바꾼다
    if ([SHEET.CONFIG, SHEET.MEMBERS, MENU_SHEET, NOTICE.TEMPLATES].indexOf(name) >= 0) dropSettings_();
  } catch (err) { /* 편집은 막지 않는다 */ }
}

/** 몇 부분의 캐시를 모든 연도에서 지우고 버전을 바꾼다 */
function dropParts_(parts) {
  const keys = [], vers = {};
  yearsWith_(findYears_(), baseYear_()).forEach(y => parts.forEach(p => { keys.push(`${p}:${y}`); vers[`v:${p}:${y}`] = Utilities.getUuid(); }));
  try { cache_().removeAll(keys); cache_().putAll(vers, 21600); } catch (e) { /* 캐시 없음 */ }
}

/** 설정·담당자·메뉴 권한 캐시만 지운다. 대상자 등 목록은 그대로 두고 버전만 바꿔 화면이 다시 받게 한다 */
function dropSettings_() {
  const years = yearsWith_(findYears_(), baseYear_());
  try { cache_().removeAll([CK.ctx, 'menus', 'access']); } catch (e) { /* 캐시 없음 */ }
  const vers = {};
  years.forEach(y => POLL_PARTS_.forEach(p => { vers[`v:${p}:${y}`] = Utilities.getUuid(); }));
  try { cache_().putAll(vers, 21600); } catch (e) { /* 캐시 없음 */ }
}

function refreshWebAppData() {
  clearAllData_();
  notify_('웹앱 자료를 시트에서 새로 읽도록 했습니다. 담당자 화면에는 다음 자동 새로고침(1분 30초 안) 때 반영됩니다.');
}

/** 모든 캐시를 지우고 버전도 바꿔, 열려 있는 화면도 다음 자동 새로고침 때 새로 받게 한다 */
function clearAllData_() {
  const years = yearsWith_(findYears_(), baseYear_());
  clearCaches_();
  const vers = {};
  years.forEach(y => POLL_PARTS_.forEach(p => { vers[`v:${p}:${y}`] = Utilities.getUuid(); }));
  try { cache_().putAll(vers, 21600); } catch (e) { /* 캐시 없음 */ }
}

function showWebAppLink() {
  const url = ScriptApp.getService().getUrl();
  const html = url
    ? `<p style="font-family:sans-serif">아래 주소를 담당자에게 공유하세요.</p><p><a href="${url}" target="_blank">${url}</a></p>`
    : '<p style="font-family:sans-serif">아직 웹앱으로 배포되지 않았습니다. README의 "웹앱 배포" 순서를 따라 주세요.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(160), '연말정산 검토 관리');
}

/** 1단계: 필요한 시트를 만든다 (이미 있으면 건너뛰고, 빠진 열만 채운다) */
function initialize() {
  // 시트에 붙은 프로젝트면 그 시트, 따로 만든 프로젝트면 처음 한 번 새 시트를 만들어 연결한다
  let created = false;
  if (!SpreadsheetApp.getActive() && !PropertiesService.getScriptProperties().getProperty('SHEET_ID')) {
    BOOK_ = SpreadsheetApp.create('연말정산 검토');
    PropertiesService.getScriptProperties().setProperty('SHEET_ID', BOOK_.getId());
    created = true;
  }
  const ss = book_();
  ss.setSpreadsheetTimeZone(TZ);

  if (!ss.getSheetByName(SHEET.CONFIG)) {
    const sh = ss.insertSheet(SHEET.CONFIG);
    sh.getRange(1, 1, 4, 2).setValues([
      ['항목', '값'],
      [CFG.TEAM, '연말정산 검토'],
      [CFG.YEAR, defaultYear_()],
      [CFG.DRIVE_FOLDER, ''],
    ]);
    sh.getRange('B4').setNote('드라이브에서 폴더를 열었을 때 주소 .../folders/ 뒤의 값. 증빙 서류가 올라가므로 담당자에게만 공유하세요.');
    styleHeader_(sh.getRange('A1:B1'));
    sh.setColumnWidth(1, 240).setColumnWidth(2, 260);
  }

  if (!ss.getSheetByName(SHEET.MEMBERS)) {
    const sh = ss.insertSheet(SHEET.MEMBERS);
    const rows = [['순서', '이름', '이메일', '역할', '관리자(Y/N)', '열람범위'], [1, '총괄', '', '총괄', 'Y', '전체']];
    for (let i = 1; i <= 4; i++) rows.push([i + 1, `담당자${i}`, '', '응대담당', 'N', '']);
    sh.getRange(1, 1, rows.length, 6).setValues(rows);
    styleHeader_(sh.getRange('A1:F1'));
    sh.getRange('F1').setNote('비우면 전체(설정 안 함) / 본인 = 내 담당만 / 본인,이수민 = 내 담당 + 이수민 담당. 담당자가 없는 대상자는 항상 모두에게 보입니다. 웹앱 권한 관리 > 열람 범위에서 바꾸는 것을 권장합니다.');
    sh.getRange('D2:D100').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES).build());
    sh.getRange('E2:E100').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N']).build());
    sh.setColumnWidth(2, 120).setColumnWidth(3, 240).setColumnWidth(5, 100);
    sh.setFrozenRows(1);
  }

  ensureHeader_(ss.getSheetByName(SHEET.MEMBERS), 6, '열람범위');
  // 연도별 시트: 예전 이름(대상자·응대기록·일정)이 있으면 기본 연도 이름으로 바꾸고, 없으면 새로 만든다
  const year = String(getConfig()[CFG.YEAR] || defaultYear_());
  migrateLegacySheets_(ss, year);
  setupPeopleSheets_(ss, year);
  setupEventSheet_(ss, year);
  setupNoticeSheets_(ss);
  setupRuleSheets_(ss);
  setupFileSheet_(ss);
  setupMenuSheet_(ss);
  // 예전에 만든 기록 시트(26열)도 쓰는 열만 남긴다: 스프레드시트 한 파일은 1,000만 칸까지라 해마다 쌓이는 시트를 가볍게
  findYears_().forEach(y => {
    trimCols_(yearSheet_(ss, SHEET.HISTORY, y), 7);
    trimCols_(yearSheet_(ss, SHEET.LOGS, y), 7);
    trimCols_(yearSheet_(ss, SHEET.EVENTS, y), ECOL.DELETED);
  });
  trimCols_(ss.getSheetByName(NOTICE.READS), 4);
  clearCaches_();
  // 따로 만든 프로젝트에서 새로 만든 시트면 비어 있는 첫 시트(시트1)를 지운다
  if (created) { const blank = ss.getSheets().find(x => x.getLastRow() === 0 && x.getName() !== SHEET.CONFIG); if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank); }

  notify_((created ? `새 스프레드시트를 만들어 연결했습니다: ${ss.getUrl()}\n\n` : '') + '기본 시트를 만들었습니다.\n\n' +
    '1. [담당자] 시트에 이름·이메일·역할을 입력하세요.\n' +
    `2. 기존 검토 시트 내용을 [${SHEET.PEOPLE}_${year}] 시트 2행부터 붙여넣으세요. (열 이름이 같으면 순서가 달라도 됩니다)\n` +
    '3. 웹앱을 배포한 뒤 관리 메뉴에서 "권한 한 번에 적용"을 누르세요.');
}

/** 시트 화면에서 실행하면 알림 창, 편집기에서 실행하면 실행 로그에 남긴다 */
function notify_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}

/** 2단계: 시트 보호만 다시 적용 (웹앱 관리 메뉴의 "권한 한 번에 적용"도 같은 일을 한다) */
function setupProtections() {
  applyProtections_(getContext());
  notify_('시트 보호를 적용했습니다.\n담당자에게 스프레드시트를 "편집자"로 공유해야 웹앱에서 저장할 수 있습니다.');
}

/**
 * 시트 보호
 *  - 설정·담당자·메뉴권한: 관리자만
 *  - 연말정산 기준: 총괄·관리자만
 *  - 대상자·응대기록·공지·첨부: 웹앱으로 작성 (시트에서 직접 고치면 경고만)
 */
function applyProtections_(ctx) {
  const ss = ctx.ss;
  const admins = ctx.members.filter(m => m.admin && m.email).map(m => m.email);
  const leaders = ctx.members.filter(m => m.role === LEADER_ROLE && m.email).map(m => m.email);

  [SHEET.CONFIG, SHEET.MEMBERS, MENU_SHEET].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) protectSheet_(sh, admins);
  });
  [RULES.SHEET, RULES.HISTORY].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) protectSheet_(sh, leaders.concat(admins));
  });
  [NOTICE.SHEET, NOTICE.COMMENTS, NOTICE.READS, FILES.SHEET].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) warnOnlyProtect_(sh);
  });
  // 연도별 시트(대상자_2026, 응대기록_2026, 일정_2026 …): 대상자·응대기록은 경고만, 일정은 총괄·관리자만
  // 마감된 연도의 시트는 총괄·관리자만 고칠 수 있게 잠근다
  const closed = new RegExp(`^(${YEAR_SHEETS.join('|')})_(${(ctx.closed || []).join('|') || 'x'})$`);
  ss.getSheets().forEach(sh => {
    const n = sh.getName();
    if (closed.test(n)) protectSheet_(sh, leaders.concat(admins));
    else if (new RegExp(`^(${SHEET.PEOPLE}|${SHEET.LOGS}|${SHEET.HISTORY})(_\\d{4})?$`).test(n)) warnOnlyProtect_(sh);
    else if (new RegExp(`^${SHEET.EVENTS}_\\d{4}$`).test(n)) protectSheet_(sh, leaders.concat(admins));
  });
}

function styleHeader_(range) {
  range.setBackground('#efefef').setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#999999', SpreadsheetApp.BorderStyle.SOLID);
}

/** 예전에 만든 시트에 열 제목이 없으면 채운다 */
function ensureHeader_(sh, col, title) {
  const cell = sh.getRange(1, col);
  if (!cell.getValue()) {
    cell.setValue(title);
    styleHeader_(cell);
    sh.setColumnWidth(col, 220);
  }
}

/* ---------- 보호 ---------- */

/** 시트 전체 보호: 실행한 관리자(소유자) + editors만 편집 */
function protectSheet_(sh, editors) {
  const current = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  if (current.length === 1 && !current[0].isWarningOnly() && sameEditors_(current[0], editors)) return current[0];
  current.forEach(p => p.remove());
  const p = sh.protect().setDescription(`${sh.getName()} 보호`);
  restrictEditors_(p, editors);
  return p;
}

/** 보호의 편집자가 (실행한 관리자 + 소유자 + editors)와 정확히 같은지 */
function sameEditors_(p, editors) {
  if (p.canDomainEdit()) return false;
  const want = new Set(editors.concat(Session.getEffectiveUser().getEmail(), ownerEmail_())
    .filter(Boolean).map(e => e.toLowerCase()));
  const have = new Set(p.getEditors().map(u => u.getEmail().toLowerCase()));
  const owner = ownerEmail_();
  if (owner) have.add(owner);
  if (want.size !== have.size) return false;
  for (const e of want) if (!have.has(e)) return false;
  return true;
}

/** 스프레드시트 소유자 이메일 (조회가 느려서 6시간 캐시) */
function ownerEmail_() {
  return cached_(CK.owner, () => {
    try {
      const o = book_().getOwner();
      return o ? o.getEmail().toLowerCase() : '';
    } catch (e) { return ''; /* 공유 드라이브 등 소유자 조회 불가 */ }
  }, 21600);
}

/** 경고만 하는 시트 보호 (이미 그렇게 되어 있으면 그대로 둔다) */
function warnOnlyProtect_(sh) {
  const current = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  if (current.length === 1 && current[0].isWarningOnly()) return;
  current.forEach(p => p.remove());
  sh.protect().setDescription(`${sh.getName()} 보호`).setWarningOnly(true);
}

function restrictEditors_(p, editors) {
  const me = Session.getEffectiveUser().getEmail();
  p.addEditor(me);
  p.removeEditors(p.getEditors().map(u => u.getEmail()).filter(e => e && e !== me));
  if (p.canDomainEdit()) p.setDomainEdit(false);
  const list = editors.filter(e => e && e !== me);
  if (list.length) p.addEditors(list);
}
