/**
 * 주차 넘기기 / 알림 / 트리거
 */

/* ---------- 주차 넘기기 ---------- */

function menuStartNewWeek() {
  const ui = SpreadsheetApp.getUi();
  const ctx = getContext();
  const target = addDays(ctx.thisWeek.monday, 7);
  const label = getWeekInfo(target, ctx.holidays).label;
  const ok = ui.alert('다음 주차로 넘기기',
    `현재 보고서를 보관하고 [${label}]로 넘어갑니다.\n각자의 "차주 주요업무"가 "금주 주요업무"로 이월됩니다. 진행할까요?`,
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  startNewWeek_(target);
  ui.alert(`[${label}] 주차로 넘어갔습니다.`);
}

/** 트리거: 매주 월요일 아침 (회의 요일이 정해져 있으면 그다음 날 아침에 매시간 점검이 넘긴다) */
function weeklyStart() {
  rolloverIfDue_(new Date());
}

/** 새 주차로 넘길 때가 됐으면 넘긴다: 주간보고 회의 다음 날 아침 (설정 없으면 화요일 회의 → 수요일 6시) */
function rolloverIfDue_(now) {
  const ctx = getContext();
  const monday = mondayOf(now);
  if (monday > ctx.thisWeek.monday && now >= rolloverAt_(monday, ctx.cfg)) { startNewWeek_(monday); return true; }
  return false;
}

function startNewWeek_(targetMonday) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const before = getContext();
    archiveReport_(before);

    setConfigValues_({ [CFG.MONDAY]: targetMonday, [CFG.DEADLINE]: '' });

    const ctx = getContext();
    ctx.members.filter(m => m.write).forEach(m => carryOver_(ctx.ss, m.name, ctx));

    // 회의록도 새 주로: 지난 회의록에서 끝나지 않은 항목을 이어받은 회의록을 만든다
    try { carryMinutes_(ctx); } catch (e) { /* 회의록은 다음에 직접 만들 수 있다 */ }

    const props = PropertiesService.getDocumentProperties();
    props.deleteProperty(PROP.REMINDED);
    props.deleteProperty(PROP.CLOSED);

    buildReport_(ctx);
  } finally {
    lock.releaseLock();
  }
}

/** 차주 → 금주 이월. "지속" 업무는 차주에도 그대로 남긴다. */
function carryOver_(ss, name, ctx) {
  const sh = ss.getSheetByName(SHEET.INPUT_PREFIX + name);
  if (!sh) return;

  const pre = readInput(ss, name).pre;
  // 업무 | 기한 | 중요(★) 를 함께 옮긴다
  const lastNext = sh.getRange(INPUT.FIRST_ROW, 4, INPUT.ROWS, 3).getValues().filter(r => String(r[0]).trim());
  sh.getRange(INPUT.FIRST_ROW, 1, INPUT.ROWS, 3).clearContent();
  sh.getRange(INPUT.FIRST_ROW, 4, INPUT.ROWS, 3).clearContent();

  if (pre.exists) {
    // 미리 써둔 다음 주 보고를 그대로 옮기고 작성완료로 표시
    const toRows = list => list.slice(0, INPUT.ROWS).map(x => [x.task, x.due, x.imp ? INPUT.IMP_MARK : '']);
    const thisRows = toRows(pre.thisWeek), nextRows = toRows(pre.nextWeek);
    if (thisRows.length) sh.getRange(INPUT.FIRST_ROW, 1, thisRows.length, 3).setValues(thisRows);
    if (nextRows.length) sh.getRange(INPUT.FIRST_ROW, 4, nextRows.length, 3).setValues(nextRows);
    sh.getRange(INPUT.DONE_CELL).setValue(true);
    sh.getRange(INPUT.NOTE_CELL).setValue(pre.note);
    clearPre_(sh);
  } else {
    // 기본: 차주 → 금주, "지속" 업무는 차주에도 유지
    const keep = lastNext.filter(r => String(r[1]).trim() === '지속');
    if (lastNext.length) sh.getRange(INPUT.FIRST_ROW, 1, lastNext.length, 3).setValues(lastNext);
    if (keep.length) sh.getRange(INPUT.FIRST_ROW, 4, keep.length, 3).setValues(keep);
    sh.getRange(INPUT.DONE_CELL).setValue(false);
    sh.getRange(INPUT.NOTE_CELL).clearContent();
  }
  writeInputLabels_(sh, ctx);
}

/** 미리 쓰기 칸 비우기 */
function clearPre_(sh) {
  sh.getRange(INPUT.PRE_FLAG).clearContent();
  sh.getRange(INPUT.PRE_NOTE).clearContent();
  sh.getRange(INPUT.FIRST_ROW, INPUT.PRE_THIS_COL, INPUT.ROWS, 3).clearContent();
  sh.getRange(INPUT.FIRST_ROW, INPUT.PRE_NEXT_COL, INPUT.ROWS, 3).clearContent();
}

/** 현재 주간보고를 "보관_yyyy-MM-dd" 시트로 복사해 숨김 */
function archiveReport_(ctx) {
  const ss = ctx.ss;
  const sh = ss.getSheetByName(SHEET.REPORT);
  if (!sh || sh.getLastRow() < REPORT.FIRST_ROW) return;

  const name = SHEET.ARCHIVE_PREFIX + ctx.thisWeek.key;
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);

  const copy = sh.copyTo(ss).setName(name);
  protectSheet_(copy, []);
  copy.hideSheet();
  cacheRemove_(['past:' + ctx.thisWeek.key, CK.pastWeeks]); // 웹앱 "지난 주간보고" 목록·내용을 새로
}

/* ---------- 알림 ---------- */

function menuSendReminder() {
  const sent = sendReminder_(getContext());
  SpreadsheetApp.getUi().alert(sent.length ? `알림을 보냈습니다: ${sent.join(', ')}` : '미작성자가 없습니다.');
}

/** 작성완료 미체크 팀원에게 메일 (알림메일 칸이 있으면 그 주소로). 보낸 사람 이름 목록 반환 */
function sendReminder_(ctx) {
  const off = mailOffMap_();
  const pending = pendingMembers_(ctx).filter(m => mailTo_(m) && wantsMail_(m, 'remind', off)); // 끈 사람은 빼고
  pending.forEach(m => {
    const sh = ctx.ss.getSheetByName(SHEET.INPUT_PREFIX + m.name);
    MailApp.sendEmail({
      to: mailTo_(m),
      subject: `[${ctx.cfg[CFG.TEAM]}] 주간업무 작성 요청 - ${ctx.thisWeek.label}`,
      htmlBody:
        `${htmlEsc_(m.name)}님, 이번 주 주간업무 작성을 부탁드립니다.<br>` +
        `마감: <b>${fmt(ctx.deadline, 'M/dd')} (${DAY_KO[ctx.deadline.getDay()]}) ${hourKo(ctx.deadline.getHours())}</b><br><br>` +
        `<a href="${sh ? sheetUrl(ctx.ss, sh) : ctx.ss.getUrl()}">내 입력시트 열기</a><br>` +
        `작성 후 "작성완료 체크"를 눌러주세요.`,
    });
  });
  return pending.map(m => m.name);
}

function pendingMembers_(ctx) {
  return ctx.members.filter(m => m.write && !readInput(ctx.ss, m.name).done);
}

/** 마감 시 팀장에게 보고서 링크 + 미작성자 안내 */
function sendClosingMail_(ctx) {
  const off = mailOffMap_();
  const leaders = getLeaders(ctx.members).filter(m => wantsMail_(m, 'close', off));
  if (!leaders.length) return;
  const pending = pendingMembers_(ctx).map(m => m.name);
  const report = ctx.ss.getSheetByName(SHEET.REPORT);
  MailApp.sendEmail({
    to: leaders.map(mailTo_).join(','),
    subject: `[${ctx.cfg[CFG.TEAM]}] 주간업무 취합 완료 - ${ctx.thisWeek.label}`,
    htmlBody:
      `${ctx.thisWeek.label} 주간업무가 취합되었습니다.<br><br>` +
      `<a href="${sheetUrl(ctx.ss, report)}">주간보고 열기</a><br><br>` +
      (pending.length ? `⚠️ 작성완료 미체크: ${htmlEsc_(pending.join(', '))}` : '✅ 전원 작성완료'),
  });
}

/* ---------- 트리거 ---------- */

/**
 * 매시간 실행
 *  - 팀 캘린더의 휴가 일정을 [휴가] 시트로 가져오기
 *  - 평일 업무시간엔 보고서 자동 새로고침 (바뀐 내용이 있을 때만)
 *  - 마감 N시간 전 미작성자 알림 (주 1회)
 *  - 마감 후 팀장에게 취합 메일 (주 1회)
 *  - 채용 담당자 안내 메일 (입사 70일 수습평가, 인터뷰 전날)
 *  - 화면 데이터 미리 캐시 (첫 접속 속도)
 */
function hourlyCheck() {
  const now = new Date();
  try { rolloverIfDue_(now); } catch (e) { /* 다음 시간에 다시 */ }
  const ctx = getContext();
  const props = PropertiesService.getDocumentProperties();
  const key = ctx.thisWeek.key;
  // 새벽(1~5시)에는 아무도 안 보므로 캘린더 맞추기·캐시 채우기를 쉰다 (6시에 다시 채워 아침 첫 접속은 빠르다)
  const night = now.getHours() >= 1 && now.getHours() <= 5;
  if (now.getHours() === 3) { try { dailyCleanup_(now); } catch (e) { /* 다음 날 다시 */ } }
  // 회의가 끝났으면(가장 최근 회의록 날짜가 지났으면) 다음 회의 회의록을 만든다 — 주차 넘기기와 따로 매일 아침 확인
  if (!night) { try { carryMinutesIfDue_(now); } catch (e) { /* 다음 시간에 다시 */ } }

  // 캘린더에 직접 넣은 휴가·인사현황 일정 → 시트 (보고서 새로고침 전에)
  if (!night) syncAllCalendars_(ctx);
  // 여기부터는 입력시트·인사현황을 고치지 않으므로, 보고서·알림·캐시 채우기가 한 번 읽은 것을 같이 쓴다
  READ_MEMO = { input: {}, hr: null, hrRows: null };

  const day = now.getDay();
  if (day >= 1 && day <= 5 && now.getHours() >= 8 && now.getHours() <= 20) refreshReportIfChanged_(ctx);

  const remindHours = Number(ctx.cfg[CFG.REMIND_HOURS]) || 3;
  const remindAt = new Date(ctx.deadline.getTime() - remindHours * 3600 * 1000);
  if (now >= remindAt && now < ctx.deadline && props.getProperty(PROP.REMINDED) !== key) {
    sendReminder_(ctx);
    props.setProperty(PROP.REMINDED, key);
  }

  if (now >= ctx.deadline && props.getProperty(PROP.CLOSED) !== key) {
    refreshReportIfChanged_(ctx);
    sendClosingMail_(ctx);
    props.setProperty(PROP.CLOSED, key);
  }

  hrMailCheck_(ctx, now); // 채용 담당자: 입사 70일 수습평가·인터뷰 전날 안내 메일
  // 다음 접속이 빠르도록 화면 데이터를 미리 캐시 (새벽 5시부터 다시 채워 아침 첫 접속도 빠르게)
  if (now.getHours() === 0 || now.getHours() >= 5) warmCaches_(ctx);
  READ_MEMO = null;
}

/**
 * 하루 한 번 (새벽 3시): 문서 속성이 계속 늘지 않게 정리한다
 *  - 120일 지난 채용 안내 메일 발송 기록 (그 뒤로는 다시 보낼 일이 없다)
 *  - 예전 형식 알림 설정(mailOff:) → 새 형식(mailPref:)으로 옮긴다
 */
function dailyCleanup_(now) {
  const props = PropertiesService.getDocumentProperties();
  const all = props.getProperties();
  const old = ymd(addDays(now, -120));
  Object.keys(all).forEach(k => {
    if (k.indexOf('HRMAIL:') === 0) {
      if (String(all[k]) < old) props.deleteProperty(k);
    } else if (k.indexOf(MAIL_OFF_PREFIX) === 0) {
      const e = k.slice(MAIL_OFF_PREFIX.length);
      if (!all[MAIL_PREF_PREFIX + e]) props.setProperty(MAIL_PREF_PREFIX + e, JSON.stringify(parseMailPref_('', all[k])));
      props.deleteProperty(k);
    }
  });
  MAIL_PREF_CACHE = null;
}

// onBudgetEdit: 예전 버전(결재 기능)에서 만든 트리거도 정리한다
const TRIGGER_HANDLERS = ['hourlyCheck', 'weeklyStart', 'onBudgetEdit'];

/** 3단계: 자동 실행 트리거 등록 (다시 실행해도 중복 생성되지 않음) */
function setupTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => TRIGGER_HANDLERS.indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('hourlyCheck').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('weeklyStart').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();

  SpreadsheetApp.getUi().alert(
    '자동 실행을 켰습니다.\n\n' +
    '· 매주 월요일 7시: 다음 주차로 넘기기(이월)\n' +
    '· 매시간: 보고서 새로고침 / 마감 전 미작성 알림 / 마감 후 팀장 메일');
}
