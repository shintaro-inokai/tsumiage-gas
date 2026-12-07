// =========================================================
// ツミアゲ(GAS版)… サーバー側のコード
// スプレッドシートに記録を保存し、画面(index.html)から呼ばれる関数を並べる。
//
// シートは自動で作られる:
//   「記録」… 1行が勉強1回分(ID・開始・終了・科目・分・種類)
//   「設定」… A列に科目、D2に1か月の目標時間
// 計測中の情報は「スクリプト プロパティ」に保存するので、
// 途中でページを閉じても、別のスマホで開いても続きから数えられる。
//
// タイマーは2種類:
//   ふつう     … 「始める」から「終える」までを1回分として記録
//   ポモドーロ … 25分集中 → 5分休憩。25分たつと自動で1回分を記録して休憩に入る
// =========================================================

const LOG_SHEET = '記録';
const SETTINGS_SHEET = '設定';
const DEFAULT_SUBJECTS = ['基本情報', '大学の授業', 'プログラミング'];
const DEFAULT_TARGET_HOURS = 70;

const FOCUS_MS = 25 * 60 * 1000; // ポモドーロの集中時間(25分)
const BREAK_MS = 5 * 60 * 1000;  // ポモドーロの休憩時間(5分)
const MIN_RECORD_MS = 60 * 1000; // これより短い計測は記録しない(押し間違い)

// ---------- 1. ページを開いたときに呼ばれる ----------
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('ツミアゲ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// ---------- 2. シートの準備 ----------
function getSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let log = ss.getSheetByName(LOG_SHEET);
  if (!log) {
    log = ss.insertSheet(LOG_SHEET);
    log.appendRow(['ID', '開始', '終了', '科目', '分', '種類']);
    log.setFrozenRows(1);
    log.getRange('B:C').setNumberFormat('yyyy/mm/dd hh:mm');
  } else if (log.getRange('F1').getValue() === '') {
    log.getRange('F1').setValue('種類'); // 前の版で作ったシートに「種類」の見出しを足す
  }

  let settings = ss.getSheetByName(SETTINGS_SHEET);
  if (!settings) {
    settings = ss.insertSheet(SETTINGS_SHEET);
    settings.getRange('A1').setValue('科目');
    settings.getRange(2, 1, DEFAULT_SUBJECTS.length, 1).setValues(DEFAULT_SUBJECTS.map((s) => [s]));
    settings.getRange('C2').setValue('1か月の目標(時間)');
    settings.getRange('D2').setValue(DEFAULT_TARGET_HOURS);
  }
  return { log, settings };
}

function readSubjects_(settings) {
  const last = settings.getLastRow();
  if (last < 2) return [];
  return settings
    .getRange(2, 1, last - 1, 1)
    .getValues()
    .map((r) => String(r[0]).trim())
    .filter((s) => s !== '');
}

function writeSubjects_(settings, subjects) {
  const last = settings.getLastRow();
  if (last >= 2) settings.getRange(2, 1, last - 1, 1).clearContent();
  if (subjects.length > 0) settings.getRange(2, 1, subjects.length, 1).setValues(subjects.map((s) => [s]));
}

// 計測中の情報
//   ふつう     … { subject, start }
//   ポモドーロ … { subject, start, mode: 'pomodoro', phase: 'focus' か 'break', round: 何回目か }
//                start は「今の段階(集中 or 休憩)を始めた時刻」
function readRunning_() {
  const json = PropertiesService.getScriptProperties().getProperty('running');
  return json ? JSON.parse(json) : null;
}

function writeRunning_(running) {
  const props = PropertiesService.getScriptProperties();
  if (running) props.setProperty('running', JSON.stringify(running));
  else props.deleteProperty('running');
}

// 1回分の記録を「記録」シートに足す
function appendSession_(subject, start, end, kind) {
  const { log } = getSheets_();
  log.appendRow([String(start), new Date(start), new Date(end), subject, Math.round((end - start) / 60000), kind]);
}

// 書き込みが同時に起きても壊れないように、1つずつ順番に実行する
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// ---------- 3. ポモドーロを次の段階へ進める ----------
// 集中を始めてから25分たっていたら、ちょうど25分を1回分として記録して、休憩に切り替える。
// (ページを閉じていて、あとから開いた場合も、ここで正しく追いつく)
// 休憩が終わっても、次の集中は自動では始めない(「次の集中を始める」を押す)。
function advancePomodoro_() {
  const running = readRunning_();
  if (!running || running.mode !== 'pomodoro') return;
  if (running.phase === 'focus' && Date.now() >= running.start + FOCUS_MS) {
    const end = running.start + FOCUS_MS;
    appendSession_(running.subject, running.start, end, 'ポモドーロ');
    writeRunning_({ ...running, phase: 'break', start: end });
  }
}

// ---------- 4. 画面に渡すデータ ----------
// 時刻はすべて「1970年からのミリ秒」の数字で渡す(スマホ側で日付に直す)
function readState_() {
  const { log, settings } = getSheets_();
  const last = log.getLastRow();
  const rows = last >= 2 ? log.getRange(2, 1, last - 1, 6).getValues() : [];
  const sessions = rows
    .filter((r) => r[0] !== '' && r[1] instanceof Date && r[2] instanceof Date)
    .map((r) => ({
      id: String(r[0]),
      start: r[1].getTime(),
      end: r[2].getTime(),
      subject: String(r[3]),
      kind: String(r[5] || 'ふつう'),
    }));

  const target = Number(settings.getRange('D2').getValue()) || DEFAULT_TARGET_HOURS;
  return {
    sessions,
    subjects: readSubjects_(settings),
    targetHours: target,
    running: readRunning_(),
    focusMs: FOCUS_MS,
    breakMs: BREAK_MS,
    serverNow: Date.now(), // スマホの時計とのずれを直すため
  };
}

// 画面が記録を読むときは、先にポモドーロを進めてから返す
function getState() {
  return withLock_(() => {
    advancePomodoro_();
    return readState_();
  });
}

// ---------- 5. タイマー ----------
function startTimer(subject) {
  return withLock_(() => {
    if (!readRunning_()) writeRunning_({ subject: String(subject), start: Date.now() });
    return readState_();
  });
}

function startPomodoro(subject) {
  return withLock_(() => {
    if (!readRunning_()) {
      writeRunning_({ subject: String(subject), start: Date.now(), mode: 'pomodoro', phase: 'focus', round: 1 });
    }
    return readState_();
  });
}

// 休憩中(または休憩が終わったあと)に、次の集中を始める
function nextFocus() {
  return withLock_(() => {
    advancePomodoro_();
    const running = readRunning_();
    if (running && running.mode === 'pomodoro' && running.phase === 'break') {
      writeRunning_({ ...running, phase: 'focus', start: Date.now(), round: running.round + 1 });
    }
    return readState_();
  });
}

// 「終える」「やめる」:計測中の時間を記録して止める
//   ふつう           … 始めてから今までを記録
//   ポモドーロの集中 … そこまでの集中時間を記録(25分を超える分は advancePomodoro_ で記録済み)
//   ポモドーロの休憩 … 記録するものはないので、止めるだけ
function stopTimer() {
  return withLock_(() => {
    advancePomodoro_();
    const running = readRunning_();
    if (running) {
      const isPomodoro = running.mode === 'pomodoro';
      if (!isPomodoro || running.phase === 'focus') {
        const end = isPomodoro ? Math.min(Date.now(), running.start + FOCUS_MS) : Date.now();
        if (end - running.start >= MIN_RECORD_MS) {
          appendSession_(running.subject, running.start, end, isPomodoro ? 'ポモドーロ' : 'ふつう');
        }
      }
      writeRunning_(null);
    }
    return readState_();
  });
}

function cancelTimer() {
  return withLock_(() => {
    writeRunning_(null);
    return readState_();
  });
}

// ---------- 6. 記録を消す ----------
function deleteSession(id) {
  return withLock_(() => {
    const { log } = getSheets_();
    const last = log.getLastRow();
    if (last >= 2) {
      const ids = log.getRange(2, 1, last - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === String(id)) {
          log.deleteRow(i + 2);
          break;
        }
      }
    }
    return readState_();
  });
}

// ---------- 7. 設定 ----------
function addSubject(name) {
  return withLock_(() => {
    const { settings } = getSheets_();
    const trimmed = String(name).trim();
    const subjects = readSubjects_(settings);
    if (trimmed && !subjects.includes(trimmed)) writeSubjects_(settings, [...subjects, trimmed]);
    return readState_();
  });
}

// 科目を消しても、これまでの記録は残す
function removeSubject(name) {
  return withLock_(() => {
    const { settings } = getSheets_();
    writeSubjects_(settings, readSubjects_(settings).filter((s) => s !== name));
    return readState_();
  });
}

function setTargetHours(hours) {
  return withLock_(() => {
    const { settings } = getSheets_();
    settings.getRange('D2').setValue(Math.min(300, Math.max(1, Math.round(Number(hours) || DEFAULT_TARGET_HOURS))));
    return readState_();
  });
}
