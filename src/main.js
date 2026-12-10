// GAS の API を使う処理。計算や文面づくりは logic.js の関数に任せる。

const TIME_ZONE = 'Asia/Tokyo';
const FORM_TITLE = '欠席連絡フォーム';
const FORM_ID_KEY = 'FORM_ID';
const SHEET = {
  SETTINGS: '設定',
  RECORDS: '欠席記録',
  SUMMARY: '月次集計',
  RESPONSES: 'フォームの回答',
};
const RECORD_HEADERS = ['回答ID', '送信日時', '生徒の名前', '欠席する日', '理由', '振替の希望', '連絡事項', '通知状態', '通知メモ'];
const SUMMARY_HEADERS = ['対象月', '生徒の名前', '欠席回数', '振替希望の件数', '集計日時'];
const SETTING_LABELS = { CLASSROOM: '教室名', TEACHER_EMAIL: '先生のメールアドレス' };

// ---------- メニュー ----------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('欠席連絡')
    .addItem('初期設定', 'setup')
    .addItem('月を指定して集計', 'runMonthlyReportFromMenu')
    .addItem('未送信・失敗の通知を再送', 'resendNotifications')
    .addToUi();
}

// ---------- 初期設定(何度実行しても重複しない) ----------

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // 連続で実行されても重複して作らないように、作成処理をロックで守る
  const form = withLock_(() => {
    ss.setSpreadsheetTimeZone(TIME_ZONE); // フォームを作る前に設定する
    ensureSheet_(ss, SHEET.SETTINGS, [['項目', '値'], [SETTING_LABELS.CLASSROOM, ''], [SETTING_LABELS.TEACHER_EMAIL, '']]);
    ensureSheet_(ss, SHEET.RECORDS, [RECORD_HEADERS]);
    ensureSheet_(ss, SHEET.SUMMARY, [SUMMARY_HEADERS]);
    const f = ensureForm_(ss);
    findResponseSheet_(ss, f);
    ensureTriggers_(ss);
    return f;
  });

  showMessage_(`初期設定が終わりました。\n「設定」シートに教室名と先生のメールアドレスを入力してください。\n\nフォームの URL:\n${form.getPublishedUrl()}`);
}

function ensureSheet_(ss, name, initialRows) {
  if (ss.getSheetByName(name)) return; // 既にあれば入力済みの内容を残す
  const sheet = ss.insertSheet(name);
  sheet.getRange(1, 1, initialRows.length, initialRows[0].length).setValues(initialRows);
  sheet.setFrozenRows(1);
}

function ensureForm_(ss) {
  const props = PropertiesService.getScriptProperties();
  let form;
  const savedId = props.getProperty(FORM_ID_KEY);
  if (savedId) {
    // 開けないときに新しく作ると、フォームと回答シートが重複するので止める
    try {
      form = FormApp.openById(savedId);
    } catch (err) {
      throw new Error(
        '保存済みのフォームを開けませんでした。一時的なエラーのことがあるので、時間をおいて「初期設定」を再実行してください。' +
          'フォームを本当に削除した場合は、スクリプト プロパティの FORM_ID を消してから再実行してください。' +
          `(${maskEmails(err.message)})`,
        { cause: err },
      );
    }
  } else {
    form = FormApp.create(FORM_TITLE, true);
    addFormItems_(form);
    props.setProperty(FORM_ID_KEY, form.getId());
  }

  // 回答先がまだこのスプレッドシートでないときだけ連携する(毎回呼ぶと回答シートが増えるため)
  if (!isLinkedTo_(form, ss)) {
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  }
  if (!form.isPublished()) form.setPublished(true);
  form.setAcceptingResponses(true);
  return form;
}

function addFormItems_(form) {
  form.setDescription('欠席のご連絡はこちらからお願いします。');
  form.addTextItem().setTitle(Q.NAME).setRequired(true);
  form.addDateItem().setTitle(Q.DATE).setRequired(true);
  form.addMultipleChoiceItem().setTitle(Q.REASON).setChoiceValues(REASONS).setRequired(true);
  form.addMultipleChoiceItem().setTitle(Q.MAKEUP).setChoiceValues(MAKEUP_CHOICES).setRequired(true);
  form.addParagraphTextItem().setTitle(Q.NOTE).setRequired(false);
}

function isLinkedTo_(form, ss) {
  try {
    return form.getDestinationType() === FormApp.DestinationType.SPREADSHEET && form.getDestinationId() === ss.getId();
  } catch {
    return false; // 回答先が未設定だと例外になる場合がある
  }
}

// 連携の直後はシートがすぐ見えないことがあるので、少し待って数回探す
function findResponseSheet_(ss, form) {
  for (let i = 0; i < 5; i++) {
    SpreadsheetApp.flush();
    const sheet = ss.getSheets().find((s) => {
      const url = s.getFormUrl();
      return url && url.includes(form.getId());
    });
    if (sheet) {
      if (sheet.getName() !== SHEET.RESPONSES && !ss.getSheetByName(SHEET.RESPONSES)) {
        sheet.setName(SHEET.RESPONSES);
      }
      return sheet;
    }
    Utilities.sleep(2000);
  }
  throw new Error('フォームの回答シートがまだ見つかりません。1分ほど待ってから、もう一度「初期設定」を実行してください。');
}

function ensureTriggers_(ss) {
  const handlers = ScriptApp.getProjectTriggers().map((t) => t.getHandlerFunction());
  if (!handlers.includes('handleFormSubmit')) {
    ScriptApp.newTrigger('handleFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  }
  if (!handlers.includes('runMonthlyReport')) {
    ScriptApp.newTrigger('runMonthlyReport').timeBased().onMonthDay(1).atHour(8).create();
  }
}

// ---------- フォーム送信 → 記録 → 通知 ----------

function handleFormSubmit(e) {
  if (!e || !e.range) throw new Error('フォーム送信トリガーから実行してください');
  const row = e.range.getRow();
  const answer = readAnswer_(e.range.getSheet(), row);
  if (!answer) {
    console.warn(`タイムスタンプが空のため記録しません: 回答シートの行番号=${row}`);
    return;
  }

  const missing = findMissing(answer);
  if (missing.length > 0) {
    console.warn(`必須項目が空のため記録しません: 回答ID=${answer.id} 項目=${missing.join(',')}`);
    return;
  }

  const recorded = withLock_(() => {
    const sheet = getSheet_(SHEET.RECORDS);
    if (findRecordRow_(sheet, answer.id)) return false; // 同じ回答で2回動いた場合
    const row = [answer.id, answer.timestamp, answer.name, answer.date, answer.reason, answer.makeup, answer.note, STATUS.PENDING, ''];
    writeTextRow_(sheet, sheet.getLastRow() + 1, row);
    return true;
  });
  if (!recorded) {
    console.log(`記録済みのためスキップしました: 回答ID=${answer.id}`);
    return;
  }

  notify_(answer); // 記録が終わってから通知する
}

// 回答は見出しの名前で探す。日付とタイムスタンプは値(Date)、文字は表示どおりの文字列で取る
function readAnswer_(sheet, row) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  const col = findColumns(headers, {
    timestamp: TIMESTAMP_HEADERS, name: Q.NAME, date: Q.DATE, reason: Q.REASON, makeup: Q.MAKEUP, note: Q.NOTE,
  });
  const range = sheet.getRange(row, 1, 1, headers.length);
  const values = range.getValues()[0];
  const texts = range.getDisplayValues()[0];

  const timestamp = values[col.timestamp];
  const date = values[col.date];
  if (!(timestamp instanceof Date)) return null; // 空のイベント。formatDate が例外になるので先に確認する
  return {
    id: `${Utilities.formatDate(timestamp, TIME_ZONE, 'yyyyMMddHHmmss')}-${row}`,
    timestamp: Utilities.formatDate(timestamp, TIME_ZONE, 'yyyy-MM-dd HH:mm:ss'),
    date: date instanceof Date ? Utilities.formatDate(date, TIME_ZONE, 'yyyy-MM-dd') : '',
    name: texts[col.name].trim(),
    reason: texts[col.reason],
    makeup: texts[col.makeup],
    note: texts[col.note],
  };
}

function notify_(answer) {
  // try で囲むのはメール送信まで。送信後の失敗を「失敗」と記録すると、再送で二重に届くため
  try {
    const settings = readSettings_();
    if (!settings.teacherEmail) throw new Error('「設定」シートに先生のメールアドレスがありません');
    const mail = buildNotifyMail(settings.classroom, answer);
    MailApp.sendEmail(settings.teacherEmail, mail.subject, mail.body);
  } catch (err) {
    const message = maskEmails(err.message);
    console.error(`通知に失敗しました: 回答ID=${answer.id} ${message}`);
    updateStatus_(answer.id, STATUS.FAILED, message);
    return;
  }

  try {
    updateStatus_(answer.id, STATUS.SENT, '');
  } catch (err) {
    console.error(`送信済みですが、通知状態を更新できませんでした: 回答ID=${answer.id} ${maskEmails(err.message)}`);
  }
}

// 行番号ではなく回答IDで行を探し直してから更新する(並べ替えや削除に備える)
function updateStatus_(id, status, memo) {
  withLock_(() => {
    const sheet = getSheet_(SHEET.RECORDS);
    const row = findRecordRow_(sheet, id);
    if (!row) {
      console.warn(`状態を更新する行が見つかりません: 回答ID=${id}`);
      return;
    }
    sheet.getRange(row, RECORD_HEADERS.indexOf('通知状態') + 1, 1, 2).setValues([[status, sanitizeCell(memo)]]);
  });
}

function resendNotifications() {
  const sheet = getSheet_(SHEET.RECORDS);
  const targets = readRecords_(sheet).filter((r) => r.status === STATUS.PENDING || r.status === STATUS.FAILED);
  targets.forEach((r) => {
    // 先生が日付を 2026/11/5 などに書き換えていても、そろえてから送る
    const date = normalizeDate(r.date);
    if (!date) {
      updateStatus_(r.id, STATUS.FAILED, '欠席する日を読み取れません');
      return;
    }
    notify_({ ...r, date });
  });
  const failed = readRecords_(sheet).filter((r) => r.status === STATUS.FAILED).length;
  showMessage_(`${targets.length}件を再送しました。失敗のまま: ${failed}件`);
}

// ---------- 月次集計 ----------

// トリガーから毎月1日の8時台に実行される
function runMonthlyReport() {
  const today = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
  monthlyReport_(previousMonth(today));
}

function runMonthlyReportFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('月を指定して集計', '集計する月を入力してください(例: 2026-11)', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const month = res.getResponseText().trim();
  if (!isValidMonth(month)) {
    ui.alert('「2026-11」の形で入力してください。');
    return;
  }
  monthlyReport_(month);
  ui.alert(`${month} の集計を「月次集計」に書き込み、メールを送りました。`);
}

function monthlyReport_(month) {
  const { valid, invalidCount } = normalizeRecordDates(readRecords_(getSheet_(SHEET.RECORDS)));
  const results = aggregate(valid, month);
  const now = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm:ss');
  withLock_(() => replaceSummaryRows_(month, buildSummaryRows(month, results, now)));

  // 集計結果を書いてから送る。失敗したらエラーを投げて実行履歴に残す
  const settings = readSettings_();
  if (!settings.teacherEmail) throw new Error('「設定」シートに先生のメールアドレスがありません');
  const mail = buildMonthlyMail(settings.classroom, month, results, invalidCount);
  try {
    MailApp.sendEmail(settings.teacherEmail, mail.subject, mail.body);
  } catch (err) {
    throw new Error(`集計メールの送信に失敗しました(集計結果はシートに残っています): ${maskEmails(err.message)}`, { cause: err });
  }
}

// 同じ月の行を消して、新しい行に置き換える
function replaceSummaryRows_(month, newRows) {
  const sheet = getSheet_(SHEET.SUMMARY);
  const lastRow = sheet.getLastRow();
  const width = SUMMARY_HEADERS.length;
  const oldRows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, width).getValues() : [];
  const kept = oldRows.filter((r) => String(r[0]) !== month);
  const rows = kept.concat(newRows);

  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, width).clearContent();
  const range = sheet.getRange(2, 1, rows.length, width);
  range.offset(0, 0, rows.length, 2).setNumberFormat('@'); // 対象月と名前を文字のまま保つ
  range.setValues(rows.map((r) => [r[0], sanitizeCell(r[1]), r[2], r[3], r[4]]));
}

// ---------- 小さな道具 ----------

function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error(`シート「${name}」がありません。メニューの「初期設定」を実行してください。`);
  return sheet;
}

function readSettings_() {
  const rows = getSheet_(SHEET.SETTINGS).getDataRange().getDisplayValues();
  const get = (label) => (rows.find((r) => r[0].trim() === label) || [])[1] || '';
  return { classroom: get(SETTING_LABELS.CLASSROOM).trim() || '教室', teacherEmail: get(SETTING_LABELS.TEACHER_EMAIL).trim() };
}

function readRecords_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, RECORD_HEADERS.length).getDisplayValues().map((r) => ({
    id: r[0], timestamp: r[1], name: r[2], date: r[3], reason: r[4], makeup: r[5], note: r[6], status: r[7],
  }));
}

// 回答IDの行番号を返す。なければ 0
function findRecordRow_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  const index = ids.findIndex((r) => r[0] === id);
  return index === -1 ? 0 : index + 2;
}

// 書式なしテキスト(@)にしてから書く。数値や日付への自動変換と、数式の実行を防ぐ
function writeTextRow_(sheet, row, values) {
  sheet.getRange(row, 1, 1, values.length).setNumberFormat('@').setValues([values.map(sanitizeCell)]);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// メニューから実行したときは画面に、エディタから実行したときはログに出す
function showMessage_(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (err) {
    // エディタから実行すると画面が使えないためログに出す。権限エラーなどを隠さないよう理由も出す
    console.log(`画面に表示できなかったためログに出します(${maskEmails(err.message)})`);
    console.log(message);
  }
}
