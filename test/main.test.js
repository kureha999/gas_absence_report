// main.js の分岐を、GAS の API を簡単な模擬(フェイク)に置き換えて確かめる。
// main.js は GAS と同じく「グローバルに関数を並べたファイル」なので、node:vm で読み込む。
const { test, describe } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const logic = require('../src/logic.js');

const MAIN_CODE = fs.readFileSync(path.join(__dirname, '../src/main.js'), 'utf8');

// ---------- 模擬 ----------

class FakeRange {
  constructor(sheet, row, col, numRows, numCols) {
    Object.assign(this, { sheet, row, col, numRows, numCols });
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const src = this.sheet.rows[this.row - 1 + r] || [];
      out.push(Array.from({ length: this.numCols }, (_, c) => src[this.col - 1 + c] ?? ''));
    }
    return out;
  }
  // スプレッドシートと同じく、先頭の ' は表示されない
  getDisplayValues() {
    return this.getValues().map((r) => r.map((v) => String(v).replace(/^'/, '')));
  }
  setValues(values) {
    values.forEach((vals, r) => {
      const target = (this.sheet.rows[this.row - 1 + r] ||= []);
      vals.forEach((v, c) => (target[this.col - 1 + c] = v));
    });
    return this;
  }
  setNumberFormat() {
    return this;
  }
  clearContent() {
    return this.setValues(this.getValues().map((r) => r.map(() => '')));
  }
  offset(r, c, numRows, numCols) {
    return new FakeRange(this.sheet, this.row + r, this.col + c, numRows, numCols);
  }
  getSheet() {
    return this.sheet;
  }
  getRow() {
    return this.row;
  }
}

class FakeSheet {
  constructor(name, rows = [], formUrl = null) {
    Object.assign(this, { name, rows, formUrl });
  }
  getName() {
    return this.name;
  }
  setName(name) {
    this.name = name;
  }
  getLastRow() {
    return this.rows.length;
  }
  getLastColumn() {
    return Math.max(0, ...this.rows.map((r) => r.length));
  }
  getFormUrl() {
    return this.formUrl;
  }
  setFrozenRows() {}
  getDataRange() {
    return this.getRange(1, 1, this.getLastRow(), this.getLastColumn());
  }
  getRange(row, col, numRows = 1, numCols = 1) {
    return new FakeRange(this, row, col, numRows, numCols);
  }
}

// Utilities.formatDate の模擬(Asia/Tokyo 固定)
function formatDate(date, _tz, pattern) {
  const parts = Object.fromEntries(
    new Intl.DateTimeFormat('en-US', {
      timeZone: 'Asia/Tokyo', year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
    }).formatToParts(date).map((p) => [p.type, p.value]),
  );
  return pattern.replace('yyyy', parts.year).replace('MM', parts.month).replace('dd', parts.day)
    .replace('HH', parts.hour).replace('mm', parts.minute).replace('ss', parts.second);
}

// main.js を読み込み、呼び出しの記録(calls)と一緒に返す
function loadMain({ sheets = [], props = {}, mailFails = false, lockFailsOn = [], openByIdFails = false } = {}) {
  const calls = { mails: [], logs: [], created: 0, destinations: 0, triggers: [], lockCount: 0, lockHeld: false };
  const ss = {
    getId: () => 'sheet-id',
    getSheetByName: (name) => sheets.find((s) => s.getName() === name) || null,
    getSheets: () => sheets,
    insertSheet: (name) => {
      const s = new FakeSheet(name);
      sheets.push(s);
      return s;
    },
    setSpreadsheetTimeZone: () => {},
  };
  const forms = {};
  const makeForm = (id) => {
    const form = {
      destId: null,
      getId: () => id,
      getPublishedUrl: () => `https://docs.google.com/forms/d/e/${id}/viewform`,
      getDestinationType: () => (form.destId ? 'SPREADSHEET' : null),
      getDestinationId: () => form.destId,
      setDestination: (_type, destId) => {
        calls.destinations += 1;
        form.destId = destId;
        sheets.push(new FakeSheet('フォームの回答 1', [['タイムスタンプ']], `https://docs.google.com/forms/d/${id}/edit`));
      },
      isPublished: () => true,
      setPublished: () => {},
      setAcceptingResponses: () => {},
    };
    const chain = new Proxy({}, { get: () => () => chain }); // addTextItem().setTitle()... をすべて受け流す
    ['setDescription', 'addTextItem', 'addDateItem', 'addMultipleChoiceItem', 'addParagraphTextItem'].forEach((m) => (form[m] = () => chain));
    forms[id] = form;
    return form;
  };

  const context = vm.createContext({
    ...logic,
    Date, // vm の中と外で Date を共通にする(instanceof Date を正しく判定するため)
    console: {
      log: (m) => calls.logs.push(m), warn: (m) => calls.logs.push(m), error: (m) => calls.logs.push(m),
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      flush: () => {},
      getUi: () => {
        throw new Error('Cannot call SpreadsheetApp.getUi() from this context.');
      },
    },
    FormApp: {
      DestinationType: { SPREADSHEET: 'SPREADSHEET' },
      create: () => {
        assert.ok(calls.lockHeld, 'フォームはロックの中で作る');
        calls.created += 1;
        return makeForm(`form-${calls.created}`);
      },
      openById: (id) => {
        if (openByIdFails || !forms[id]) throw new Error('No item with the given ID could be found.');
        return forms[id];
      },
    },
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: (k) => props[k] || null, setProperty: (k, v) => (props[k] = v) }),
    },
    ScriptApp: {
      getProjectTriggers: () => calls.triggers.map((h) => ({ getHandlerFunction: () => h })),
      newTrigger: (handler) => {
        const builder = new Proxy({}, { get: (_, key) => (key === 'create' ? () => calls.triggers.push(handler) : () => builder) });
        return builder;
      },
    },
    MailApp: {
      sendEmail: (to, subject, body) => {
        if (mailFails) throw new Error(`Invalid email: ${to}`);
        calls.mails.push({ to, subject, body });
      },
    },
    LockService: {
      getScriptLock: () => ({
        waitLock: () => {
          calls.lockCount += 1;
          if (lockFailsOn.includes(calls.lockCount)) throw new Error('Lock timeout');
          calls.lockHeld = true;
        },
        releaseLock: () => (calls.lockHeld = false),
      }),
    },
    Utilities: { formatDate, sleep: () => {} },
  });
  vm.runInContext(MAIN_CODE, context);
  return { gas: context, calls, sheets, props, forms };
}

const RESPONSE_HEADERS = ['タイムスタンプ', '生徒の名前', '欠席する日', '理由', '振替の希望', '連絡事項'];
const settingsSheet = (email = 'teacher@example.com') =>
  new FakeSheet('設定', [['項目', '値'], ['教室名', 'サンプル教室'], ['先生のメールアドレス', email]]);
const recordsSheet = () =>
  new FakeSheet('欠席記録', [['回答ID', '送信日時', '生徒の名前', '欠席する日', '理由', '振替の希望', '連絡事項', '通知状態', '通知メモ']]);
const responseSheet = (rows) => new FakeSheet('フォームの回答', [RESPONSE_HEADERS, ...rows]);
const submitEvent = (sheet, row) => ({ range: sheet.getRange(row, 1, 1, RESPONSE_HEADERS.length) });

// 2026-11-04 21:15:00(日本時間)
const TS = new Date('2026-11-04T12:15:00Z');
const ABSENT = new Date('2026-11-04T15:00:00Z'); // 2026-11-05 0:00(日本時間)

// ---------- テスト ----------

describe('フォーム送信 → 記録 → 通知', () => {
  test('記録してから通知し、状態を「送信済み」にする。2回動いても1回だけ', () => {
    const res = responseSheet([[TS, '架空 花子', ABSENT, '体調不良', '希望する', '=1+1']]);
    const records = recordsSheet();
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records, res] });

    gas.handleFormSubmit(submitEvent(res, 2));
    gas.handleFormSubmit(submitEvent(res, 2));

    assert.equal(records.getLastRow(), 2);
    assert.deepEqual(records.rows[1], [
      '20261104211500-2', '2026-11-04 21:15:00', '架空 花子', '2026-11-05', '体調不良', '希望する', "'=1+1", '送信済み', '',
    ]);
    assert.equal(calls.mails.length, 1);
    assert.match(calls.mails[0].body, /連絡事項: =1\+1/);
  });

  test('送信後に状態の更新が失敗しても「失敗」にせず、回答IDつきでログに残す(再送で二重に届かない)', () => {
    const res = responseSheet([[TS, '架空 花子', ABSENT, '体調不良', '希望する', '']]);
    const records = recordsSheet();
    // 1回目のロック: 記録 / 2回目のロック: 送信後の状態更新 → ここで失敗させる
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records, res], lockFailsOn: [2] });

    gas.handleFormSubmit(submitEvent(res, 2));

    assert.equal(calls.mails.length, 1);
    assert.equal(records.rows[1][7], '未送信'); // 「失敗」ではない
    assert.ok(calls.logs.some((m) => m.includes('送信済みですが') && m.includes('20261104211500-2')));
  });

  test('メール送信が失敗したら「失敗」と記録し、メモやログにアドレスを出さない', () => {
    const res = responseSheet([[TS, '架空 花子', ABSENT, '体調不良', '希望する', '']]);
    const records = recordsSheet();
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records, res], mailFails: true });

    gas.handleFormSubmit(submitEvent(res, 2));

    assert.equal(records.rows[1][7], '失敗');
    assert.equal(records.rows[1][8], 'Invalid email: ***');
    assert.ok(calls.logs.every((m) => !m.includes('example.com')));
  });

  test('並べ替えた後でも、回答IDで行を探して正しい行を更新する', () => {
    const records = recordsSheet();
    records.rows.push(
      ['id-B', '2026-11-04 22:00:00', '架空 太郎', '2026-11-06', '学校行事', '希望しない', '', '送信済み', ''],
      ['id-A', '2026-11-04 21:00:00', '架空 花子', '2026-11-05', '体調不良', '希望する', '', '失敗', 'x'],
    );
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records] });

    gas.resendNotifications();

    assert.equal(calls.mails.length, 1);
    assert.equal(records.rows[1][7], '送信済み');
    assert.deepEqual(records.rows[2].slice(7), ['送信済み', '']);
  });
});

describe('再送', () => {
  const row = (id, date, status) => [id, '2026-11-04 21:00:00', '架空 花子', date, '体調不良', '希望する', '', status, ''];

  test('日付が 2026/11/5 に書き換えられていても、そろえてから送る', () => {
    const records = recordsSheet();
    records.rows.push(row('id-A', '2026/11/5', '失敗'));
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records] });

    gas.resendNotifications();

    assert.equal(calls.mails.length, 1);
    assert.equal(calls.mails[0].subject, '【サンプル教室】欠席連絡: 架空 花子 2026年11月5日(木)');
    assert.equal(records.rows[1][7], '送信済み');
  });

  test('読み取れない日付の行は送らず、「失敗」と理由を残す', () => {
    const records = recordsSheet();
    records.rows.push(row('id-A', '来週の月曜', '未送信'));
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records] });

    gas.resendNotifications();

    assert.equal(calls.mails.length, 0);
    assert.deepEqual(records.rows[1].slice(7), ['失敗', '欠席する日を読み取れません']);
  });
});

describe('空のイベント', () => {
  test('タイムスタンプが空なら、記録も通知もせず、行番号だけをログに残す', () => {
    const res = responseSheet([['', '架空 花子', ABSENT, '体調不良', '希望する', '']]);
    const records = recordsSheet();
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records, res] });

    gas.handleFormSubmit(submitEvent(res, 2));

    assert.equal(records.getLastRow(), 1);
    assert.equal(calls.mails.length, 0);
    assert.deepEqual(calls.logs, ['タイムスタンプが空のため記録しません: 回答シートの行番号=2']);
  });

  test('必須項目が空なら、記録も通知もせず、名前をログに出さない', () => {
    const res = responseSheet([[TS, '架空 花子', '', '体調不良', '希望する', '']]);
    const records = recordsSheet();
    const { gas, calls } = loadMain({ sheets: [settingsSheet(), records, res] });

    gas.handleFormSubmit(submitEvent(res, 2));

    assert.equal(records.getLastRow(), 1);
    assert.equal(calls.mails.length, 0);
    assert.ok(calls.logs.every((m) => !m.includes('架空')));
  });
});

describe('初期設定', () => {
  test('2回実行しても、フォーム・連携・トリガー・シートが重複しない', () => {
    const { gas, calls, sheets } = loadMain();

    gas.setup();
    gas.setup();

    assert.equal(calls.created, 1);
    assert.equal(calls.destinations, 1);
    assert.deepEqual(calls.triggers, ['handleFormSubmit', 'runMonthlyReport']);
    assert.deepEqual(sheets.map((s) => s.getName()).sort(), ['フォームの回答', '月次集計', '欠席記録', '設定'].sort());
    assert.equal(calls.lockHeld, false); // ロックは解除されている
  });

  test('入力済みの設定は再実行しても消えない', () => {
    const settings = settingsSheet();
    const { gas } = loadMain({ sheets: [settings] });

    gas.setup();

    assert.equal(settings.rows[2][1], 'teacher@example.com');
  });

  test('保存済みのフォームを開けないときは、新しく作らずにエラーで止める', () => {
    const { gas, calls } = loadMain({ props: { FORM_ID: 'form-old' }, openByIdFails: true });

    assert.throws(() => gas.setup(), (err) => /時間をおいて/.test(err.message) && /FORM_ID/.test(err.message));
    assert.equal(calls.created, 0);
    assert.equal(calls.lockHeld, false);
  });

  test('画面が使えないときは、理由と完了メッセージをログに出す', () => {
    const { gas, calls } = loadMain();
    gas.setup();
    assert.ok(calls.logs.some((m) => m.includes('Cannot call SpreadsheetApp.getUi()')));
    assert.ok(calls.logs.some((m) => m.includes('初期設定が終わりました')));
  });
});
