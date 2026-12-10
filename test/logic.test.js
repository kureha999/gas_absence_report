const { test, describe } = require('node:test');
const assert = require('node:assert/strict');
const L = require('../src/logic.js');

// テストの名前・メールアドレスはすべて架空のもの
const rec = (timestamp, name, date, makeup = '希望しない') => ({ timestamp, name, date, makeup });

describe('前月の計算', () => {
  test('1月に実行すると前年の12月になる', () => {
    assert.equal(L.previousMonth('2027-01-01'), '2026-12');
  });
  test('ほかの月は1つ前の月になる', () => {
    assert.equal(L.previousMonth('2026-12-01'), '2026-11');
    assert.equal(L.previousMonth('2026-10-01'), '2026-09');
  });
});

describe('月の判定', () => {
  test('月初と月末の日付が正しい月に入る', () => {
    assert.equal(L.monthOf('2026-11-01'), '2026-11');
    assert.equal(L.monthOf('2026-11-30'), '2026-11');
    assert.equal(L.monthOf('2026-12-01'), '2026-12');
    assert.equal(L.monthOf('2026-12-31'), '2026-12');
  });
  test('集計で月初・月末が対象月に入り、前後の月は入らない', () => {
    const records = [
      rec('2026-10-31 09:00:00', '架空 花子', '2026-10-31'),
      rec('2026-11-01 09:00:00', '架空 花子', '2026-11-01'),
      rec('2026-11-30 09:00:00', '架空 花子', '2026-11-30'),
      rec('2026-11-30 09:00:00', '架空 花子', '2026-12-01'),
    ];
    assert.deepEqual(L.aggregate(records, '2026-11'), [{ name: '架空 花子', absences: 2, makeups: 0 }]);
  });
  test('送信日ではなく欠席する日の月で数える', () => {
    const records = [rec('2026-10-28 20:00:00', '架空 次郎', '2026-11-02')];
    assert.equal(L.aggregate(records, '2026-10').length, 0);
    assert.equal(L.aggregate(records, '2026-11').length, 1);
  });
  test('月の入力チェック', () => {
    assert.equal(L.isValidMonth('2026-11'), true);
    assert.equal(L.isValidMonth('2026-13'), false);
    assert.equal(L.isValidMonth('2026/11'), false);
    assert.equal(L.isValidMonth('2026-1'), false);
  });
  test('曜日は実行環境のタイムゾーンに左右されない', () => {
    assert.equal(L.formatJapaneseDate('2026-11-05'), '2026年11月5日(木)');
    assert.equal(L.formatJapaneseDate('2027-01-01'), '2027年1月1日(金)');
  });
});

describe('集計', () => {
  test('名前の空白(全角・半角)の違いは同じ生徒とみなす', () => {
    const records = [
      rec('2026-11-02 08:00:00', '架空 花子', '2026-11-02'),
      rec('2026-11-09 08:00:00', '架空\u3000花子', '2026-11-09'),
      rec('2026-11-16 08:00:00', '架空花子', '2026-11-16', '希望する'),
    ];
    assert.deepEqual(L.aggregate(records, '2026-11'), [{ name: '架空花子', absences: 3, makeups: 1 }]);
  });
  test('同じ生徒・同じ日の連絡は1回と数え、最後の連絡を採用する', () => {
    const records = [
      rec('2026-11-05 07:00:00', '架空 太郎', '2026-11-05', '希望する'),
      rec('2026-11-05 07:30:00', '架空 太郎', '2026-11-05', '希望しない'),
    ];
    assert.deepEqual(L.aggregate(records, '2026-11'), [{ name: '架空 太郎', absences: 1, makeups: 0 }]);
  });
  test('最後の連絡はシートの並び順ではなく送信日時で決める', () => {
    const records = [
      rec('2026-11-05 07:30:00', '架空 太郎', '2026-11-05', '希望する'),
      rec('2026-11-05 07:00:00', '架空 太郎', '2026-11-05', '希望しない'),
    ];
    assert.equal(L.aggregate(records, '2026-11')[0].makeups, 1);
  });
  test('0件の月は空の結果になり、シートには「該当なし」の行を1行書く', () => {
    assert.deepEqual(L.aggregate([], '2026-11'), []);
    assert.deepEqual(L.buildSummaryRows('2026-11', [], '2026-12-01 08:10:00'), [
      ['2026-11', L.NO_RECORD_LABEL, 0, 0, '2026-12-01 08:10:00'],
    ]);
  });
});

describe('入力の無害化', () => {
  test('= + - @ で始まる入力は先頭に \' を付ける', () => {
    assert.equal(L.sanitizeCell('=1+1'), "'=1+1");
    assert.equal(L.sanitizeCell('+81'), "'+81");
    assert.equal(L.sanitizeCell('-1'), "'-1");
    assert.equal(L.sanitizeCell('@sample'), "'@sample");
    assert.equal(L.sanitizeCell('=HYPERLINK("https://example.com")'), '\'=HYPERLINK("https://example.com")');
  });
  test('ふつうの入力はそのまま', () => {
    assert.equal(L.sanitizeCell('熱があります'), '熱があります');
    assert.equal(L.sanitizeCell('090'), '090');
    assert.equal(L.sanitizeCell('12/10'), '12/10');
  });
  test('ログ用にメールアドレスを伏せる', () => {
    assert.equal(L.maskEmails('Invalid email: teacher@example.com'), 'Invalid email: ***');
  });
});

describe('回答の読み取り', () => {
  test('見出しの名前で列を探す(列の順番が変わっても動く)', () => {
    const headers = ['連絡事項', 'タイムスタンプ', '欠席する日', '生徒の名前'];
    assert.deepEqual(L.findColumns(headers, { name: L.Q.NAME, timestamp: L.TIMESTAMP_HEADERS, note: L.Q.NOTE }), {
      name: 3, timestamp: 1, note: 0,
    });
  });
  test('英語の Timestamp 見出しにも対応する', () => {
    assert.deepEqual(L.findColumns(['Timestamp'], { timestamp: L.TIMESTAMP_HEADERS }), { timestamp: 0 });
  });
  test('見出しがなければエラー', () => {
    assert.throws(() => L.findColumns(['タイムスタンプ'], { name: L.Q.NAME }), /生徒の名前/);
  });
  test('必須項目の空を見つける(連絡事項は任意)', () => {
    const ok = { name: '架空 花子', date: '2026-11-05', reason: '体調不良', makeup: '希望する', note: '' };
    assert.deepEqual(L.findMissing(ok), []);
    assert.deepEqual(L.findMissing({ ...ok, name: '  ', date: '' }), ['生徒の名前', '欠席する日']);
  });
});

describe('メール文面', () => {
  const answer = {
    timestamp: '2026-11-04 21:15:00', name: '架空 花子', date: '2026-11-05',
    reason: '体調不良', makeup: '希望する', note: '=1+1',
  };
  test('通知メールの件名と本文', () => {
    const mail = L.buildNotifyMail('サンプル教室', answer);
    assert.equal(mail.subject, '【サンプル教室】欠席連絡: 架空 花子 2026年11月5日(木)');
    assert.match(mail.body, /生徒の名前: 架空 花子\n/);
    assert.match(mail.body, /欠席する日: 2026年11月5日\(木\)\n/);
    assert.match(mail.body, /理由: 体調不良\n/);
    assert.match(mail.body, /振替の希望: 希望する\n/);
    assert.match(mail.body, /連絡事項: =1\+1\n/); // メールでは入力どおりに表示する
    assert.match(mail.body, /送信日時: 2026-11-04 21:15:00\n/);
  });
  test('連絡事項が空なら「(なし)」', () => {
    assert.match(L.buildNotifyMail('サンプル教室', { ...answer, note: '' }).body, /連絡事項: \(なし\)/);
  });
  test('集計メールの件名と本文', () => {
    const results = [
      { name: '架空 太郎', absences: 1, makeups: 0 },
      { name: '架空 花子', absences: 2, makeups: 1 },
    ];
    const mail = L.buildMonthlyMail('サンプル教室', '2026-11', results);
    assert.equal(mail.subject, '【サンプル教室】2026年11月の欠席集計(3件)');
    assert.match(mail.body, /^2026年11月の欠席は合計3件\(2人\)でした。/);
    assert.match(mail.body, /・架空 太郎: 欠席 1回 \/ 振替希望 0件/);
    assert.match(mail.body, /・架空 花子: 欠席 2回 \/ 振替希望 1件/);
  });
  test('0件の月も「0件」と知らせる', () => {
    const mail = L.buildMonthlyMail('サンプル教室', '2026-12', []);
    assert.equal(mail.subject, '【サンプル教室】2026年12月の欠席集計(0件)');
    assert.match(mail.body, /^2026年12月の欠席連絡は0件でした。/);
  });
});

describe('手入力された日付', () => {
  test('2026/11/5 や 2026-11-5 も 2026-11-05 にそろえる', () => {
    assert.equal(L.normalizeDate('2026/11/5'), '2026-11-05');
    assert.equal(L.normalizeDate('2026-11-5'), '2026-11-05');
    assert.equal(L.normalizeDate('2026/11/05'), '2026-11-05');
    assert.equal(L.normalizeDate(' 2026-11-05 '), '2026-11-05');
  });
  test('読み取れない日付は空文字', () => {
    assert.equal(L.normalizeDate('11/5'), '');
    assert.equal(L.normalizeDate('2026-02-30'), '');
    assert.equal(L.normalizeDate('2026/11-05'), '');
    assert.equal(L.normalizeDate('来週の月曜'), '');
  });
  test('手入力の日付も集計に入り、読み取れない行は件数を返す(空行は数えない)', () => {
    const records = [
      rec('2026-11-01 08:00:00', '架空 花子', '2026/11/5'),
      rec('2026-11-02 08:00:00', '架空 花子', '2026-11-5'), // 同じ日なので1回
      rec('2026-11-03 08:00:00', '架空 太郎', '11月6日'),
      rec('', '', ''),
    ];
    const { valid, invalidCount } = L.normalizeRecordDates(records);
    assert.equal(invalidCount, 1);
    assert.deepEqual(L.aggregate(valid, '2026-11'), [{ name: '架空 花子', absences: 1, makeups: 0 }]);
  });
  test('読み取れない行の件数を集計メールに書く', () => {
    assert.match(L.buildMonthlyMail('サンプル教室', '2026-11', [], 2).body, /読み取れない行が2件/);
    assert.doesNotMatch(L.buildMonthlyMail('サンプル教室', '2026-11', [], 0).body, /読み取れない/);
  });
});
