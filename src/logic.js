// GAS の API を呼ばない関数だけを置くファイル。Node(node:test)からもテストできる。
// 日付はすべて Asia/Tokyo の "yyyy-MM-dd" 文字列で受け取り、Date のローカル時刻には頼らない。

const STATUS = { PENDING: '未送信', SENT: '送信済み', FAILED: '失敗' };

const Q = {
  NAME: '生徒の名前',
  DATE: '欠席する日',
  REASON: '理由',
  MAKEUP: '振替の希望',
  NOTE: '連絡事項',
};
const TIMESTAMP_HEADERS = ['タイムスタンプ', 'Timestamp'];
const REASONS = ['体調不良', '学校行事', '家庭の都合', 'その他'];
const MAKEUP_CHOICES = ['希望する', '希望しない'];
const NO_RECORD_LABEL = '(該当なし)';

// "2026-01-15" → "2025-12"(前月)
function previousMonth(todayStr) {
  const [y, m] = todayStr.split('-').map(Number);
  return m === 1 ? `${y - 1}-12` : `${y}-${String(m - 1).padStart(2, '0')}`;
}

// "2026-11-30" → "2026-11"
function monthOf(dateStr) {
  return dateStr.slice(0, 7);
}

function isValidMonth(str) {
  return /^\d{4}-(0[1-9]|1[0-2])$/.test(String(str).trim());
}

// "2026-11-05" → "2026年11月5日(木)"。曜日は UTC で計算するので実行環境のタイムゾーンに左右されない。
function formatJapaneseDate(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  const week = '日月火水木金土'[new Date(Date.UTC(y, m - 1, d)).getUTCDay()];
  return `${y}年${m}月${d}日(${week})`;
}

// "2026-11" → "2026年11月"
function formatJapaneseMonth(month) {
  const [y, m] = month.split('-').map(Number);
  return `${y}年${m}月`;
}

// 手入力の "2026/11/5" や "2026-11-5" も "2026-11-05" にそろえる。読み取れなければ ''
function normalizeDate(text) {
  const m = String(text).trim().match(/^(\d{4})([-/])(\d{1,2})\2(\d{1,2})$/);
  if (!m) return '';
  const [y, mo, d] = [Number(m[1]), Number(m[3]), Number(m[4])];
  const check = new Date(Date.UTC(y, mo - 1, d)); // 2026-02-30 のような存在しない日を除く
  if (check.getUTCMonth() !== mo - 1 || check.getUTCDate() !== d) return '';
  return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

// 日付をそろえ、読み取れない行は数だけ返す(黙って除外しないため)。名前も日付もない空行は数えない
function normalizeRecordDates(records) {
  const valid = [];
  let invalidCount = 0;
  for (const r of records) {
    if (!String(r.name).trim() && !String(r.date).trim()) continue;
    const date = normalizeDate(r.date);
    if (date) valid.push({ ...r, date });
    else invalidCount += 1;
  }
  return { valid, invalidCount };
}

// 全角・半角の空白を取り除いて、同じ生徒かどうかの比較に使う
function normalizeName(name) {
  return String(name).replace(/[ \u3000\t]/g, '');
}

// = + - @ で始まる文字は、先頭に ' を付けて数式として実行されないようにする
function sanitizeCell(value) {
  const text = String(value);
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

// ログやメモにメールアドレスを残さない
function maskEmails(text) {
  return String(text).replace(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g, '***');
}

// 見出しの名前から列の位置(0始まり)を探す。見つからない見出しがあればエラー
function findColumns(headers, wanted) {
  const trimmed = headers.map((h) => String(h).trim());
  const result = {};
  for (const [key, names] of Object.entries(wanted)) {
    const list = Array.isArray(names) ? names : [names];
    const index = trimmed.findIndex((h) => list.includes(h));
    if (index === -1) throw new Error(`見出し「${list[0]}」が見つかりません`);
    result[key] = index;
  }
  return result;
}

// 必須項目のうち空のものの名前を返す
function findMissing(answer) {
  const required = { name: Q.NAME, date: Q.DATE, reason: Q.REASON, makeup: Q.MAKEUP };
  return Object.keys(required)
    .filter((key) => !String(answer[key] || '').trim())
    .map((key) => required[key]);
}

// records: [{ timestamp: 'yyyy-MM-dd HH:mm:ss', name, date: 'yyyy-MM-dd', makeup }]
// 戻り値: [{ name, absences, makeups }](名前順)
function aggregate(records, month) {
  // 1. 同じ生徒・同じ日は、最後の連絡だけを残す
  const latest = new Map();
  for (const r of records) {
    if (monthOf(r.date) !== month) continue;
    const key = `${normalizeName(r.name)}|${r.date}`;
    const prev = latest.get(key);
    if (!prev || r.timestamp >= prev.timestamp) latest.set(key, r);
  }

  // 2. 生徒ごとに数える。表示名は最後の連絡に書かれた名前
  const students = new Map();
  for (const r of latest.values()) {
    const key = normalizeName(r.name);
    const s = students.get(key) || { name: r.name, absences: 0, makeups: 0, lastTimestamp: '' };
    s.absences += 1;
    if (r.makeup === '希望する') s.makeups += 1;
    if (r.timestamp >= s.lastTimestamp) {
      s.name = r.name;
      s.lastTimestamp = r.timestamp;
    }
    students.set(key, s);
  }

  return [...students.values()]
    .map(({ name, absences, makeups }) => ({ name, absences, makeups }))
    .sort((a, b) => normalizeName(a.name).localeCompare(normalizeName(b.name), 'ja'));
}

// 月次集計シートに書く行。0件の月も1行残して「集計済み」が分かるようにする
function buildSummaryRows(month, results, aggregatedAt) {
  if (results.length === 0) return [[month, NO_RECORD_LABEL, 0, 0, aggregatedAt]];
  return results.map((r) => [month, r.name, r.absences, r.makeups, aggregatedAt]);
}

function buildNotifyMail(classroom, a) {
  const subject = `【${classroom}】欠席連絡: ${a.name} ${formatJapaneseDate(a.date)}`;
  const body = [
    '欠席の連絡が届きました。',
    '',
    `生徒の名前: ${a.name}`,
    `欠席する日: ${formatJapaneseDate(a.date)}`,
    `理由: ${a.reason}`,
    `振替の希望: ${a.makeup}`,
    `連絡事項: ${a.note || '(なし)'}`,
    `送信日時: ${a.timestamp}`,
    '',
    '記録はスプレッドシートの「欠席記録」で確認できます。',
  ].join('\n');
  return { subject, body };
}

function buildMonthlyMail(classroom, month, results, invalidCount = 0) {
  const total = results.reduce((sum, r) => sum + r.absences, 0);
  const subject = `【${classroom}】${formatJapaneseMonth(month)}の欠席集計(${total}件)`;
  const lines =
    total === 0
      ? [`${formatJapaneseMonth(month)}の欠席連絡は0件でした。`]
      : [
          `${formatJapaneseMonth(month)}の欠席は合計${total}件(${results.length}人)でした。`,
          '',
          ...results.map((r) => `・${r.name}: 欠席 ${r.absences}回 / 振替希望 ${r.makeups}件`),
        ];
  if (invalidCount > 0) {
    lines.push('', `※「欠席する日」を読み取れない行が${invalidCount}件あり、集計に含めていません。「欠席記録」を確認してください。`);
  }
  const body = [...lines, '', '「欠席する日」の月で数えています。同じ生徒・同じ日の連絡は1回と数えます。'].join('\n');
  return { subject, body };
}

if (typeof module !== 'undefined') {
  module.exports = {
    STATUS, Q, TIMESTAMP_HEADERS, REASONS, MAKEUP_CHOICES, NO_RECORD_LABEL,
    previousMonth, monthOf, isValidMonth, normalizeDate, normalizeRecordDates, formatJapaneseDate, formatJapaneseMonth,
    normalizeName, sanitizeCell, maskEmails, findColumns, findMissing,
    aggregate, buildSummaryRows, buildNotifyMail, buildMonthlyMail,
  };
}
