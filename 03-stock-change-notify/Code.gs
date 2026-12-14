/**
* GASデモ3：シート変更 → メール通知＋毎朝のまとめ送信（定期実行）
* 使い方：README.md を参照。設定は「設定」シートで変える。
* 依存ライブラリなし。個人情報・実クライアントデータは使わない。
* サンプル在庫つきなので、自分のデータがなくてもすぐ試せる。
*/

// ---------- シート名・設定 ----------
const SHEET_NAMES = {
config: '設定',
stock: '在庫',
log: '変更ログ',
errors: 'エラーログ',
};

// 設定シート（A列：項目、B列：値）から読む。なければデフォルト値を使う。
const DEFAULT_CONFIG = {
'通知先メールアドレス': '', // 管理者のメール。空欄のままでは送信せず、エラーログに残す
'在庫アラートしきい値': '5', // 在庫数がこの数以下になったら「在庫少なめ」と知らせる
'変更通知ON/OFF': 'ON', // ON 以外は変更時のメールを送らない（ログだけ残る）
'まとめ送信時刻': '08:00', // 毎朝のまとめメールの時刻（setup() でトリガーを作る）
};

// サンプル在庫（ダミーデータ）。テスト専用。
// 商品名, 在庫数, 単価, 備考
const SAMPLE_STOCK = [
['ハンドメイド雑貨A', 12, 2500, '定番'],
['アクセサリーB', 3, 1800, '残りわずか'],
['デザイン資料C', 8, 5000, ''],
['梱包資材D', 2, 800, '発注検討'],
['ハンドメイド雑貨E', 20, 2700, ''],
];

// ---------- メニュー ----------
function onOpen() {
SpreadsheetApp.getUi()
.createMenu('在庫通知')
.addItem('今日のまとめを送る', 'sendDailySummary')
.addItem('サンプル在庫を入れる', 'insertSampleStock')
.addItem('通知テストメールを送る', 'sendTestMail')
.addToUi();
}

// ---------- 初期セットアップ（1回だけ実行） ----------
// 「設定」「在庫」「変更ログ」「エラーログ」を作り、サンプル在庫を入れ、
// 変更検知トリガーと毎朝8時のまとめ送信トリガーを作る。
function setup() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
ensureSheet(ss, SHEET_NAMES.config, [['項目', '値']]);
ensureSheet(ss, SHEET_NAMES.stock,
[['商品名', '在庫数', '単価', '備考']]);
ensureSheet(ss, SHEET_NAMES.log,
[['日時', 'シート', 'セル', '変更内容', '変更者']]);
ensureSheet(ss, SHEET_NAMES.errors, [['日時', '場所', 'メッセージ']]);

const config = getConfig(ss);
writeConfigDefaults(ss, config);
insertSampleStock();

// 既存の同じトリガーがあれば消してから作り直す（重複防止）。
removeTriggers_('onSheetChange');
ScriptApp.newTrigger('onSheetChange')
.forSpreadsheet(ss)
.onEdit()
.create();
removeTriggers_('sendDailySummary');
ScriptApp.newTrigger('sendDailySummary')
.timeBased()
.everyDays(1)
.atHour(8)
.create();
Logger.log('setup 完了：変更検知トリガーと毎朝8時のまとめ送信トリガーを作りました。');
}

// ---------- 変更検知（インストール型トリガーから呼ばれる） ----------
// 「在庫」シートのセルが変わったときに、変更ログへ記録し、管理者へメールする。
// onEdit のシンプルトリガーではメール送信ができないため、setup() で作った
// インストール型トリガーからこの関数を呼ぶ。
function onSheetChange(e) {
try {
if (!e ||!e.range) return;
const sheet = e.range.getSheet();
if (sheet.getName()!== SHEET_NAMES.stock) return;
if (e.range.getRow() <= 1) return; // 見出し行は対象外

const ss = SpreadsheetApp.getActiveSpreadsheet();
const config = getConfig(ss);
const cell = e.range.getA1Notation();
const oldValue = formatEventValue_(e.oldValue);
const newValue = formatEventValue_(e.value);
const user = (e.user && e.user.getEmail()) || '不明';
const changeText = oldValue + ' → ' + newValue;

appendRow_(ss, SHEET_NAMES.log,
[new Date(), SHEET_NAMES.stock, cell, changeText, user]);

if (String(config['変更通知ON/OFF']).toUpperCase()!== 'ON') return;

const to = String(config['通知先メールアドレス'] || '').trim();
if (!to) {
logError_(ss, 'onSheetChange', '通知先メールアドレスが未設定のため送信しませんでした。');
return;
}

const warning = buildStockWarning_(ss, config);
const mail = formatChangeMail({
sheetName: SHEET_NAMES.stock,
cell: cell,
changeText: changeText,
user: user,
warning: warning,
});
MailApp.sendEmail(to, mail.subject, mail.body);
} catch (err) {
try {
logError_(SpreadsheetApp.getActiveSpreadsheet(), 'onSheetChange', String(err));
} catch (ignored) { /* ログにも書けない場合は何もしない */}
}
}

// ---------- 毎朝のまとめ送信（定期実行） ----------
// 今日の変更件数と在庫の少ない商品をまとめて1通のメールにする。
function sendDailySummary() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
try {
const config = getConfig(ss);
const to = String(config['通知先メールアドレス'] || '').trim();
if (!to) {
logError_(ss, 'sendDailySummary', '通知先メールアドレスが未設定のため送信しませんでした。');
return;
}
const todayChanges = countTodayChanges_(ss);
const stockRows = readStockRows_(ss);
const threshold = Number(config['在庫アラートしきい値']) || 5;
const lowStock = buildLowStockList(stockRows, threshold);
const mail = formatSummaryMail({
dateText: formatDate_(new Date()),
todayChanges: todayChanges,
totalItems: stockRows.length,
lowStock: lowStock,
threshold: threshold,
});
MailApp.sendEmail(to, mail.subject, mail.body);
} catch (err) {
logError_(ss, 'sendDailySummary', String(err));
}
}

// ---------- テスト用 ----------
// 通知先メールにテストメールを1通送る。設定が正しいかの確認用。
function sendTestMail() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const config = getConfig(ss);
const to = String(config['通知先メールアドレス'] || '').trim();
if (!to) {
SpreadsheetApp.getUi().alert('「設定」シートの通知先メールアドレスを先に入れてください。');
return;
}
MailApp.sendEmail(to, '在庫通知デモ', 'これはGASデモ3のテストメールです。\nこのメールが届けば、通知先の設定は正しいです。');
SpreadsheetApp.getUi().alert('テストメールを送りました。');
}

// サンプル在庫を「在庫」シートに入れる（見出しの下が空のときだけ）。
function insertSampleStock() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const sheet = ensureSheet(ss, SHEET_NAMES.stock,
[['商品名', '在庫数', '単価', '備考']]);
if (sheet.getLastRow() <= 1) {
sheet.getRange(2, 1, SAMPLE_STOCK.length, SAMPLE_STOCK[0].length)
.setValues(SAMPLE_STOCK);
}
}

// ---------- 純粋関数（ロジックのみ。node での検算用） ----------

// 在庫行（[商品名, 在庫数, 単価, 備考] の配列）から、在庫がしきい値以下の商品を返す。
// 返り値：[{ name, stock, price}]（在庫数の昇順）
function buildLowStockList(rows, threshold) {
return rows
.map(function (r) {
return { name: String(r[0] || ''), stock: Number(r[1]), price: Number(r[2]) || 0};
})
.filter(function (item) {
return item.name!== '' &&!isNaN(item.stock) && item.stock <= threshold;
})
.sort(function (a, b) { return a.stock - b.stock;});
}

// 変更通知メールの件名と本文を作る。
function formatChangeMail(data) {
const subject = '' + data.sheetName + ' ' + data.cell + ' が変更されました';
let body = '在庫シートに変更がありました。\n\n'
+ 'シート：' + data.sheetName + '\n'
+ 'セル：' + data.cell + '\n'
+ '変更：' + data.changeText + '\n'
+ '変更者：' + data.user + '\n';
if (data.warning) body += '\n' + data.warning + '\n';
body += '\n※このメールはGASデモ3「シート変更通知」による自動送信です。';
return { subject: subject, body: body};
}

// 毎朝のまとめメールの件名と本文を作る。
function formatSummaryMail(data) {
const subject = '在庫の変更 ' + data.todayChanges + '件・在庫少なめ ' + data.lowStock.length + '件';
let body = 'おはようございます。本日の在庫まとめです。\n\n'
+ '日付：' + data.dateText + '\n'
+ '本日の変更：' + data.todayChanges + '件\n'
+ '登録商品数：' + data.totalItems + '件\n\n'
+ '■ 在庫少なめ（' + data.threshold + '個以下）\n';
if (data.lowStock.length === 0) {
body += 'なし\n';
} else {
data.lowStock.forEach(function (item) {
body += '・' + item.name + '：残り' + item.stock + '個（単価 ¥' + item.price.toLocaleString() + '）\n';
});
}
body += '\n※このメールはGASデモ3「毎朝のまとめ送信」による自動送信です。';
return { subject: subject, body: body};
}

// ---------- 内部ヘルパー ----------

// シートがなければ作り、見出しがなければ入れる。シートを返す。
function ensureSheet(ss, name, header) {
let sheet = ss.getSheetByName(name);
if (!sheet) {
sheet = ss.insertSheet(name);
sheet.getRange(1, 1, 1, header[0].length).setValues(header);
}
return sheet;
}

// 「設定」シートを {項目： 値} の形で読む。
function getConfig(ss) {
const config = {};
Object.keys(DEFAULT_CONFIG).forEach(function (key) {
config[key] = DEFAULT_CONFIG[key];
});
const sheet = ss.getSheetByName(SHEET_NAMES.config);
if (!sheet) return config;
const lastRow = sheet.getLastRow();
if (lastRow < 2) return config;
const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
values.forEach(function (row) {
if (row[0]) config[String(row[0])] = row[1];
});
return config;
}

// 「設定」シートにデフォルト項目がなければ書き足す（既存の値は変えない）。
function writeConfigDefaults(ss, config) {
const sheet = ss.getSheetByName(SHEET_NAMES.config);
if (!sheet) return;
const existing = {};
const lastRow = sheet.getLastRow();
if (lastRow >= 2) {
sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(function (row) {
existing[String(row[0])] = true;
});
}
Object.keys(DEFAULT_CONFIG).forEach(function (key) {
if (!existing[key]) {
sheet.appendRow([key, DEFAULT_CONFIG[key]]);
}
});
}

// 在庫シートのデータ行（見出しを除く）を 2次元配列で読む。
function readStockRows_(ss) {
const sheet = ss.getSheetByName(SHEET_NAMES.stock);
if (!sheet || sheet.getLastRow() <= 1) return [];
return sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
}

// 在庫シートから在庫アラート文を作る（在庫少なめの商品があるときだけ）。
function buildStockWarning_(ss, config) {
const threshold = Number(config['在庫アラートしきい値']) || 5;
const lowStock = buildLowStockList(readStockRows_(ss), threshold);
if (lowStock.length === 0) return '';
return '' + lowStock.map(function (item) {
return item.name + '（残り' + item.stock + '個）';
}).join('、');
}

// 「変更ログ」から今日の日付の変更件数を数える。
function countTodayChanges_(ss) {
const sheet = ss.getSheetByName(SHEET_NAMES.log);
if (!sheet || sheet.getLastRow() <= 1) return 0;
const today = formatDate_(new Date());
const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
return values.filter(function (row) {
return formatDate_(new Date(row[0])) === today;
}).length;
}

// イベント値を表示用に整える（数値は「3.0」→「3」のように整数表記にする）。
function formatEventValue_(v) {
if (v === undefined) return '（空欄）';
const s = String(v);
const n = Number(s);
return (s.trim() !== '' && !isNaN(n) && Number.isInteger(n))? String(n): s;
}

// 日付を yyyy/MM/dd の文字列にする。
function formatDate_(date) {
return Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy/MM/dd');
}

// シートの末尾に1行足す。
function appendRow_(ss, sheetName, row) {
const sheet = ss.getSheetByName(sheetName);
if (sheet) sheet.appendRow(row);
}

// 「エラーログ」に1行書く。
function logError_(ss, where, message) {
try {
appendRow_(ss, SHEET_NAMES.errors, [new Date(), where, message]);
} catch (ignored) { /* ログに書けない場合は何もしない */}
}

// 指定した関数名のトリガーをすべて消す（重複防止）。
function removeTriggers_(functionName) {
ScriptApp.getProjectTriggers().forEach(function (trigger) {
if (trigger.getHandlerFunction() === functionName) {
ScriptApp.deleteTrigger(trigger);
}
});
}
