/**
* GASデモ1：問い合わせフォーム → シート記録 → 自動返信メール
* 使い方：README.md を参照。設定は「設定」シートで変える。
* 依存ライブラリなし。個人情報・実クライアントデータは使わない。
*/

// ---------- 設定 ----------
// 設定シート（A列：項目、B列：値）から読む。なければデフォルト値を使う。
const SHEET_NAMES = {
config: '設定',
log: '受付一覧',
errors: 'エラーログ',
};

const DEFAULT_CONFIG = {
'管理者メール': '', // setup後に設定シートへ自分のアドレスを入れる
'自動返信の件名': 'お問い合わせを受け付けました',
'自動返信の文頭': 'お問い合わせありがとうございます。以下の内容で受け付けました。',
'管理者通知の件名': 'お問い合わせがありました',
};

// ---------- 初期セットアップ（1回だけ実行） ----------
function setup() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
ensureSheet(ss, SHEET_NAMES.config, [['項目', '値']]);
ensureSheet(ss, SHEET_NAMES.log,
[['受付日時', '受付番号', 'お名前', 'メールアドレス', '件名', '内容']]);
ensureSheet(ss, SHEET_NAMES.errors, [['日時', '場所', 'メッセージ']]);

// 設定シートの初期値を入れる（既に入っている値は上書きしない）
const configSheet = ss.getSheetByName(SHEET_NAMES.config);
Object.keys(DEFAULT_CONFIG).forEach(function (key) {
if (findConfigRow(configSheet, key) === -1) {
configSheet.appendRow([key, DEFAULT_CONFIG[key]]);
}
});

// フォーム送信時トリガーを作る（重複して作らない）
const already = ScriptApp.getProjectTriggers().some(function (t) {
return t.getHandlerFunction() === 'onFormSubmit';
});
if (!already) {
ScriptApp.newTrigger('onFormSubmit')
.forSpreadsheet(ss)
.onFormSubmit()
.create();
}
SpreadsheetApp.getUi().alert('セットアップ完了。「設定」シートの管理者メールを入れてください。');
}

function ensureSheet(ss, name, header) {
let sheet = ss.getSheetByName(name);
if (!sheet) {
sheet = ss.insertSheet(name);
sheet.getRange(1, 1, 1, header[0].length).setValues(header);
sheet.setFrozenRows(1);
}
return sheet;
}

// ---------- フォーム送信時の処理 ----------
function onFormSubmit(e) {
try {
const values = e.namedValues; // { 質問: [回答],...} の形
const name = firstValue(values, ['お名前', '名前', '氏名']);
const email = firstValue(values, ['メールアドレス', 'メール', 'Email']);
const subject = firstValue(values, ['件名', 'タイトル', '用件']);
const body = firstValue(values, ['内容', 'お問い合わせ内容', 'メッセージ', '詳細']);

if (!email || email.indexOf('@') === -1) {
throw new Error('メールアドレスが取得できませんでした: ' + email);
}

const ss = SpreadsheetApp.getActiveSpreadsheet();
const receiptNo = makeReceiptNo();
const now = new Date();

// 1. シートに記録する
const logSheet = ss.getSheetByName(SHEET_NAMES.log);
logSheet.appendRow([now, receiptNo, name, email, subject, body]);

// 2. 送信者へ自動返信する
const config = readConfig(ss);
const replySubject = config['自動返信の件名'];
const replyBody = [
config['自動返信の文頭'],
'',
'受付番号：' + receiptNo,
'受付日時：' + Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'),
'お名前：' + name,
'件名：' + subject,
'内容：' + body,
'',
'内容を確認のうえ、改めてご連絡いたします。',
'このメールは自動送信です。',
].join('\n');
GmailApp.sendEmail(email, replySubject, replyBody);

// 3. 管理者へ通知する（管理者メールが未設定なら通知だけ飛ばす）
const admin = config['管理者メール'];
if (admin) {
GmailApp.sendEmail(admin, config['管理者通知の件名'],
'新規のお問い合わせがありました。\n\n受付番号：' + receiptNo
+ '\nお名前：' + name + '\nメール：' + email
+ '\n件名：' + subject + '\n内容：' + body);
}
} catch (err) {
logError('onFormSubmit', err);
// 送信者への返信が失敗しても、ここでは再送しない。
// エラーログを見て原因を確認し、手動で対応する。
}
}

// ---------- ヘルパー ----------
function firstValue(namedValues, candidates) {
for (let i = 0; i < candidates.length; i++) {
const v = namedValues[candidates[i]];
if (v && v[0]) return String(v[0]).trim();
}
return '';
}

function makeReceiptNo() {
// 例：R-20261120-1930-123（日時＋乱数3桁）。連番管理より衝突しにくい簡易版。
const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmm');
const rand = String(Math.floor(Math.random() * 900) + 100);
return 'R-' + stamp + '-' + rand;
}

function readConfig(ss) {
const sheet = ss.getSheetByName(SHEET_NAMES.config);
const config = Object.assign({}, DEFAULT_CONFIG);
if (!sheet) return config;
const rows = sheet.getDataRange().getValues();
rows.forEach(function (row) {
if (row[0] && config.hasOwnProperty(row[0])) config[row[0]] = String(row[1]);
});
return config;
}

function findConfigRow(sheet, key) {
const values = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
for (let i = 0; i < values.length; i++) {
if (values[i][0] === key) return i + 1;
}
return -1;
}

function logError(where, err) {
try {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const sheet = ss.getSheetByName(SHEET_NAMES.errors);
if (sheet) sheet.appendRow([new Date(), where, String(err && err.message? err.message: err)]);
} catch (e) {
// ログ書き込み自体が失敗した場合は何もしない
}
}
