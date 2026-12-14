/**
* GASデモ2：CSV取込 → 整形 → 月次集計シート
* 使い方：README.md を参照。設定は「設定」シートで変える。
* 依存ライブラリなし。個人情報・実クライアントデータは使わない。
* サンプルCSV内蔵なので、Driveにファイルがなくても「サンプルで試す」で動く。
*/

// ---------- 設定 ----------
// 設定シート（A列：項目、B列：値）から読む。なければデフォルト値を使う。
const SHEET_NAMES = {
config: '設定',
detail: '明細',
monthly: '月次集計',
errors: 'エラーログ',
};

const DEFAULT_CONFIG = {
'CSVファイル名': '売上.csv', // DriveにあるCSVのファイル名。サンプルで試す場合は不要
'日付の列名': '日付',
'カテゴリの列名': 'カテゴリ',
'品目・内容の列名': '内容',
'金額の列名': '金額',
};

// ダミーのサンプルCSV（2026年10〜11月、3カテゴリ、12行）。テスト専用。
const SAMPLE_CSV = [
'日付,カテゴリ,内容,金額',
'2026/10/03,物販,ハンドメイド雑貨,2500',
'2026/10/05,物販,ハンドメイド雑貨,1800',
'2026/10/12,サービス,デザイン相談,8000',
'2026/10/20,物販,アクセサリー,3200',
'2026/10/28,サービス,資料作成,5000',
'2026/11/02,物販,ハンドメイド雑貨,2700',
'2026/11/04,サービス,デザイン相談,8000',
'2026/11/09,その他,送料,800',
'2026/11/11,物販,アクセサリー,3500',
'2026/11/15,サービス,資料作成,6000',
'2026/11/18,物販,ハンドメイド雑貨,"2,900"',
'2026/11/20,その他,梱包資材,1200',
].join('\n');

// ---------- メニュー ----------
function onOpen() {
SpreadsheetApp.getUi()
.createMenu('CSV取込')
.addItem('CSVファイルを取り込む', 'importCsv')
.addItem('サンプルCSVで試す', 'importSampleCsv')
.addItem('月次集計だけ作り直す', 'rebuildMonthly')
.addToUi();
}

// ---------- 初期セットアップ（1回だけ実行） ----------
function setup() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
ensureSheet(ss, SHEET_NAMES.config, [['項目', '値']]);
ensureSheet(ss, SHEET_NAMES.detail,
[['日付', '年月', 'カテゴリ', '内容', '金額']]);
ensureSheet(ss, SHEET_NAMES.monthly,
[['年月', 'カテゴリ', '件数', '合計金額']]);
ensureSheet(ss, SHEET_NAMES.errors, [['日時', '場所', 'メッセージ']]);

const configSheet = ss.getSheetByName(SHEET_NAMES.config);
Object.keys(DEFAULT_CONFIG).forEach(function (key) {
if (findConfigRow(configSheet, key) === -1) {
configSheet.appendRow([key, DEFAULT_CONFIG[key]]);
}
});
SpreadsheetApp.getUi().alert('セットアップ完了。メニュー「CSV取込」から「サンプルCSVで試す」を選んでください。');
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

// ---------- 取込（本体） ----------
function importCsv() {
try {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const config = readConfig(ss);
const files = DriveApp.getFilesByName(config['CSVファイル名']);
if (!files.hasNext()) {
throw new Error('Driveに「' + config['CSVファイル名'] + '」が見つかりません。ファイル名を確認するか、サンプルCSVで試してください。');
}
const text = files.next().getBlob().getDataAsString('UTF-8');
const result = importCsvText(ss, config, text);
SpreadsheetApp.getUi().alert(
'取込完了：' + result.imported + '件を取り込み、'
+ result.skipped + '件をスキップしました。\n月次集計を作り直しました。');
} catch (err) {
logError('importCsv', err);
SpreadsheetApp.getUi().alert('取込に失敗しました：' + err.message + '\nエラーログを確認してください。');
}
}

function importSampleCsv() {
try {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const config = readConfig(ss);
const result = importCsvText(ss, config, SAMPLE_CSV);
SpreadsheetApp.getUi().alert(
'サンプル取込完了：' + result.imported + '件を取り込みました。\n「明細」と「月次集計」を確認してください。');
} catch (err) {
logError('importSampleCsv', err);
SpreadsheetApp.getUi().alert('サンプル取込に失敗しました：' + err.message);
}
}

// CSVテキストを整形して「明細」へ入れ、「月次集計」を作り直す。共通処理。
function importCsvText(ss, config, text) {
const rows = Utilities.parseCsv(text);
if (rows.length < 2) throw new Error('CSVに行がありません。見出し＋1行以上が必要です。');

// 見出し行を探す（1行目が表記ゆれの見出しでなければ、2行目まで探す）
let headerRow = -1;
let col = null;
for (let i = 0; i < Math.min(2, rows.length); i++) {
col = mapColumns(rows[i], config);
if (col) { headerRow = i; break;}
}
if (!col) throw new Error('見出しに「' + config['日付の列名'] + '」と「' + config['金額の列名'] + '」が見つかりません。設定シートの列名を確認してください。');

const detail = [];
let skipped = 0;
for (let i = headerRow + 1; i < rows.length; i++) {
const r = rows[i];
if (!r || r.join('').trim() === '') continue; // 空行は飛ばす
const date = parseDate(String(r[col.date] || '').trim());
const amount = parseAmount(String(r[col.amount] || '').trim());
if (!date || isNaN(amount)) { skipped++; continue;} // 日付か金額が読めない行はスキップ
const category = String(r[col.category] || '未分類').trim() || '未分類';
const item = String(r[col.item] || '').trim();
const ym = Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy-MM');
detail.push([date, ym, category, item, amount]);
}
if (detail.length === 0) throw new Error('取り込める行がありませんでした。日付と金額の形式を確認してください。');

// 明細は取込のたびに入れ替える（重複防止）。納品時は「追記する」運用に変えられる。
const detailSheet = ss.getSheetByName(SHEET_NAMES.detail);
detailSheet.getRange(2, 1, Math.max(detailSheet.getLastRow() - 1, 1), 5).clearContent();
detailSheet.getRange(2, 2, detail.length, 1).setNumberFormat('@'); // 年月は文字列のまま保持する（日付に自動変換させない）
detailSheet.getRange(2, 1, detail.length, 5).setValues(detail);
detailSheet.getRange(2, 1, detail.length, 1).setNumberFormat('yyyy/MM/dd');
detailSheet.getRange(2, 5, detail.length, 1).setNumberFormat('#,##0');

rebuildMonthly();
return { imported: detail.length, skipped: skipped};
}

// ---------- 月次集計 ----------
function rebuildMonthly() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const detailSheet = ss.getSheetByName(SHEET_NAMES.detail);
const monthlySheet = ss.getSheetByName(SHEET_NAMES.monthly);
const values = detailSheet.getDataRange().getValues().slice(1); // 見出しを除く

// 年月 × カテゴリで集計する
const agg = {}; // 'YYYY-MM|カテゴリ' -> { ym, category, count, total}
values.forEach(function (r) {
if (!r[1] || r[4] === '' || r[4] == null) return;
const key = r[1] + '|' + r[2];
if (!agg[key]) agg[key] = { ym: r[1], category: r[2], count: 0, total: 0};
agg[key].count += 1;
agg[key].total += Number(r[4]) || 0;
});

const keys = Object.keys(agg).sort();
const out = keys.map(function (k) {
return [agg[k].ym, agg[k].category, agg[k].count, agg[k].total];
});
// 月ごとの合計行を付ける
const months = {};
out.forEach(function (r) {
if (!months[r[0]]) months[r[0]] = { count: 0, total: 0};
months[r[0]].count += r[2];
months[r[0]].total += r[3];
});
Object.keys(months).sort().forEach(function (m) {
out.push([m, '', months[m].count, months[m].total]);
});

monthlySheet.getRange(2, 1, Math.max(monthlySheet.getLastRow() - 1, 1), 4).clearContent();
if (out.length > 0) {
monthlySheet.getRange(2, 1, out.length, 1).setNumberFormat('@'); // 年月は文字列のまま保持する
monthlySheet.getRange(2, 1, out.length, 4).setValues(out);
monthlySheet.getRange(2, 4, out.length, 1).setNumberFormat('#,##0');
}
}

// ---------- ヘルパー ----------
function mapColumns(header, config) {
// 表記ゆれに対応：列名の前後の空白を除き、設定の列名と一致する列を探す。
const norm = header.map(function (h) { return String(h || '').trim();});
const find = function (name) {
const idx = norm.indexOf(name.trim());
return idx === -1? -1: idx;
};
const date = find(config['日付の列名']);
const amount = find(config['金額の列名']);
if (date === -1 || amount === -1) return null;
return {
date: date,
amount: amount,
category: find(config['カテゴリの列名']),
item: find(config['品目・内容の列名']),
};
}

function parseDate(s) {
if (!s) return null;
// 2026/10/03、2026-10-03、2026.10.3、10/3（当年扱い）に対応する。
const m = s.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
const m2 = s.match(/^(\d{1,2})[\/\-.](\d{1,2})$/);
if (m2) return new Date(new Date().getFullYear(), Number(m2[1]) - 1, Number(m2[2]));
const d = new Date(s);
return isNaN(d.getTime())? null: d;
}

function parseAmount(s) {
if (s === '' || s == null) return NaN;
// ¥、カンマ、空白を除く。「2,900」→ 2900、「¥1,200」→ 1200。
const n = Number(String(s).replace(/[¥,，\s]/g, ''));
return n;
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
