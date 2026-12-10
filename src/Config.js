/**
 * 設定まわり。値はすべて「設定」シートで変更できる（コードを触らずに運用できるように）。
 * APIキーなどの秘密情報だけはスクリプトプロパティに置く。
 */

const SHEET = {
  INVOICES: '請求一覧',
  ITEMS: '明細',
  CLIENTS: '取引先',
  SETTINGS: '設定',
  LOG: '実行ログ',
};

const STATUS = {
  NEW: '未作成',
  CREATED: '作成済',
  SENT: '送付済',
  ERROR: 'エラー',
};

/** 設定シート（A列=キー, B列=値）を読み込む */
function getSettings() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  if (!sheet) throw new Error('「設定」シートがありません。メニューの「初期セットアップ」を実行してください。');
  const values = sheet.getDataRange().getValues();
  const settings = {};
  values.slice(1).forEach(([key, value]) => {
    if (key) settings[String(key).trim()] = value;
  });
  const required = ['テンプレートDocID', '保存先フォルダID', '発行者名', '発行者登録番号', '管理者メール'];
  const missing = required.filter((k) => !settings[k]);
  if (missing.length) throw new Error('設定が未入力です: ' + missing.join(', '));
  return settings;
}

/** スクリプトプロパティから秘密情報を読む（コードに直接書かない） */
function getSecret(key) {
  return PropertiesService.getScriptProperties().getProperty(key);
}

/** シートを「ヘッダー名 → 値」のオブジェクト配列として読む */
function readTable(sheetName) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  return values.slice(1).map((row, i) => {
    const obj = { _row: i + 2 };
    headers.forEach((h, j) => (obj[h] = row[j]));
    return obj;
  });
}

/** 指定行の特定列（ヘッダー名）を更新する */
function writeCell(sheetName, rowNumber, header, value) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(sheetName);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = headers.indexOf(header) + 1;
  if (col === 0) throw new Error(`列「${header}」が ${sheetName} にありません`);
  sheet.getRange(rowNumber, col).setValue(value);
}
