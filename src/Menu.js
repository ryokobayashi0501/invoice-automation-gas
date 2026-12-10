/**
 * カスタムメニューと初期セットアップ
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('請求書')
    .addItem('① 請求書を作成（PDF）', 'createInvoices')
    .addItem('② 作成済みを送付（確認あり）', 'sendInvoices')
    .addSeparator()
    .addItem('取引先の登録番号を確認', 'checkAllRegistrationNumbers')
    .addItem('エラー行を「未作成」に戻す', 'resetErrorRows')
    .addSeparator()
    .addItem('初期セットアップ', 'setupSheets')
    .addToUi();
}

/** シートとヘッダー、設定のひな形を作る（既存シートは上書きしない） */
function setupSheets() {
  const ss = SpreadsheetApp.getActive();
  const defs = {
    [SHEET.INVOICES]: ['請求番号', '取引先ID', '請求日', '支払期限', '件名', '状態', '税込合計', 'PDF', '送付日時', 'エラー'],
    [SHEET.ITEMS]: ['請求番号', '品目', '数量', '単価', '税率'],
    [SHEET.CLIENTS]: ['取引先ID', '名称', '担当者', 'メール', '登録番号', '登録番号確認結果', '確認日'],
    [SHEET.SETTINGS]: ['キー', '値', '説明'],
    [SHEET.LOG]: ['日時', '実行者', '処理', '件数', '備考'],
  };
  Object.keys(defs).forEach((name) => {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, defs[name].length).setValues([defs[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });

  const settings = ss.getSheetByName(SHEET.SETTINGS);
  if (settings.getLastRow() === 1) {
    settings.getRange(2, 1, 10, 3).setValues([
      ['テンプレートDocID', '', '請求書テンプレート（Googleドキュメント）のID'],
      ['保存先フォルダID', '', 'PDFを保存するDriveフォルダのID'],
      ['発行者名', '株式会社サンプル設計', '請求書・メールに表示する社名'],
      ['発行者登録番号', 'T9234567890123', '自社の適格請求書発行事業者登録番号'],
      ['振込先', '〇〇銀行 △△支店 普通 0000000', '請求書に表示'],
      ['管理者メール', '', 'エラー通知の送り先'],
      ['端数処理', 'floor', 'floor=切り捨て / round=四捨五入 / ceil=切り上げ'],
      ['メール件名', '【請求書】{{請求番号}}のご送付', '{{}}で差し込み可'],
      ['BCC', '', '控えを送るアドレス（任意）'],
      ['国税庁API_URL', 'https://web-api.invoice-kohyo.nta.go.jp/1/num', '仕様変更時はここを修正'],
    ]);
  }

  const status = ss.getSheetByName(SHEET.INVOICES).getRange('F2:F');
  status.setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(Object.values(STATUS), true).build()
  );
  SpreadsheetApp.getUi().alert('セットアップが完了しました。「設定」シートを入力してください。');
}

/** エラーになった行を再処理できるよう「未作成」に戻す */
function resetErrorRows() {
  const rows = readTable(SHEET.INVOICES).filter((r) => r['状態'] === STATUS.ERROR);
  rows.forEach((r) => {
    writeCell(SHEET.INVOICES, r._row, '状態', STATUS.NEW);
    writeCell(SHEET.INVOICES, r._row, 'エラー', '');
  });
  SpreadsheetApp.getUi().alert(`${rows.length} 件を「未作成」に戻しました。`);
}
