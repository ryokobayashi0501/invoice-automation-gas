/**
 * 実行ログ・エラー通知・リトライ
 */

/** 実行ログシートに1行追記する */
function logRun(action, count, note) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET.LOG);
  if (!sheet) return;
  sheet.appendRow([new Date(), Session.getActiveUser().getEmail() || '(不明)', action, count, note || '']);
}

/** 管理者へエラーをメール通知する（通知自体の失敗で本処理を止めない） */
function notifyAdmin(subject, error) {
  try {
    const to = getSettings()['管理者メール'];
    const body = [
      '請求書自動化でエラーが発生しました。',
      '',
      'ファイル: ' + SpreadsheetApp.getActive().getUrl(),
      '内容: ' + (error && error.message ? error.message : String(error)),
      '',
      '対応方法は運用ドキュメント（docs/operations.md）の「障害対応表」を参照してください。',
    ].join('\n');
    MailApp.sendEmail(to, '[請求書自動化] ' + subject, body);
  } catch (e) {
    console.error('管理者通知に失敗', e);
  }
}

/**
 * UrlFetchApp を指数バックオフでリトライする（429 / 5xx のみ）
 */
function fetchWithRetry(url, options, maxRetries) {
  const retries = maxRetries || 3;
  let lastRes;
  for (let i = 0; i <= retries; i++) {
    lastRes = UrlFetchApp.fetch(url, Object.assign({ muteHttpExceptions: true }, options));
    const code = lastRes.getResponseCode();
    if (code !== 429 && code < 500) return lastRes;
    Utilities.sleep(Math.pow(2, i) * 1000);
  }
  return lastRes;
}
