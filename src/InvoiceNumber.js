/**
 * 適格請求書発行事業者の登録番号チェック
 *
 * 1. 形式チェック（T + 13桁）とチェックデジット検証 … オフラインで即時にできる
 * 2. 国税庁「適格請求書発行事業者公表サイト」Web-API での照合 … アプリケーションIDがある場合のみ
 *
 * ※ Web-API の利用には国税庁へのアプリケーションID申請が必要。
 *   エンドポイントやパラメータは公式の仕様書で最新版を確認すること（設定シートで変更可能にしてある）。
 */

/**
 * 法人番号・登録番号の13桁のチェックデジットを検証する。
 * 先頭1桁 = 9 - (Σ(下位12桁を下から数えた n 桁目 × (n が奇数なら1, 偶数なら2)) mod 9)
 */
function validateRegistrationNumberFormat(value) {
  const s = String(value || '').trim().toUpperCase().replace(/[-\s]/g, '');
  if (!/^T\d{13}$/.test(s)) return { ok: false, normalized: s, reason: '形式不正（T＋13桁の数字）' };
  const digits = s.slice(1);
  const check = Number(digits[0]);
  const body = digits.slice(1); // 12桁
  let sum = 0;
  for (let n = 1; n <= 12; n++) {
    const p = Number(body[12 - n]);
    sum += p * (n % 2 === 1 ? 1 : 2);
  }
  const expected = 9 - (sum % 9);
  if (check !== expected) return { ok: false, normalized: s, reason: 'チェックデジット不一致' };
  return { ok: true, normalized: s, reason: '' };
}

/** 国税庁 Web-API で登録状況を照会する（GAS 実行時のみ） */
function lookupRegistrationNumber(number, settings) {
  const appId = getSecret('NTA_APP_ID');
  if (!appId) return { status: 'SKIPPED', message: 'アプリケーションID未設定のため形式チェックのみ' };

  const base = settings['国税庁API_URL'] || 'https://web-api.invoice-kohyo.nta.go.jp/1/num';
  const url = `${base}?id=${encodeURIComponent(appId)}&number=${encodeURIComponent(number)}&type=21&history=0`;
  const res = fetchWithRetry(url, { method: 'get', muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) {
    return { status: 'ERROR', message: `API応答 ${res.getResponseCode()}` };
  }
  const json = JSON.parse(res.getContentText());
  const hit = (json.announcement || [])[0];
  if (!hit) return { status: 'NOT_FOUND', message: '公表サイトに該当なし' };
  // 取消・失効の日付が入っていれば無効
  if (hit.disposalDate || hit.expireDate) {
    return { status: 'INVALID', message: `取消/失効あり（${hit.disposalDate || hit.expireDate}）`, name: hit.name };
  }
  return { status: 'VALID', message: '有効', name: hit.name };
}

/** メニュー：取引先シートの登録番号をまとめて確認する */
function checkAllRegistrationNumbers() {
  const settings = getSettings();
  const clients = readTable(SHEET.CLIENTS);
  let warn = 0;
  clients.forEach((c) => {
    if (!c['登録番号']) {
      writeCell(SHEET.CLIENTS, c._row, '登録番号確認結果', '未登録（免税事業者の可能性）');
      return;
    }
    const fmt = validateRegistrationNumberFormat(c['登録番号']);
    let result;
    if (!fmt.ok) {
      result = '⚠ ' + fmt.reason;
      warn++;
    } else {
      const api = lookupRegistrationNumber(fmt.normalized, settings);
      result = api.status === 'VALID' || api.status === 'SKIPPED' ? '✓ ' + api.message : '⚠ ' + api.message;
      if (result.startsWith('⚠')) warn++;
    }
    writeCell(SHEET.CLIENTS, c._row, '登録番号確認結果', result);
    writeCell(SHEET.CLIENTS, c._row, '確認日', new Date());
  });
  logRun('登録番号確認', clients.length, warn ? `警告 ${warn} 件` : '');
  SpreadsheetApp.getUi().alert(`確認しました（${clients.length}件、警告 ${warn}件）`);
}

if (typeof module !== 'undefined') module.exports = { validateRegistrationNumberFormat };
