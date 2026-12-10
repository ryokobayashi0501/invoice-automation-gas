/**
 * 請求書のメール送付
 *
 * - 送付前に件数と宛先を確認ダイアログで表示する（誤送信防止）
 * - 「送付済」の行は二度と送らない（二重送付防止）
 * - 送付日時をシートに記録する
 */

function sendInvoices() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10 * 1000)) {
    ui.alert('別の処理が実行中です。少し待ってから再実行してください。');
    return;
  }
  try {
    const settings = getSettings();
    const clients = indexBy(readTable(SHEET.CLIENTS), '取引先ID');
    const targets = readTable(SHEET.INVOICES).filter((r) => r['状態'] === STATUS.CREATED && r['PDF']);

    if (!targets.length) {
      ui.alert('送付できる請求（状態が「作成済」）はありません。');
      return;
    }

    const preview = targets
      .map((t) => {
        const c = clients[t['取引先ID']] || {};
        return `・${t['請求番号']}  ${c['名称'] || '?'} <${c['メール'] || '宛先なし'}>  ${formatYen(t['税込合計'])}円`;
      })
      .join('\n');
    const answer = ui.alert('以下を送付します。よろしいですか？', preview, ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;

    let ok = 0;
    const errors = [];
    targets.forEach((t) => {
      try {
        const c = clients[t['取引先ID']];
        if (!c || !c['メール']) throw new Error('取引先のメールアドレスがありません');
        const fileId = extractDriveId(t['PDF']);
        const pdf = DriveApp.getFileById(fileId).getBlob();

        const vars = {
          取引先名: c['名称'],
          担当者: c['担当者'] || 'ご担当者',
          請求番号: t['請求番号'],
          合計: formatYen(t['税込合計']),
          支払期限: Utilities.formatDate(new Date(t['支払期限']), 'Asia/Tokyo', 'yyyy年M月d日'),
          発行者名: settings['発行者名'],
        };
        const subject = fillTemplate(settings['メール件名'] || '【請求書】{{請求番号}}のご送付', vars);
        const body = fillTemplate(settings['メール本文'] || defaultMailBody(), vars);

        MailApp.sendEmail(c['メール'], subject, body, {
          attachments: [pdf],
          name: settings['発行者名'],
          bcc: settings['BCC'] || '',
        });
        // 送信直後に記録して、途中で失敗しても再送しないようにする
        writeCell(SHEET.INVOICES, t._row, '状態', STATUS.SENT);
        writeCell(SHEET.INVOICES, t._row, '送付日時', new Date());
        ok++;
      } catch (e) {
        writeCell(SHEET.INVOICES, t._row, 'エラー', e.message);
        errors.push(`${t['請求番号']}: ${e.message}`);
      }
    });

    logRun('請求書送付', ok, errors.join(' / '));
    if (errors.length) notifyAdmin(`請求書送付で ${errors.length} 件エラー`, new Error(errors.join('\n')));
    ui.alert(`送付 ${ok} 件 / エラー ${errors.length} 件`);
  } finally {
    lock.releaseLock();
  }
}

function fillTemplate(text, vars) {
  return String(text).replace(/{{(.+?)}}/g, (_, k) => (k in vars ? vars[k] : ''));
}

function extractDriveId(url) {
  const m = String(url).match(/[-\w]{25,}/);
  if (!m) throw new Error('PDFのURLからファイルIDを取得できません');
  return m[0];
}

function defaultMailBody() {
  return [
    '{{取引先名}}',
    '{{担当者}} 様',
    '',
    'いつもお世話になっております。{{発行者名}}です。',
    '請求書（{{請求番号}}）をお送りいたします。',
    '',
    'ご請求金額：{{合計}}円（税込）',
    'お支払期限：{{支払期限}}',
    '',
    'ご確認のほど、よろしくお願いいたします。',
  ].join('\n');
}
