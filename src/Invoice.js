/**
 * 請求書PDFの作成
 *
 * 「請求一覧」で状態が「未作成」の行を対象に、
 * Googleドキュメントのテンプレートへ差し込み → PDF化 → Drive の「年/月」フォルダへ保存する。
 */

function createInvoices() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10 * 1000)) {
    ui.alert('別の処理が実行中です。少し待ってから再実行してください。');
    return;
  }
  try {
    const settings = getSettings();
    const invoices = readTable(SHEET.INVOICES).filter((r) => r['請求番号'] && r['状態'] === STATUS.NEW);
    if (!invoices.length) {
      ui.alert('「未作成」の請求はありません。');
      return;
    }
    const items = readTable(SHEET.ITEMS);
    const clients = indexBy(readTable(SHEET.CLIENTS), '取引先ID');

    let ok = 0;
    const errors = [];
    invoices.forEach((inv) => {
      try {
        const client = clients[inv['取引先ID']];
        if (!client) throw new Error(`取引先ID「${inv['取引先ID']}」が取引先シートにありません`);
        const myItems = items.filter((it) => it['請求番号'] === inv['請求番号']);
        if (!myItems.length) throw new Error('明細がありません');

        const totals = calcInvoiceTotals(myItems, settings['端数処理'] || 'floor');
        const pdf = buildInvoicePdf(inv, client, totals, settings);

        writeCell(SHEET.INVOICES, inv._row, '税込合計', totals.total);
        writeCell(SHEET.INVOICES, inv._row, 'PDF', pdf.getUrl());
        writeCell(SHEET.INVOICES, inv._row, '状態', STATUS.CREATED);
        writeCell(SHEET.INVOICES, inv._row, 'エラー', '');
        ok++;
      } catch (e) {
        writeCell(SHEET.INVOICES, inv._row, '状態', STATUS.ERROR);
        writeCell(SHEET.INVOICES, inv._row, 'エラー', e.message);
        errors.push(`${inv['請求番号']}: ${e.message}`);
      }
    });

    logRun('請求書作成', ok, errors.join(' / '));
    if (errors.length) notifyAdmin(`請求書作成で ${errors.length} 件エラー`, new Error(errors.join('\n')));
    ui.alert(`作成 ${ok} 件 / エラー ${errors.length} 件` + (errors.length ? '\n\n' + errors.join('\n') : ''));
  } finally {
    lock.releaseLock();
  }
}

/** テンプレートを複製して差し込み、PDF を保存して返す */
function buildInvoicePdf(inv, client, totals, settings) {
  const issueDate = new Date(inv['請求日']);
  const folder = getMonthFolder(settings['保存先フォルダID'], issueDate);
  const fileName = `請求書_${inv['請求番号']}_${client['名称']}`;

  const copy = DriveApp.getFileById(settings['テンプレートDocID']).makeCopy(fileName, folder);
  try {
    const doc = DocumentApp.openById(copy.getId());
    const body = doc.getBody();
    const fmt = (d) => Utilities.formatDate(new Date(d), 'Asia/Tokyo', 'yyyy年M月d日');

    const replacements = {
      '{{請求番号}}': inv['請求番号'],
      '{{請求日}}': fmt(inv['請求日']),
      '{{支払期限}}': fmt(inv['支払期限']),
      '{{件名}}': inv['件名'] || '',
      '{{取引先名}}': client['名称'],
      '{{担当者}}': client['担当者'] ? client['担当者'] + ' 様' : 'ご担当者 様',
      '{{発行者名}}': settings['発行者名'],
      '{{発行者登録番号}}': settings['発行者登録番号'],
      '{{振込先}}': settings['振込先'] || '',
      '{{小計}}': formatYen(totals.subtotal),
      '{{消費税}}': formatYen(totals.tax),
      '{{合計}}': formatYen(totals.total),
      '{{税率内訳}}': totals.rates
        .map((r) => `${r.rate}%対象 ${formatYen(r.subtotal)}円（消費税 ${formatYen(r.tax)}円）`)
        .join('\n'),
    };
    Object.keys(replacements).forEach((k) => body.replaceText(escapeRegex(k), String(replacements[k])));

    fillItemTable(body, totals.lines);
    doc.saveAndClose();

    const pdfBlob = copy.getAs('application/pdf').setName(fileName + '.pdf');
    return folder.createFile(pdfBlob);
  } finally {
    copy.setTrashed(true); // 作業用のドキュメントは残さない
  }
}

/** {{品目}} を含む行をひな形として明細の行数ぶん複製する */
function fillItemTable(body, lines) {
  const found = body.findText(escapeRegex('{{品目}}'));
  if (!found) throw new Error('テンプレートに {{品目}} の表がありません');
  let el = found.getElement();
  while (el && el.getType() !== DocumentApp.ElementType.TABLE_ROW) el = el.getParent();
  const templateRow = el.asTableRow();
  const table = templateRow.getParentTable();
  const startIndex = table.getChildIndex(templateRow);

  lines.forEach((line, i) => {
    const row = table.insertTableRow(startIndex + i + 1, templateRow.copy());
    row.replaceText(escapeRegex('{{品目}}'), line.name + (line.reduced ? ' ※' : ''));
    row.replaceText(escapeRegex('{{数量}}'), String(line.qty));
    row.replaceText(escapeRegex('{{単価}}'), formatYen(line.price));
    row.replaceText(escapeRegex('{{税率}}'), line.rate + '%');
    row.replaceText(escapeRegex('{{金額}}'), formatYen(line.amount));
  });
  table.removeRow(startIndex);
}

/** 保存先フォルダの下に「yyyy/MM」を作って返す */
function getMonthFolder(rootId, date) {
  const root = DriveApp.getFolderById(rootId);
  const y = Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy');
  const m = Utilities.formatDate(date, 'Asia/Tokyo', 'MM');
  return getOrCreateFolder(getOrCreateFolder(root, y), m);
}

function getOrCreateFolder(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function indexBy(rows, key) {
  const map = {};
  rows.forEach((r) => (map[r[key]] = r));
  return map;
}

function escapeRegex(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
