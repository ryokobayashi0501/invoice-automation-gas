/**
 * 金額計算（純粋関数のみ。Node.js でもテストできるよう GAS の API は使わない）
 *
 * 適格請求書の記載要件に合わせ、消費税は「税率ごとに合計してから1回だけ端数処理」する。
 * 端数処理は切り捨て（設定で変更する場合は roundingMode を渡す）。
 */

/**
 * @param {{品目:string, 数量:number, 単価:number, 税率:number}[]} items 税率は 10 / 8 のように%で
 * @param {'floor'|'round'|'ceil'} roundingMode
 */
function calcInvoiceTotals(items, roundingMode) {
  const round = { floor: Math.floor, round: Math.round, ceil: Math.ceil }[roundingMode || 'floor'];
  if (!round) throw new Error('端数処理の指定が不正です: ' + roundingMode);

  const byRate = {};
  const lines = items.map((it) => {
    const qty = Number(it['数量']);
    const price = Number(it['単価']);
    const rate = Number(it['税率']);
    if (!Number.isFinite(qty) || !Number.isFinite(price)) throw new Error(`数量・単価が数値ではありません: ${it['品目']}`);
    if (rate !== 10 && rate !== 8) throw new Error(`税率は10か8で入力してください: ${it['品目']}`);
    const amount = qty * price;
    byRate[rate] = (byRate[rate] || 0) + amount;
    return { name: it['品目'], qty: qty, price: price, rate: rate, amount: amount, reduced: rate === 8 };
  });

  const rates = Object.keys(byRate).map(Number).sort((a, b) => b - a).map((rate) => {
    const subtotal = byRate[rate];
    const tax = round((subtotal * rate) / 100);
    return { rate: rate, subtotal: subtotal, tax: tax };
  });

  const subtotal = rates.reduce((s, r) => s + r.subtotal, 0);
  const tax = rates.reduce((s, r) => s + r.tax, 0);
  return { lines: lines, rates: rates, subtotal: subtotal, tax: tax, total: subtotal + tax };
}

/** 3桁区切り（円記号なし） */
function formatYen(n) {
  return String(Math.trunc(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

if (typeof module !== 'undefined') module.exports = { calcInvoiceTotals, formatYen };
