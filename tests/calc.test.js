const test = require('node:test');
const assert = require('node:assert');
const { calcInvoiceTotals, formatYen } = require('../src/Calc.js');

test('税率10%のみ：設計事務所の月次請求（INV-2026-1201）', () => {
  const r = calcInvoiceTotals([
    { 品目: '設計監理業務（11月分）', 数量: 1, 単価: 180000, 税率: 10 },
    { 品目: '図面出力・製本', 数量: 4, 単価: 2500, 税率: 10 },
  ]);
  assert.strictEqual(r.subtotal, 190000);
  assert.strictEqual(r.tax, 19000);
  assert.strictEqual(r.total, 209000);
});

test('10%と8%（軽減税率）の混在は税率ごとに1回だけ端数処理する（INV-2026-1202）', () => {
  const r = calcInvoiceTotals([
    { 品目: '基本設計', 数量: 1, 単価: 350000, 税率: 10 },
    { 品目: '打合せ用茶菓', 数量: 1, 単価: 1999, 税率: 8 },
  ]);
  assert.deepStrictEqual(r.rates.map((x) => [x.rate, x.subtotal, x.tax]), [[10, 350000, 35000], [8, 1999, 159]]);
  assert.strictEqual(r.total, 387158);
  assert.strictEqual(r.lines[1].reduced, true);
});

test('端数処理の切り替え（floor / round / ceil）', () => {
  const items = [{ 品目: 'x', 数量: 1, 単価: 1999, 税率: 8 }]; // 159.92
  assert.strictEqual(calcInvoiceTotals(items, 'floor').tax, 159);
  assert.strictEqual(calcInvoiceTotals(items, 'round').tax, 160);
  assert.strictEqual(calcInvoiceTotals(items, 'ceil').tax, 160);
  assert.throws(() => calcInvoiceTotals(items, 'bankers'), /端数処理/);
});

test('入力ミスはエラーにする', () => {
  assert.throws(() => calcInvoiceTotals([{ 品目: 'x', 数量: 1, 単価: 100, 税率: 5 }]), /税率/);
  assert.throws(() => calcInvoiceTotals([{ 品目: 'x', 数量: 'abc', 単価: 100, 税率: 10 }]), /数値/);
});

test('3桁区切り', () => {
  assert.strictEqual(formatYen(387158), '387,158');
  assert.strictEqual(formatYen(0), '0');
});
