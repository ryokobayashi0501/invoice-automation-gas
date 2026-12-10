const test = require('node:test');
const assert = require('node:assert');
const { validateRegistrationNumberFormat: v } = require('../src/InvoiceNumber.js');

test('チェックデジットが正しい番号は OK', () => {
  assert.strictEqual(v('T7123456789012').ok, true);
  assert.strictEqual(v('t7-1234-5678-9012').ok, true); // 小文字・ハイフンも正規化
});

test('先頭の1桁（チェックデジット）が違えば打ち間違いとして検出する', () => {
  const r = v('T1123456789012');
  assert.strictEqual(r.ok, false);
  assert.match(r.reason, /チェックデジット/);
});

test('形式が違うものは形式不正', () => {
  assert.match(v('1234567890123').reason, /形式不正/);
  assert.match(v('T12345').reason, /形式不正/);
  assert.match(v('').reason, /形式不正/);
});
