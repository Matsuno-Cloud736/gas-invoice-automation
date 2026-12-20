// テスト:  npm test   (Node.js 18 以上。Google のサービスは使わない)
const test = require('node:test');
const assert = require('node:assert/strict');
const L = require('../src/InvoiceLogic.js');

const HEADER = ['受注日', '顧客ID', '品名', '数量', '単価', '税率', '請求済'];

test('受注データの読み込みと入力チェック', () => {
  const { orders, errors } = L.parseOrders([
    HEADER,
    [new Date(2026, 10, 5), 'C001', '保守', 1, 30000, 10, false],
    [new Date(2026, 10, 6), 'C001', 'お菓子', 3, 1080, '8%', ''],
    ['', '', '', '', '', '', ''],                          // 空行は無視
    [new Date(2026, 10, 7), '', '品名あり', 1.5, 100, 5, false] // 誤りのある行
  ]);
  assert.equal(orders.length, 2);
  assert.equal(orders[1].taxRate, 8);
  assert.equal(errors.length, 1);
  assert.equal(errors[0].line, 5);
  assert.match(errors[0].message, /顧客IDが空/);
  assert.match(errors[0].message, /数量は1以上の整数/);
  assert.match(errors[0].message, /税率は10か8/);
});

test('必要な列が無いとエラー', () => {
  assert.throws(() => L.parseOrders([['受注日', '顧客ID']]), /必要な列がありません/);
});

test('対象月・未請求のものだけ顧客ごとにまとめる', () => {
  const base = { item: 'x', quantity: 1, unitPrice: 100, taxRate: 10 };
  const groups = L.groupUnbilledByCustomer([
    { ...base, customerId: 'A', date: new Date(2026, 10, 1), billed: false },
    { ...base, customerId: 'A', date: new Date(2026, 10, 30), billed: true },  // 請求済み
    { ...base, customerId: 'B', date: new Date(2026, 11, 1), billed: false },  // 別の月
    { ...base, customerId: 'C', date: new Date(2026, 10, 15), billed: false }
  ], '2026-11');
  assert.deepEqual(Object.keys(groups).sort(), ['A', 'C']);
  assert.equal(groups.A.length, 1);
});

test('消費税は税率ごとに1回だけ端数処理する (インボイス制度)', () => {
  const calc = L.calcInvoice([
    { item: 'a', quantity: 1, unitPrice: 333, taxRate: 10 },
    { item: 'b', quantity: 1, unitPrice: 333, taxRate: 10 },
    { item: 'c', quantity: 3, unitPrice: 105, taxRate: 8 }
  ], 'floor');
  // 10%: 666 → 66.6 → 66円 (明細ごとに切り捨てると 33+33=66 だが、ここでは合計で処理)
  // 8% : 315 → 25.2 → 25円
  assert.deepEqual(calc.rates.map(r => [r.rate, r.subtotal, r.tax]), [[10, 666, 66], [8, 315, 25]]);
  assert.equal(calc.subtotal, 981);
  assert.equal(calc.tax, 91);
  assert.equal(calc.total, 1072);
});

test('端数処理の切り替え', () => {
  const lines = [{ item: 'a', quantity: 1, unitPrice: 105, taxRate: 10 }]; // 10.5
  assert.equal(L.calcInvoice(lines, 'floor').tax, 10);
  assert.equal(L.calcInvoice(lines, 'ceil').tax, 11);
  assert.equal(L.calcInvoice(lines, 'round').tax, 11);
  assert.throws(() => L.calcInvoice(lines, 'bankers'), /端数処理/);
});

test('8% の対象が無ければ 10% の行だけになる', () => {
  const calc = L.calcInvoice([{ item: 'a', quantity: 2, unitPrice: 1000, taxRate: 10 }]);
  assert.equal(calc.rates.length, 1);
  assert.equal(calc.total, 2200);
});

test('請求書番号・支払期限・金額表示', () => {
  assert.equal(L.buildInvoiceNumber('INV', '2026-11', 'C001', 7), 'INV-202611-C001-007');
  assert.equal(L.dueDateOf('2026-11'), '2026-12-31');
  assert.equal(L.dueDateOf('2027-01'), '2027-02-28');
  assert.equal(L.dueDateOf('2027-12'), '2028-01-31');
  assert.equal(L.formatYen(1234567), '¥1,234,567');
});

test('請求書 HTML に適格請求書の記載事項が入り、入力は無害化される', () => {
  const calc = L.calcInvoice([
    { date: new Date(2026, 10, 5), item: '<b>保守</b>', quantity: 1, unitPrice: 30000, taxRate: 10 },
    { date: new Date(2026, 10, 6), item: 'お菓子', quantity: 2, unitPrice: 1500, taxRate: 8 }
  ]);
  const html = L.renderInvoiceHtml(
    { number: 'INV-202611-C001-001', issueDate: '2026-12-01', dueDate: '2026-12-31', calc },
    { name: 'サンプル株式会社', honorific: '御中' },
    { name: '屋号', registrationNumber: 'T1234567890123', address: '東京都', bankAccount: '〇〇銀行' }
  );
  assert.match(html, /T1234567890123/);
  assert.match(html, /10%対象/);
  assert.match(html, /8%対象 \(軽減税率\)/);
  assert.match(html, /¥36,240/); // 税抜 33,000 + 消費税 3,000 + 240
  assert.ok(!html.includes('<b>保守</b>'));
});

test('メールテンプレートの差し込み', () => {
  assert.equal(L.fillTemplate('{{会社名}} {{ 担当者 }} 様', { 会社名: 'A社', 担当者: '山田' }), 'A社 山田 様');
  assert.throws(() => L.fillTemplate('{{未定義}}', {}), /未定義/);
});
