/**
 * 請求書作成のロジック (Google の API に依存しない純粋な関数)。
 * Apps Script ではグローバル関数として、Node.js ではテスト用に require して使う。
 */

var TAX_RATES = [10, 8]; // 標準税率と軽減税率 (%)

/** 列名 → 列番号 の対応表を作る。必要な列が無ければエラー。 */
function buildHeaderIndex(headerRow, required) {
  var index = {};
  headerRow.forEach(function (name, i) { index[String(name).trim()] = i; });
  var missing = required.filter(function (name) { return !(name in index); });
  if (missing.length) {
    throw new Error('シートに必要な列がありません: ' + missing.join(', '));
  }
  return index;
}

/** 日付を YYYY-MM 形式にする。 */
function toYearMonth(date) {
  var d = date instanceof Date ? date : new Date(date);
  if (isNaN(d.getTime())) return '';
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2);
}

/**
 * 受注シートの行を検証しながら読み込む。
 * 問題のある行は errors に入れ、正しい行だけ orders に入れる (1行の誤りで全体を止めない)。
 */
function parseOrders(rows) {
  if (!rows.length) return { orders: [], errors: [] };
  var idx = buildHeaderIndex(rows[0], ['受注日', '顧客ID', '品名', '数量', '単価', '税率', '請求済']);
  var orders = [];
  var errors = [];
  rows.slice(1).forEach(function (row, i) {
    var line = i + 2; // シート上の行番号
    if (row.every(function (c) { return c === '' || c === null; })) return; // 空行
    var qty = Number(row[idx['数量']]);
    var price = Number(row[idx['単価']]);
    var rate = Number(String(row[idx['税率']]).replace('%', ''));
    var date = row[idx['受注日']] instanceof Date ? row[idx['受注日']] : new Date(row[idx['受注日']]);
    var problems = [];
    if (!row[idx['顧客ID']]) problems.push('顧客IDが空');
    if (!row[idx['品名']]) problems.push('品名が空');
    if (!(qty > 0) || Math.floor(qty) !== qty) problems.push('数量は1以上の整数');
    if (!(price >= 0)) problems.push('単価が数値でない');
    if (TAX_RATES.indexOf(rate) === -1) problems.push('税率は10か8');
    if (isNaN(date.getTime())) problems.push('受注日が日付でない');
    if (problems.length) {
      errors.push({ line: line, message: problems.join(' / ') });
      return;
    }
    orders.push({
      line: line,
      date: date,
      customerId: String(row[idx['顧客ID']]).trim(),
      item: String(row[idx['品名']]).trim(),
      quantity: qty,
      unitPrice: price,
      taxRate: rate,
      billed: row[idx['請求済']] === true || String(row[idx['請求済']]).toUpperCase() === 'TRUE'
    });
  });
  return { orders: orders, errors: errors };
}

/** 指定月の未請求の受注を、顧客ごとにまとめる。 */
function groupUnbilledByCustomer(orders, yearMonth) {
  var groups = {};
  orders.forEach(function (o) {
    if (o.billed || toYearMonth(o.date) !== yearMonth) return;
    (groups[o.customerId] = groups[o.customerId] || []).push(o);
  });
  return groups;
}

var ROUNDERS = {
  floor: Math.floor,
  round: Math.round,
  ceil: Math.ceil
};

/**
 * 金額を計算する。インボイス制度に合わせ、消費税は「1請求書につき税率ごとに1回」端数処理する。
 * 単価は税抜。
 */
function calcInvoice(lines, rounding) {
  var round = ROUNDERS[rounding || 'floor'];
  if (!round) throw new Error('端数処理は floor / round / ceil のどれかにしてください');
  var byRate = {};
  TAX_RATES.forEach(function (r) { byRate[r] = { rate: r, subtotal: 0, tax: 0 }; });
  var items = lines.map(function (l) {
    var amount = l.quantity * l.unitPrice;
    byRate[l.taxRate].subtotal += amount;
    return {
      date: l.date, item: l.item, quantity: l.quantity, unitPrice: l.unitPrice,
      taxRate: l.taxRate, amount: amount
    };
  });
  var subtotal = 0;
  var tax = 0;
  var rates = TAX_RATES.map(function (r) {
    var b = byRate[r];
    b.tax = round(b.subtotal * r / 100);
    subtotal += b.subtotal;
    tax += b.tax;
    return b;
  }).filter(function (b) { return b.subtotal > 0; });
  return { items: items, rates: rates, subtotal: subtotal, tax: tax, total: subtotal + tax };
}

/** 請求書番号: 接頭辞-YYYYMM-顧客ID-連番3桁 */
function buildInvoiceNumber(prefix, yearMonth, customerId, seq) {
  return [prefix, yearMonth.replace('-', ''), customerId, ('00' + seq).slice(-3)].join('-');
}

/** 末締め翌月末払いの支払期限 (YYYY-MM-DD)。 */
function dueDateOf(yearMonth) {
  var parts = yearMonth.split('-').map(Number);
  var lastDayOfNextMonth = new Date(parts[0], parts[1] + 1, 0);
  return lastDayOfNextMonth.getFullYear() + '-' + ('0' + (lastDayOfNextMonth.getMonth() + 1)).slice(-2) +
    '-' + ('0' + lastDayOfNextMonth.getDate()).slice(-2);
}

function formatYen(n) {
  return '¥' + Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function escapeHtml(s) {
  return String(s === undefined || s === null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function formatDate(d) {
  var x = d instanceof Date ? d : new Date(d);
  return x.getFullYear() + '/' + ('0' + (x.getMonth() + 1)).slice(-2) + '/' + ('0' + x.getDate()).slice(-2);
}

/**
 * 請求書の HTML を作る (Apps Script で PDF に変換する)。
 * 適格請求書の記載事項 (登録番号・税率ごとの合計と消費税額・軽減税率の明示) を含む。
 */
function renderInvoiceHtml(invoice, customer, company) {
  var e = escapeHtml;
  var rows = invoice.calc.items.map(function (it) {
    return '<tr><td>' + e(formatDate(it.date)) + '</td><td>' + e(it.item) + (it.taxRate === 8 ? ' ※' : '') +
      '</td><td class="r">' + it.quantity + '</td><td class="r">' + formatYen(it.unitPrice) +
      '</td><td class="r">' + formatYen(it.amount) + '</td></tr>';
  }).join('');
  var rateRows = invoice.calc.rates.map(function (b) {
    return '<tr><td>' + b.rate + '%対象' + (b.rate === 8 ? ' (軽減税率)' : '') + '</td><td class="r">' +
      formatYen(b.subtotal) + '</td><td class="r">消費税 ' + formatYen(b.tax) + '</td></tr>';
  }).join('');
  var hasReduced = invoice.calc.rates.some(function (b) { return b.rate === 8; });
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'body{font-family:"Noto Sans JP",sans-serif;font-size:11px;color:#222;margin:32px}' +
    'h1{text-align:center;letter-spacing:8px;font-size:22px}' +
    'table{border-collapse:collapse;width:100%;margin-top:12px}th,td{border:1px solid #999;padding:5px}' +
    'th{background:#eee}.r{text-align:right}.total{font-size:16px;font-weight:bold}' +
    '.flex{display:flex;justify-content:space-between}.note{font-size:10px;color:#555}' +
    '</style></head><body>' +
    '<h1>請求書</h1>' +
    '<div class="flex"><div><p style="font-size:14px">' + e(customer.name) + ' ' + e(customer.honorific || '御中') + '</p>' +
    '<p>請求書番号: ' + e(invoice.number) + '<br>請求日: ' + e(invoice.issueDate) + '<br>お支払期限: ' +
    e(invoice.dueDate) + '</p></div>' +
    '<div><p>' + e(company.name) + '<br>登録番号: ' + e(company.registrationNumber) + '<br>' + e(company.address) +
    '</p></div></div>' +
    '<p class="total">ご請求金額 (税込): ' + formatYen(invoice.calc.total) + '</p>' +
    '<table><tr><th>日付</th><th>品名</th><th>数量</th><th>単価 (税抜)</th><th>金額 (税抜)</th></tr>' + rows + '</table>' +
    '<table>' + rateRows +
    '<tr><td>合計</td><td class="r">' + formatYen(invoice.calc.subtotal) + '</td><td class="r">消費税 ' +
    formatYen(invoice.calc.tax) + '</td></tr></table>' +
    (hasReduced ? '<p class="note">※ は軽減税率 (8%) 対象です。</p>' : '') +
    '<p>お振込先: ' + e(company.bankAccount) + '<br>振込手数料はご負担くださいますようお願いいたします。</p>' +
    '</body></html>';
}

/** メール本文のテンプレートに値を差し込む。{{名前}} の形で書く。未定義の名前はエラーにする。 */
function fillTemplate(template, vars) {
  return template.replace(/\{\{\s*([^}\s]+)\s*\}\}/g, function (_, key) {
    if (!(key in vars)) throw new Error('テンプレートの {{' + key + '}} に入れる値がありません');
    return String(vars[key]);
  });
}

if (typeof module !== 'undefined') {
  module.exports = {
    buildHeaderIndex: buildHeaderIndex, toYearMonth: toYearMonth, parseOrders: parseOrders,
    groupUnbilledByCustomer: groupUnbilledByCustomer, calcInvoice: calcInvoice,
    buildInvoiceNumber: buildInvoiceNumber, dueDateOf: dueDateOf, formatYen: formatYen,
    escapeHtml: escapeHtml, renderInvoiceHtml: renderInvoiceHtml, fillTemplate: fillTemplate
  };
}
