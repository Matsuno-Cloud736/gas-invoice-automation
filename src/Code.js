/**
 * スプレッドシートのメニューから請求書を作成・送付する (Google Apps Script)。
 * 計算などのロジックは InvoiceLogic.js にあり、Node.js でテストできる。
 */

var SHEET = {
  ORDERS: '受注データ',
  CUSTOMERS: '顧客マスタ',
  SETTINGS: '設定',
  LOG: '請求書一覧'
};
var LOG_HEADER = ['請求書番号', '顧客ID', '会社名', '対象月', '請求金額', 'PDF', 'ステータス', '送付日時', 'メモ'];
var STATUS = { CREATED: '作成済', SENT: '送付済', ERROR: 'エラー' };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('請求書')
    .addItem('① 前月分の請求書を作成', 'createInvoicesForLastMonth')
    .addItem('② 作成済みの請求書をメールで送付', 'sendCreatedInvoices')
    .addSeparator()
    .addItem('初期設定 (シートを作る)', 'setupSheets')
    .addToUi();
}

// ---------------------------------------------------------------------------
// シートの読み書き
// ---------------------------------------------------------------------------
function sheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('シート「' + name + '」がありません。メニューの「初期設定」を実行してください。');
  return sh;
}

function readSettings_() {
  var values = sheet_(SHEET.SETTINGS).getDataRange().getValues();
  var s = {};
  values.forEach(function (r) { if (r[0]) s[String(r[0]).trim()] = r[1]; });
  ['自社名', '登録番号', '住所', '振込先', '請求書番号の接頭辞', 'メール件名', 'メール本文'].forEach(function (k) {
    if (!s[k]) throw new Error('「設定」シートの「' + k + '」が空です');
  });
  return s;
}

function readCustomers_() {
  var rows = sheet_(SHEET.CUSTOMERS).getDataRange().getValues();
  var idx = buildHeaderIndex(rows[0], ['顧客ID', '会社名', '担当者', 'メール', '敬称']);
  var map = {};
  rows.slice(1).forEach(function (r) {
    if (!r[idx['顧客ID']]) return;
    map[String(r[idx['顧客ID']]).trim()] = {
      id: String(r[idx['顧客ID']]).trim(), name: r[idx['会社名']], contact: r[idx['担当者']],
      email: r[idx['メール']], honorific: r[idx['敬称']] || '御中'
    };
  });
  return map;
}

function invoiceFolder_() {
  // drive.file 権限の範囲で使えるよう、このスクリプトが作ったフォルダを覚えておく
  var props = PropertiesService.getDocumentProperties();
  var id = props.getProperty('INVOICE_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 削除された場合は作り直す */ }
  }
  var folder = DriveApp.createFolder('請求書PDF_' + SpreadsheetApp.getActive().getName());
  props.setProperty('INVOICE_FOLDER_ID', folder.getId());
  return folder;
}

function lastMonth_() {
  var d = new Date();
  d.setDate(1);
  d.setMonth(d.getMonth() - 1);
  return toYearMonth(d);
}

// ---------------------------------------------------------------------------
// ① 請求書の作成
// ---------------------------------------------------------------------------
function createInvoicesForLastMonth() {
  createInvoices(lastMonth_());
}

function createInvoices(yearMonth) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('ほかの処理が実行中です。少し待ってから実行してください。');
  try {
    var ui = SpreadsheetApp.getUi();
    var settings = readSettings_();
    var customers = readCustomers_();
    var ordersSheet = sheet_(SHEET.ORDERS);
    var rows = ordersSheet.getDataRange().getValues();
    var parsed = parseOrders(rows);
    var groups = groupUnbilledByCustomer(parsed.orders, yearMonth);
    var customerIds = Object.keys(groups);

    if (parsed.errors.length) {
      var msg = parsed.errors.slice(0, 10).map(function (e) { return e.line + '行目: ' + e.message; }).join('\n');
      var answer = ui.alert('入力に問題のある行があります (これらは請求書に含めません)',
        msg + (parsed.errors.length > 10 ? '\n…ほか' + (parsed.errors.length - 10) + '件' : '') + '\n\n続けますか？',
        ui.ButtonSet.YES_NO);
      if (answer !== ui.Button.YES) return;
    }
    if (!customerIds.length) {
      ui.alert(yearMonth + ' の未請求の受注はありません。');
      return;
    }

    var folder = invoiceFolder_();
    var log = sheet_(SHEET.LOG);
    var issueDate = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    var billedCol = buildHeaderIndex(rows[0], ['請求済'])['請求済'] + 1;
    var created = 0;

    customerIds.sort().forEach(function (cid) {
      var customer = customers[cid];
      if (!customer) {
        log.appendRow(['', cid, '', yearMonth, '', '', STATUS.ERROR, '', '顧客マスタに顧客IDがありません']);
        return;
      }
      var calc = calcInvoice(groups[cid], settings['端数処理'] || 'floor');
      var invoice = {
        number: buildInvoiceNumber(settings['請求書番号の接頭辞'], yearMonth, cid, 1),
        issueDate: issueDate,
        dueDate: dueDateOf(yearMonth),
        calc: calc
      };
      var company = {
        name: settings['自社名'], registrationNumber: settings['登録番号'],
        address: settings['住所'], bankAccount: settings['振込先']
      };
      var pdf = HtmlService.createHtmlOutput(renderInvoiceHtml(invoice, customer, company))
        .getBlob().getAs('application/pdf').setName(invoice.number + '_' + customer.name + '.pdf');
      var file = folder.createFile(pdf);
      log.appendRow([invoice.number, cid, customer.name, yearMonth, calc.total, file.getUrl(), STATUS.CREATED, '', '']);
      // 二重請求を防ぐため、請求書に含めた行に印を付ける
      groups[cid].forEach(function (o) { ordersSheet.getRange(o.line, billedCol).setValue(true); });
      created++;
    });

    ui.alert(created + ' 件の請求書を作成しました。「請求書一覧」シートで内容を確認してから、② で送付してください。');
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// ② メールでの送付
// ---------------------------------------------------------------------------
function sendCreatedInvoices() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('ほかの処理が実行中です。少し待ってから実行してください。');
  try {
    var ui = SpreadsheetApp.getUi();
    var settings = readSettings_();
    var customers = readCustomers_();
    var log = sheet_(SHEET.LOG);
    var rows = log.getDataRange().getValues();
    var idx = buildHeaderIndex(rows[0], LOG_HEADER);
    var targets = [];
    rows.slice(1).forEach(function (r, i) {
      if (r[idx['ステータス']] === STATUS.CREATED) targets.push({ row: i + 2, values: r });
    });
    if (!targets.length) {
      ui.alert('送付待ちの請求書はありません。');
      return;
    }
    if (MailApp.getRemainingDailyQuota() < targets.length) {
      ui.alert('今日のメール送信数の上限に近いため、明日以降に送付してください。');
      return;
    }
    var answer = ui.alert(targets.length + ' 件の請求書をメールで送付します。よろしいですか？', ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;

    var sent = 0;
    targets.forEach(function (t) {
      var r = t.values;
      var customer = customers[String(r[idx['顧客ID']])];
      try {
        if (!customer || !customer.email) throw new Error('顧客マスタにメールアドレスがありません');
        var fileId = String(r[idx['PDF']]).match(/[-\w]{25,}/);
        if (!fileId) throw new Error('PDF の URL を読み取れません');
        var vars = {
          会社名: customer.name, 担当者: customer.contact || 'ご担当者', 対象月: r[idx['対象月']],
          請求金額: formatYen(r[idx['請求金額']]), 請求書番号: r[idx['請求書番号']], 自社名: settings['自社名']
        };
        MailApp.sendEmail({
          to: customer.email,
          subject: fillTemplate(String(settings['メール件名']), vars),
          body: fillTemplate(String(settings['メール本文']), vars),
          attachments: [DriveApp.getFileById(fileId[0]).getBlob()],
          name: settings['自社名']
        });
        log.getRange(t.row, idx['ステータス'] + 1).setValue(STATUS.SENT);
        log.getRange(t.row, idx['送付日時'] + 1).setValue(new Date());
        sent++;
      } catch (e) {
        log.getRange(t.row, idx['ステータス'] + 1).setValue(STATUS.ERROR);
        log.getRange(t.row, idx['メモ'] + 1).setValue(String(e.message || e));
      }
    });
    ui.alert(sent + ' / ' + targets.length + ' 件を送付しました。' +
      (sent < targets.length ? '\n送れなかったものは「請求書一覧」のメモ欄を確認してください。' : ''));
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// 初期設定
// ---------------------------------------------------------------------------
function setupSheets() {
  var ss = SpreadsheetApp.getActive();
  function ensure(name, header, sample) {
    if (ss.getSheetByName(name)) return;
    var sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    if (sample && sample.length) sh.getRange(2, 1, sample.length, sample[0].length).setValues(sample);
    sh.setFrozenRows(1);
  }
  ensure(SHEET.ORDERS, ['受注日', '顧客ID', '品名', '数量', '単価', '税率', '請求済'], [
    [new Date(), 'C001', 'Web サイト保守 (月額)', 1, 30000, 10, false],
    [new Date(), 'C001', 'お菓子詰め合わせ (打合せ用)', 2, 1500, 8, false]
  ]);
  ensure(SHEET.CUSTOMERS, ['顧客ID', '会社名', '担当者', 'メール', '敬称'], [
    ['C001', 'サンプル株式会社', '山田 太郎', 'yamada@example.com', '御中']
  ]);
  ensure(SHEET.SETTINGS, ['項目', '値'], [
    ['自社名', 'あなたの屋号'],
    ['登録番号', 'T0000000000000'],
    ['住所', '東京都〇〇区…'],
    ['振込先', '〇〇銀行 〇〇支店 普通 1234567'],
    ['請求書番号の接頭辞', 'INV'],
    ['端数処理', 'floor'],
    ['メール件名', '【{{自社名}}】{{対象月}}分 ご請求書の送付 ({{請求書番号}})'],
    ['メール本文', '{{会社名}}\n{{担当者}} 様\n\nいつもお世話になっております。{{自社名}}です。\n{{対象月}}分のご請求書 (ご請求金額 {{請求金額}}) をお送りいたします。\n添付の PDF をご確認ください。\n\nよろしくお願いいたします。']
  ]);
  ensure(SHEET.LOG, LOG_HEADER, []);
  SpreadsheetApp.getUi().alert('シートを用意しました。「設定」シートを自分の情報に書き換えてください。');
}
