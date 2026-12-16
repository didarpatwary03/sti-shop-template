/**
 * My Shop — Google Sheets Admin Plugin
 * দোকান: My Shop, আপনার দোকানের ঠিকানা এখানে লিখুন
 *
 * ব্যবহার: Google Sheet খুলে Extensions > Apps Script-এ এই ফাইলগুলো বসান,
 * তারপর My Shop মেনু থেকে Setup Sheets চালান।
 * কোনো বাইরের লাইব্রেরি লাগে না।
 */

// ---------- শীটের নাম ও হেডার ----------
var SHEETS = {
  Products: ['ID', 'Name', 'Category', 'Wholesale Price ৳', 'Retail Price ৳', 'Min Qty', 'Stock', 'Status'],
  Orders: ['Order No', 'Date', 'Customer', 'Phone', 'Items', 'Total ৳', 'Payment Method', 'TrxID/Reference', 'Payment Status', 'Order Status'],
  Customers: ['Name', 'Phone', 'Shop Name', 'District', 'Type', 'Total Purchases ৳', 'Total Paid ৳', 'Due ৳'],
  Payments: ['Date', 'Order No', 'Customer', 'Method', 'TrxID', 'Amount ৳', 'Status'],
  Settings: ['Key', 'Value']
};

var SHOP_DEFAULTS = [
  ['shopName', 'My Shop'],
  ['address', 'আপনার দোকানের ঠিকানা এখানে লিখুন'],
  ['proprietor', 'দোকান মালিকের নাম'],
  ['phone', ''],
  ['email', ''],
  ['adminEmail', ''],
  ['bKashNumber', ''],
  ['bKashNote', 'বিকাশে টাকা পাঠিয়ে TrxID দিন'],
  ['nagadNumber', ''],
  ['bankName', ''],
  ['bankAccountName', ''],
  ['bankAccountNo', ''],
  ['bankBranch', ''],
  ['currency', 'BDT ৳']
];

// ১৩টি নমুনা প্রোডাক্ট: ID, নাম, ক্যাটাগরি, পাইকারি ৳, খুচরা ৳, Min Qty, Stock, Status
var SEED_PRODUCTS = [
  ['P001', 'Good LED Bulb 15W', 'LED Bulb', 85, 120, 50, 500, 'In Stock'],
  ['P002', 'Sample LED Bulb 12W', 'LED Bulb', 75, 110, 50, 450, 'In Stock'],
  ['P003', 'Sample LED Bulb 9W', 'LED Bulb', 60, 90, 50, 300, 'In Stock'],
  ['P004', 'Good LED Bulb 20W', 'LED Bulb', 110, 150, 50, 200, 'In Stock'],
  ['P005', 'ABCLINE Extension Board 5-socket', 'Extension Board', 320, 450, 10, 120, 'In Stock'],
  ['P006', 'ABCLINE Multi-plug 3-socket', 'Extension Board', 180, 260, 10, 150, 'In Stock'],
  ['P007', 'ABCLINE Extension Board 3-socket', 'Extension Board', 220, 320, 10, 90, 'In Stock'],
  ['P008', 'LED Tube Light 18W', 'LED Bulb', 140, 200, 20, 180, 'In Stock'],
  ['P009', 'Switch 1-Gang', 'Switch & Socket', 35, 55, 20, 400, 'In Stock'],
  ['P010', 'Socket 3-Pin', 'Switch & Socket', 45, 70, 20, 350, 'In Stock'],
  ['P011', 'Electric Wire 1.0mm (per meter)', 'Wiring', 18, 28, 50, 1000, 'In Stock'],
  ['P012', 'Bulb Holder', 'Wiring', 25, 40, 20, 250, 'In Stock'],
  ['P013', 'Fan Regulator', 'Switch & Socket', 95, 140, 10, 80, 'In Stock']
];

var SEED_CUSTOMERS = [
  ['রহিম স্টোর', '01711111111', 'রহিম স্টোর', 'লাকসাম', 'Wholesale', 14400, 6000, 8400],
  ['করিম ইলেকট্রিক', '01722222222', 'করিম ইলেকট্রিক', 'কুমিল্লা', 'Wholesale', 5200, 5200, 0]
];

// ---------- মেনু ----------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('My Shop')
    .addItem('Setup Sheets', 'setupSheets')
    .addItem('Open Admin Panel', 'openAdminPanel')
    .addItem('Sync Products', 'syncProducts')
    .addItem('View Due Report', 'viewDueReport')
    .addToUi();
}

function openAdminPanel() {
  var html = HtmlService.createHtmlOutputFromFile('admin')
    .setTitle('My Shop — অ্যাডমিন প্যানেল')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

// ---------- সেটআপ ----------
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var created = [];
  Object.keys(SHEETS).forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      created.push(name);
    }
    var header = SHEETS[name];
    var range = sheet.getRange(1, 1, 1, header.length);
    range.setValues([header]);
    range.setFontWeight('bold');
    range.setBackground('#0f2a5c');
    range.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  });
  seedIfEmpty('Products', SEED_PRODUCTS);
  seedIfEmpty('Customers', SEED_CUSTOMERS);
  seedSettings();
  SpreadsheetApp.getUi().alert(
    'My Shop সেটআপ সম্পন্ন হয়েছে!\n' +
    (created.length ? 'নতুন ট্যাব: ' + created.join(', ') : 'সব ট্যাব আগে থেকেই ছিল।') +
    '\nএখন My Shop মেনু > Open Admin Panel খুলুন।'
  );
  return { ok: true, created: created };
}

function seedIfEmpty(sheetName, rows) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (sheet.getLastRow() <= 1) {
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
}

function seedSettings() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings');
  var existing = {};
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (r[0]) existing[String(r[0])] = true;
    });
  }
  var missing = SHOP_DEFAULTS.filter(function (r) { return !existing[r[0]]; });
  if (missing.length) {
    var start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, missing.length, 2).setValues(missing);
  }
}

function syncProducts() {
  setupSheets();
  SpreadsheetApp.getUi().alert('প্রোডাক্ট সিঙ্ক সম্পন্ন — Products ট্যাবে ১৩টি নমুনা প্রোডাক্ট আছে।');
  return { ok: true };
}

// ---------- পড়া ----------
function sheetRows(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, SHEETS[name].length).getValues();
  return values.filter(function (r) { return r[0] !== '' && r[0] !== null; });
}

function getProducts() {
  return sheetRows('Products').map(function (r) {
    return { id: r[0], name: r[1], category: r[2], wholesale: r[3], retail: r[4], minQty: r[5], stock: r[6], status: r[7] };
  });
}

function getOrders() {
  return sheetRows('Orders').map(function (r) {
    return { orderNo: r[0], date: r[1], customer: r[2], phone: r[3], items: r[4], total: r[5], method: r[6], trxId: r[7], paymentStatus: r[8], orderStatus: r[9] };
  });
}

function getCustomers() {
  return sheetRows('Customers').map(function (r) {
    return { name: r[0], phone: r[1], shop: r[2], district: r[3], type: r[4], totalPurchases: r[5], totalPaid: r[6], due: r[7] };
  });
}

function getPayments() {
  return sheetRows('Payments').map(function (r) {
    return { date: r[0], orderNo: r[1], customer: r[2], method: r[3], trxId: r[4], amount: r[5], status: r[6] };
  });
}

function getSettings() {
  var out = {};
  sheetRows('Settings').forEach(function (r) { out[String(r[0])] = r[1]; });
  return out;
}

function getDueReport() {
  var customers = getCustomers();
  var totalDue = customers.reduce(function (s, c) { return s + Number(c.due || 0); }, 0);
  return { customers: customers, totalDue: totalDue };
}

function viewDueReport() {
  var report = getDueReport();
  var lines = report.customers.map(function (c) {
    return c.name + ' (' + c.phone + ') — বাকি ৳' + Number(c.due || 0);
  });
  SpreadsheetApp.getUi().alert(
    'বাকি রিপোর্ট — মোট বাকি ৳' + report.totalDue + '\n\n' + (lines.join('\n') || 'কোনো বাকি নেই।')
  );
  return report;
}

// ---------- লেখা / আপডেট ----------
function findRowByCol(name, colIndex, value) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  var values = sheet.getRange(2, colIndex, sheet.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(value)) return i + 2; // 1-based + header
  }
  return -1;
}

function updateProduct(id, wholesale, retail, stock, status) {
  var row = findRowByCol('Products', 1, id);
  if (row < 0) throw new Error('প্রোডাক্ট পাওয়া যায়নি: ' + id);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products');
  sheet.getRange(row, 4).setValue(Number(wholesale));
  sheet.getRange(row, 5).setValue(Number(retail));
  sheet.getRange(row, 7).setValue(Number(stock));
  if (status) sheet.getRange(row, 8).setValue(status);
  return { ok: true, id: id };
}

function addProduct(product) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products');
  sheet.appendRow([
    product.id, product.name, product.category,
    Number(product.wholesale), Number(product.retail),
    Number(product.minQty || 1), Number(product.stock || 0), product.status || 'In Stock'
  ]);
  return { ok: true, id: product.id };
}

function deleteProduct(id) {
  var row = findRowByCol('Products', 1, id);
  if (row < 0) throw new Error('প্রোডাক্ট পাওয়া যায়নি: ' + id);
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products').deleteRow(row);
  return { ok: true, id: id };
}

function addOrder(order) {
  // order: {customer, phone, items, total, method, trxId}
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Orders');
  var orderNo = 'NX-' + (1000 + sheet.getLastRow());
  var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  sheet.appendRow([orderNo, date, order.customer, order.phone, order.items,
    Number(order.total), order.method || 'COD', order.trxId || '',
    order.method && order.method !== 'COD' ? 'Unverified' : 'Due', 'Pending']);
  // Payments ট্যাবে পেমেন্টের লাইন (বিকাশ/নগদ/ব্যাংক হলে)
  if (order.method && order.method !== 'COD' && order.trxId) {
    ss.getSheetByName('Payments').appendRow([date, orderNo, order.customer, order.method, order.trxId, Number(order.total), 'Unverified']);
  }
  // কাস্টমারের বাকি বাড়ান (COD / Unverified = বাকি হিসেবে)
  addToCustomerDue(order.phone, order.customer, Number(order.total));
  return { ok: true, orderNo: orderNo };
}

function addToCustomerDue(phone, name, amount) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Customers');
  var row = findRowByCol('Customers', 2, phone);
  if (row > 0) {
    var cur = sheet.getRange(row, 6).getValue() || 0;
    var due = sheet.getRange(row, 8).getValue() || 0;
    sheet.getRange(row, 6).setValue(Number(cur) + amount);
    sheet.getRange(row, 8).setValue(Number(due) + amount);
  } else {
    sheet.appendRow([name, phone, name, '', 'Retail', amount, 0, amount]);
  }
}

function verifyPayment(orderNo, trxId, approved) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pSheet = ss.getSheetByName('Payments');
  var row = findRowByCol('Payments', 2, orderNo);
  if (row < 0) throw new Error('পেমেন্ট পাওয়া যায়নি: ' + orderNo);
  var status = approved ? 'Verified' : 'Rejected';
  pSheet.getRange(row, 7).setValue(status);
  var oRow = findRowByCol('Orders', 1, orderNo);
  if (oRow > 0) {
    ss.getSheetByName('Orders').getRange(oRow, 9).setValue(approved ? 'Verified' : 'Rejected');
  }
  if (approved) {
    // যাচাই হওয়া পেমেন্ট কাস্টমারের বাকি কমায়
    var amount = Number(pSheet.getRange(row, 6).getValue() || 0);
    var customer = pSheet.getRange(row, 3).getValue();
    var phone = '';
    var cRow = -1;
    var cSheet = ss.getSheetByName('Customers');
    var names = cSheet.getRange(2, 1, Math.max(cSheet.getLastRow() - 1, 1), 1).getValues();
    for (var i = 0; i < names.length; i++) {
      if (String(names[i][0]) === String(customer)) { cRow = i + 2; break; }
    }
    if (cRow > 0) {
      var paid = Number(cSheet.getRange(cRow, 7).getValue() || 0);
      var due = Number(cSheet.getRange(cRow, 8).getValue() || 0);
      cSheet.getRange(cRow, 7).setValue(paid + amount);
      cSheet.getRange(cRow, 8).setValue(Math.max(due - amount, 0));
    }
  }
  return { ok: true, orderNo: orderNo, status: status };
}

function recordPaymentAgainstDue(phone, amount, method, note) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cSheet = ss.getSheetByName('Customers');
  var row = findRowByCol('Customers', 2, phone);
  if (row < 0) throw new Error('কাস্টমার পাওয়া যায়নি: ' + phone);
  var name = cSheet.getRange(row, 1).getValue();
  var paid = Number(cSheet.getRange(row, 7).getValue() || 0);
  var due = Number(cSheet.getRange(row, 8).getValue() || 0);
  var amt = Number(amount);
  cSheet.getRange(row, 7).setValue(paid + amt);
  cSheet.getRange(row, 8).setValue(Math.max(due - amt, 0));
  var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  ss.getSheetByName('Payments').appendRow([date, 'DUE-' + phone, name, method || 'Cash', note || '', amt, 'Verified']);
  return { ok: true, name: name, newDue: Math.max(due - amt, 0) };
}

function setOrderStatus(orderNo, status) {
  var row = findRowByCol('Orders', 1, orderNo);
  if (row < 0) throw new Error('অর্ডার পাওয়া যায়নি: ' + orderNo);
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders').getRange(row, 10).setValue(status);
  return { ok: true, orderNo: orderNo, status: status };
}

function saveSettings(values) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings');
  Object.keys(values).forEach(function (key) {
    var row = findRowByCol('Settings', 1, key);
    if (row > 0) sheet.getRange(row, 2).setValue(values[key]);
    else sheet.appendRow([key, values[key]]);
  });
  return { ok: true };
}

// ---------- ওয়েব অ্যাপ (সাইট থেকে পড়া/লেখার জন্য) ----------
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'products';
  var out;
  if (action === 'products') out = getProducts();
  else if (action === 'settings') out = getSettings();
  else if (action === 'due') out = getDueReport();
  else out = { error: 'অজানা action: ' + action };
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  var out;
  if (body.action === 'addOrder') out = addOrder(body.order);
  else if (body.action === 'updateProduct') out = updateProduct(body.id, body.wholesale, body.retail, body.stock, body.status);
  else out = { error: 'অজানা action' };
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
