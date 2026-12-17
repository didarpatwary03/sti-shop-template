/**
 * STI Electrics — Google Sheets Backend (v2, rebuild)
 * দোকান: STI Electrics, মুজাফফরগঞ্জ বাজার, কুমিল্লা-চাঁদপুর মেইন রোড, লাকসাম, কুমিল্লা
 * প্রোপ্রাইটর: জেএম সেলিম
 *
 * v2-তে যা নতুন:
 *  - Announcements ট্যাব (প্যানেলের ঘোষণা → কাস্টমার দোকানে ব্যানার)
 *  - doPost-এ addProduct / deleteProduct / deleteOrder / deleteCustomer /
 *    verifyPayment / recordPaymentAgainstDue / setOrderStatus /
 *    saveAnnouncement / deleteAnnouncement (আগে শুধু addOrder + updateProduct ছিল)
 *  - doGet-এ orders?phone=... (নিজের অর্ডার) ও due?phone=... (নিজের বাকি)
 *  - SHEET_ID দিয়ে খোলা যায় — container-bound না হলেও চলে
 *
 * সেটআপ: Sheet-এ Extensions > Apps Script-এ এই ফাইল বসিয়ে setupSheets চালান,
 * তারপর Deploy > New deployment > Web app (Execute as Me, Anyone)।
 * Web App URL-টি প্যানেলের Settings → Google Sheets সংযোগে বসে।
 */

var SHEET_ID = '1M-366exyYPaIucohh7rAUnmKWSieHE62MsQTahUYKcg';

function ss() {
  if (SHEET_ID) return SpreadsheetApp.openById(SHEET_ID);
  return SpreadsheetApp.getActiveSpreadsheet();
}

// ---------- শীটের নাম ও হেডার ----------
var SHEETS = {
  Products: ['ID', 'Name', 'Category', 'Wholesale Price ৳', 'Retail Price ৳', 'Min Qty', 'Stock', 'Status'],
  Orders: ['Order No', 'Date', 'Customer', 'Phone', 'Items', 'Total ৳', 'Payment Method', 'TrxID/Reference', 'Payment Status', 'Order Status'],
  Customers: ['Name', 'Phone', 'Shop Name', 'District', 'Type', 'Total Purchases ৳', 'Total Paid ৳', 'Due ৳'],
  Payments: ['Date', 'Order No', 'Customer', 'Method', 'TrxID', 'Amount ৳', 'Status'],
  Settings: ['Key', 'Value'],
  Announcements: ['ID', 'Title', 'Message', 'Active']
};

var SHOP_DEFAULTS = [
  ['shopName', 'STI Electrics'],
  ['address', 'মুজাফফরগঞ্জ বাজার, কুমিল্লা-চাঁদপুর মেইন রোড, লাকসাম, কুমিল্লা'],
  ['proprietor', 'জেএম সেলিম (JM Selim)'],
  ['phone', '01722462475'],
  ['email', 'didarpatwary03@gmail.com'],
  ['adminEmail', 'jmsalim172@gmail.com'],
  ['bKashNumber', ''],
  ['bKashNote', 'বিকাশে টাকা পাঠিয়ে TrxID দিন'],
  ['nagadNumber', ''],
  ['bankName', ''],
  ['bankAccountName', ''],
  ['bankAccountNo', ''],
  ['bankBranch', ''],
  ['currency', 'BDT ৳']
];

var SEED_PRODUCTS = [
  ['P001', 'Good LED Bulb 15W', 'LED Bulb', 85, 120, 50, 500, 'In Stock'],
  ['P002', 'STI LED Bulb 12W', 'LED Bulb', 75, 110, 50, 450, 'In Stock'],
  ['P003', 'STI LED Bulb 9W', 'LED Bulb', 60, 90, 50, 300, 'In Stock'],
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
    .createMenu('STI Electrics')
    .addItem('Setup Sheets', 'setupSheets')
    .addItem('Open Admin Panel', 'openAdminPanel')
    .addItem('Sync Products', 'syncProducts')
    .addItem('View Due Report', 'viewDueReport')
    .addToUi();
}

function openAdminPanel() {
  var html = HtmlService.createHtmlOutputFromFile('admin')
    .setTitle('STI Electrics — প্যানেল')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

// ---------- সেটআপ ----------
function setupSheets() {
  var s = ss();
  var created = [];
  Object.keys(SHEETS).forEach(function (name) {
    var sheet = s.getSheetByName(name);
    if (!sheet) {
      sheet = s.insertSheet(name);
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
  return { ok: true, created: created };
}

function seedIfEmpty(sheetName, rows) {
  var sheet = ss().getSheetByName(sheetName);
  if (sheet.getLastRow() <= 1) {
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
}

function seedSettings() {
  var sheet = ss().getSheetByName('Settings');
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
  return { ok: true };
}

// ---------- পড়া ----------
function sheetRows(name) {
  var sheet = ss().getSheetByName(name);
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

function getAnnouncements() {
  return sheetRows('Announcements').map(function (r) {
    return { id: r[0], title: r[1], message: r[2], active: r[3] };
  });
}

function getDueReport() {
  var customers = getCustomers();
  var totalDue = customers.reduce(function (s, c) { return s + Number(c.due || 0); }, 0);
  return { customers: customers, totalDue: totalDue };
}

function getDueByPhone(phone) {
  var digits = String(phone || '').replace(/\D/g, '');
  var cust = getCustomers().filter(function (c) {
    var p = String(c.phone || '').replace(/\D/g, '');
    return p === digits || p === '880' + digits.replace(/^0/, '') || ('880' + digits.replace(/^0/, '')) === p;
  })[0];
  if (!cust) return { due: 0, customer: null };
  return { due: Number(cust.due || 0), customer: cust };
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
  var sheet = ss().getSheetByName(name);
  if (!sheet || sheet.getLastRow() <= 1) return -1;
  var values = sheet.getRange(2, colIndex, sheet.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(value)) return i + 2; // 1-based + header
  }
  return -1;
}

function updateProduct(id, wholesale, retail, stock, status) {
  var row = findRowByCol('Products', 1, id);
  if (row < 0) throw new Error('প্রোডাক্ট পাওয়া যায়নি: ' + id);
  var sheet = ss().getSheetByName('Products');
  sheet.getRange(row, 4).setValue(Number(wholesale));
  sheet.getRange(row, 5).setValue(Number(retail));
  sheet.getRange(row, 7).setValue(Number(stock));
  if (status) sheet.getRange(row, 8).setValue(status);
  return { ok: true, id: id };
}

function addProduct(product) {
  var sheet = ss().getSheetByName('Products');
  var id = product.id || ('P' + String(100 + sheet.getLastRow()).padStart(3, '0'));
  if (findRowByCol('Products', 1, id) > 0) throw new Error('এই ID-র প্রোডাক্ট আছে: ' + id);
  sheet.appendRow([
    id, product.name, product.category,
    Number(product.wholesale), Number(product.retail),
    Number(product.minQty || 1), Number(product.stock || 0), product.status || 'In Stock'
  ]);
  return { ok: true, id: id };
}

function deleteProduct(id) {
  var row = findRowByCol('Products', 1, id);
  if (row < 0) throw new Error('প্রোডাক্ট পাওয়া যায়নি: ' + id);
  ss().getSheetByName('Products').deleteRow(row);
  return { ok: true, id: id };
}

function deleteOrder(orderNo) {
  var row = findRowByCol('Orders', 1, orderNo);
  if (row < 0) throw new Error('অর্ডার পাওয়া যায়নি: ' + orderNo);
  ss().getSheetByName('Orders').deleteRow(row);
  return { ok: true, orderNo: orderNo };
}

function deleteCustomer(phone) {
  var row = findRowByCol('Customers', 2, phone);
  if (row < 0) throw new Error('কাস্টমার পাওয়া যায়নি: ' + phone);
  ss().getSheetByName('Customers').deleteRow(row);
  return { ok: true, phone: phone };
}

function addOrder(order) {
  // order: {customer, phone, items, total, method, trxId}
  var s = ss();
  var sheet = s.getSheetByName('Orders');
  var orderNo = 'NX-' + (1000 + sheet.getLastRow());
  var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  sheet.appendRow([orderNo, date, order.customer, order.phone, order.items,
    Number(order.total), order.method || 'COD', order.trxId || '',
    order.method && order.method !== 'COD' ? 'Unverified' : 'Due', 'Pending']);
  if (order.method && order.method !== 'COD' && order.trxId) {
    s.getSheetByName('Payments').appendRow([date, orderNo, order.customer, order.method, order.trxId, Number(order.total), 'Unverified']);
  }
  addToCustomerDue(order.phone, order.customer, Number(order.total));
  return { ok: true, orderNo: orderNo };
}

function addToCustomerDue(phone, name, amount) {
  var sheet = ss().getSheetByName('Customers');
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
  var s = ss();
  var pSheet = s.getSheetByName('Payments');
  var row = findRowByCol('Payments', 2, orderNo);
  if (row < 0) throw new Error('পেমেন্ট পাওয়া যায়নি: ' + orderNo);
  var status = approved ? 'Verified' : 'Rejected';
  pSheet.getRange(row, 7).setValue(status);
  var oRow = findRowByCol('Orders', 1, orderNo);
  if (oRow > 0) {
    s.getSheetByName('Orders').getRange(oRow, 9).setValue(approved ? 'Verified' : 'Rejected');
  }
  if (approved) {
    var amount = Number(pSheet.getRange(row, 6).getValue() || 0);
    var customer = pSheet.getRange(row, 3).getValue();
    var cSheet = s.getSheetByName('Customers');
    var names = cSheet.getRange(2, 1, Math.max(cSheet.getLastRow() - 1, 1), 1).getValues();
    var cRow = -1;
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
  var s = ss();
  var cSheet = s.getSheetByName('Customers');
  var row = findRowByCol('Customers', 2, phone);
  if (row < 0) throw new Error('কাস্টমার পাওয়া যায়নি: ' + phone);
  var name = cSheet.getRange(row, 1).getValue();
  var paid = Number(cSheet.getRange(row, 7).getValue() || 0);
  var due = Number(cSheet.getRange(row, 8).getValue() || 0);
  var amt = Number(amount);
  cSheet.getRange(row, 7).setValue(paid + amt);
  cSheet.getRange(row, 8).setValue(Math.max(due - amt, 0));
  var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  s.getSheetByName('Payments').appendRow([date, 'DUE-' + phone, name, method || 'Cash', note || '', amt, 'Verified']);
  return { ok: true, name: name, newDue: Math.max(due - amt, 0) };
}

function setOrderStatus(orderNo, status) {
  var row = findRowByCol('Orders', 1, orderNo);
  if (row < 0) throw new Error('অর্ডার পাওয়া যায়নি: ' + orderNo);
  ss().getSheetByName('Orders').getRange(row, 10).setValue(status);
  return { ok: true, orderNo: orderNo, status: status };
}

function saveSettings(values) {
  var sheet = ss().getSheetByName('Settings');
  Object.keys(values).forEach(function (key) {
    var row = findRowByCol('Settings', 1, key);
    if (row > 0) sheet.getRange(row, 2).setValue(values[key]);
    else sheet.appendRow([key, values[key]]);
  });
  return { ok: true };
}

function saveAnnouncement(a) {
  var sheet = ss().getSheetByName('Announcements');
  var id = a.id || ('A' + String(100 + sheet.getLastRow()).padStart(3, '0'));
  var row = findRowByCol('Announcements', 1, id);
  if (row > 0) {
    sheet.getRange(row, 2).setValue(a.title);
    sheet.getRange(row, 3).setValue(a.message);
    sheet.getRange(row, 4).setValue(a.active ? 1 : 0);
  } else {
    sheet.appendRow([id, a.title, a.message, a.active ? 1 : 0]);
  }
  return { ok: true, id: id };
}

function deleteAnnouncement(id) {
  var row = findRowByCol('Announcements', 1, id);
  if (row < 0) throw new Error('ঘোষণা পাওয়া যায়নি: ' + id);
  ss().getSheetByName('Announcements').deleteRow(row);
  return { ok: true, id: id };
}

// ---------- ওয়েব অ্যাপ (সাইট থেকে পড়া/লেখার জন্য) ----------
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'products';
  var out;
  if (action === 'products') out = getProducts();
  else if (action === 'settings') out = getSettings();
  else if (action === 'due') out = (e.parameter && e.parameter.phone) ? getDueByPhone(e.parameter.phone) : getDueReport();
  else if (action === 'orders') {
    var all = getOrders();
    if (e.parameter && e.parameter.phone) {
      var ph = String(e.parameter.phone).replace(/\D/g, '');
      out = all.filter(function (o) { return String(o.phone || '').replace(/\D/g, '') === ph; });
    } else out = all;
  }
  else if (action === 'announcements') out = getAnnouncements();
  else if (action === 'customers') out = getCustomers();
  else if (action === 'payments') out = getPayments();
  else out = { error: 'অজানা action: ' + action };
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  var out;
  if (body.action === 'addOrder') out = addOrder(body.order);
  else if (body.action === 'updateProduct') out = updateProduct(body.id, body.wholesale, body.retail, body.stock, body.status);
  else if (body.action === 'addProduct') out = addProduct(body.product);
  else if (body.action === 'deleteProduct') out = deleteProduct(body.id);
  else if (body.action === 'deleteOrder') out = deleteOrder(body.orderNo);
  else if (body.action === 'deleteCustomer') out = deleteCustomer(body.phone);
  else if (body.action === 'verifyPayment') out = verifyPayment(body.orderNo, body.trxId, body.approved);
  else if (body.action === 'recordPaymentAgainstDue') out = recordPaymentAgainstDue(body.phone, body.amount, body.method, body.note);
  else if (body.action === 'setOrderStatus') out = setOrderStatus(body.orderNo, body.status);
  else if (body.action === 'saveSettings') out = saveSettings(body.values);
  else if (body.action === 'saveAnnouncement') out = saveAnnouncement(body.announcement);
  else if (body.action === 'deleteAnnouncement') out = deleteAnnouncement(body.id);
  else out = { error: 'অজানা action' };
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
