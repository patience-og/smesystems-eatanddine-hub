// ============================================================
//  Eat & Dine Hub — Code.gs
//  Google Apps Script Backend
//  SME Systems Studio — Patience Oduori
// ============================================================

var SS_ID = '1X4p5wc0Qk8SAtc4IGKLl5iZx2AfQCaEC6xsvbLQefLs';

// ─── CORE HELPERS ─────────────────────────────────────────────────────────────
function ss() { return SpreadsheetApp.openById(SS_ID); }
function sh(name) { return ss().getSheetByName(name); }
function rows(name) { return sh(name).getDataRange().getValues(); }
function tz() { return Session.getScriptTimeZone(); }
function fdate(d) { try { return Utilities.formatDate(new Date(d), tz(), 'yyyy-MM-dd'); } catch(e) { return ''; } }
function ftime(t) {
  if (!t) return '';
  try {
    if (t instanceof Date) return Utilities.formatDate(t, tz(), 'HH:mm');
    var s = String(t).trim();
    if (/^\d{1,2}:\d{2}$/.test(s)) return s;
    var d = new Date(s);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, tz(), 'HH:mm');
    return s;
  } catch(e) { return String(t); }
}
function uid(p) { return (p||'X') + '_' + new Date().getTime() + '_' + Math.floor(Math.random()*9999); }

// ─── SECURITY: API KEYS ───────────────────────────────────────────────────────
function getProp(key) {
  return PropertiesService.getScriptProperties().getProperty(key) || '';
}

// ─── ERROR LOGGING ────────────────────────────────────────────────────────────
function logError(fnName, message) {
  try {
    sh('Audit Log').appendRow([new Date(), 'System', 'ERROR', fnName + ': ' + message, '', '']);
  } catch(e) {}
}

// ─── AUDIT LOGGING ────────────────────────────────────────────────────────────
function logAudit(user, action, details, oldVal, newVal) {
  try {
    sh('Audit Log').appendRow([new Date(), user || 'System', action, details || '', oldVal || '', newVal || '']);
  } catch(e) {}
}

// ─── DEVELOPER ALERTS ─────────────────────────────────────────────────────────
function sendDeveloperAlert(subject, body) {
  try {
    var email = getProp('DEVELOPER_EMAIL');
    if (!email) return;
    MailApp.sendEmail({
      to: email,
      subject: '[Eat & Dine Hub Alert] ' + subject,
      body: body + '\n\nTimestamp: ' + new Date().toString()
    });
  } catch(e) {}
}

// ─── PASSWORD HASHING ─────────────────────────────────────────────────────────
function hashPassword(password) {
  var raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    password,
    Utilities.Charset.UTF_8
  );
  return raw.map(function(b) {
    return ('0' + (b & 0xFF).toString(16)).slice(-2);
  }).join('');
}

// ─── SERVE WEB APP ────────────────────────────────────────────────────────────
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Eat & Dine Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─── LOGIN ────────────────────────────────────────────────────────────────────
function loginUser(username, password) {
  try {
    var cache = CacheService.getScriptCache();
    var lockKey = 'locked_' + username;
    var failKey = 'fail_' + username;

    // Check if locked
    if (cache.get(lockKey)) {
      return { success: false, error: 'Account locked. Try again in 15 minutes.' };
    }

    // Default users — in production replace with sheet-based users
    var defaults = {
      admin:   { password: hashPassword('admin123'),   name: 'Admin',   role: 'admin' },
      waiter:  { password: hashPassword('waiter123'),  name: 'Waiter',  role: 'waiter' },
      kitchen: { password: hashPassword('kitchen123'), name: 'Kitchen', role: 'kitchen' }
    };

    var hashedInput = hashPassword(password);
    var user = defaults[username];

    if (user && user.password === hashedInput) {
      cache.remove(failKey);
      cache.remove(lockKey);
      logAudit(username, 'LOGIN_SUCCESS', username, '', '');
      return { success: true, user: { name: user.name, role: user.role } };
    }

    // Failed attempt
    var fails = parseInt(cache.get(failKey) || '0') + 1;
    cache.put(failKey, String(fails), 900);
    if (fails >= 5) {
      cache.put(lockKey, 'true', 900);
      logAudit('System', 'ACCOUNT_LOCKED', username, '', '');
      sendDeveloperAlert('Account Locked — ' + username, '5 failed login attempts');
      return { success: false, error: 'Too many failed attempts. Account locked for 15 minutes.' };
    }
    logAudit('System', 'LOGIN_FAILED', username, '', fails + ' attempts');
    return { success: false, error: 'Invalid username or password. ' + (5 - fails) + ' attempts remaining.' };
  } catch(e) {
    logError('loginUser', e.message);
    return { success: false, error: e.message };
  }
}

// ─── SETTINGS ────────────────────────────────────────────────────────────────
function getSettings() {
  try {
    var data = rows('Settings');
    var s = {};
    for (var i = 1; i < data.length; i++) { if (data[i][0]) s[String(data[i][0])] = data[i][1]; }
    return { success: true, data: s };
  } catch(e) {
    logError('getSettings', e.message);
    return { success: true, data: { restaurantName: 'Eat & Dine Hub', currency: 'KES', serviceCharge: 10 } };
  }
}

function saveSettings(data) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Settings');
    var existing = sheet.getDataRange().getValues();
    var map = {};
    for (var i = 1; i < existing.length; i++) map[existing[i][0]] = i + 1;
    for (var k in data) {
      if (map[k]) sheet.getRange(map[k], 2).setValue(data[k]);
      else sheet.appendRow([k, data[k]]);
    }
    lock.releaseLock();
    logAudit('Admin', 'SETTINGS_UPDATED', '', '', '');
    return { success: true };
  } catch(e) {
    logError('saveSettings', e.message);
    return { success: false, error: e.message };
  }
}

// ─── DASHBOARD ───────────────────────────────────────────────────────────────
function getDashboard() {
  try {
    var ordersData = rows('Orders');
    var today = fdate(new Date());
    var totalRev = 0, totalOrders = 0, todayRev = 0, todayOrders = 0;
    var dateRev = {}, catRev = {};
    var recent = [];

    for (var i = 1; i < ordersData.length; i++) {
      var r = ordersData[i];
      if (!r[0]) continue;
      var d = fdate(r[1]);
      var total = parseFloat(r[9]) || 0;
      totalRev += total;
      totalOrders++;
      dateRev[d] = (dateRev[d] || 0) + total;
      if (d === today) { todayRev += total; todayOrders++; }
    }

    // Build catRev from Order Items
    try {
      var itemsData = rows('Order Items');
      for (var i = 1; i < itemsData.length; i++) {
        if (!itemsData[i][0]) continue;
        var cat = String(itemsData[i][7] || 'Other');
        var lt = parseFloat(itemsData[i][6]) || 0;
        if (lt > 0) catRev[cat] = (catRev[cat] || 0) + lt;
      }
    } catch(e2) {}

    // Trend — last 7 dates sorted
    var sortedDates = Object.keys(dateRev).sort();
    var trend = {};
    var last7 = sortedDates.slice(-7);
    for (var i = 0; i < last7.length; i++) trend[last7[i]] = dateRev[last7[i]];

    // Recent 8
    for (var i = ordersData.length - 1; i >= 1 && recent.length < 8; i--) {
      var r = ordersData[i];
      if (!r[0]) continue;
      recent.push({ date: fdate(r[1]), receiptNo: String(r[3]), tableNum: r[4], waiter: String(r[6] || ''), total: parseFloat(r[9]) || 0, payment: String(r[10] || '') });
    }

    // Tables
    var tablesData = rows('Tables');
    var occupied = 0, available = 0;
    for (var i = 1; i < tablesData.length; i++) {
      if (!tablesData[i][0]) continue;
      var st = String(tablesData[i][2] || '');
      if (st === 'occupied') occupied++;
      if (st === 'available') available++;
    }

    // Waiters
    var waitersData = rows('Waiters');
    var totalWaiters = 0;
    for (var i = 1; i < waitersData.length; i++) { if (waitersData[i][0]) totalWaiters++; }

    return {
      success: true,
      totalRev: totalRev, totalOrders: totalOrders,
      todayRev: todayRev, todayOrders: todayOrders,
      occupied: occupied, available: available,
      totalWaiters: totalWaiters,
      trend: trend, catRev: catRev, recent: recent
    };
  } catch(e) {
    logError('getDashboard', e.message);
    return { success: false, error: e.message };
  }
}

// ─── MENU ITEMS ───────────────────────────────────────────────────────────────
function getMenuItems() {
  try {
    var data = rows('Menu Items');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      out.push({
        id: String(data[i][0]), name: String(data[i][1]), category: String(data[i][2]),
        price: parseFloat(data[i][3]) || 0, cost: parseFloat(data[i][4]) || 0,
        prepTime: parseInt(data[i][5]) || 15, imageUrl: String(data[i][6] || ''),
        emoji: String(data[i][7] || '🍽️'), description: String(data[i][8] || ''),
        status: String(data[i][9] || 'Available')
      });
    }
    return { success: true, data: out };
  } catch(e) {
    logError('getMenuItems', e.message);
    return { success: false, error: e.message };
  }
}

function addMenuItem(d) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var id = uid('MNU');
    sh('Menu Items').appendRow([id, d.name, d.category, parseFloat(d.price)||0, parseFloat(d.cost)||0, parseInt(d.prepTime)||15, d.imageUrl||'', d.emoji||'🍽️', d.description||'', d.status||'Available', new Date()]);
    lock.releaseLock();
    logAudit('Admin', 'MENU_ITEM_ADDED', d.name, '', d.price);
    return { success: true, id: id };
  } catch(e) {
    logError('addMenuItem', e.message);
    return { success: false, error: e.message };
  }
}

function updateMenuItem(d) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Menu Items');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(d.id)) {
        sheet.getRange(i+1,1,1,11).setValues([[d.id, d.name, d.category, parseFloat(d.price)||0, parseFloat(d.cost)||0, parseInt(d.prepTime)||15, d.imageUrl||'', d.emoji||'🍽️', d.description||'', d.status||'Available', data[i][10]]]);
        lock.releaseLock();
        logAudit('Admin', 'MENU_ITEM_UPDATED', d.name, '', d.price);
        return { success: true };
      }
    }
    lock.releaseLock();
    return { success: false, error: 'Item not found' };
  } catch(e) {
    logError('updateMenuItem', e.message);
    return { success: false, error: e.message };
  }
}

function deleteMenuItem(id) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Menu Items');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        sheet.deleteRow(i+1);
        lock.releaseLock();
        logAudit('Admin', 'MENU_ITEM_DELETED', id, '', '');
        return { success: true };
      }
    }
    lock.releaseLock();
    return { success: false, error: 'Item not found' };
  } catch(e) {
    logError('deleteMenuItem', e.message);
    return { success: false, error: e.message };
  }
}

// ─── TABLES ───────────────────────────────────────────────────────────────────
function getTables() {
  try {
    var data = rows('Tables');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      out.push({
        num: parseInt(data[i][0]), seats: parseInt(data[i][1]) || 2,
        status: String(data[i][2] || 'available'), waiter: String(data[i][3] || ''),
        orderTotal: parseFloat(data[i][4]) || 0, orderTime: ftime(data[i][5]),
        orderId: String(data[i][6] || ''), notes: String(data[i][7] || '')
      });
    }
    return { success: true, data: out };
  } catch(e) {
    logError('getTables', e.message);
    return { success: false, error: e.message };
  }
}

function updateTableStatus(tableNum, status, waiter, orderTotal, orderTime, orderId) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Tables');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (parseInt(data[i][0]) === parseInt(tableNum)) {
        sheet.getRange(i+1, 3).setValue(status);
        sheet.getRange(i+1, 4).setValue(waiter || '');
        sheet.getRange(i+1, 5).setValue(orderTotal || 0);
        sheet.getRange(i+1, 6).setValue(orderTime || '');
        sheet.getRange(i+1, 7).setValue(orderId || '');
        lock.releaseLock();
        logAudit(waiter||'System', 'TABLE_STATUS_CHANGED', 'Table ' + tableNum, data[i][2], status);
        return { success: true };
      }
    }
    lock.releaseLock();
    return { success: false, error: 'Table not found' };
  } catch(e) {
    logError('updateTableStatus', e.message);
    return { success: false, error: e.message };
  }
}

// ─── ORDERS ───────────────────────────────────────────────────────────────────
function createOrder(orderData) {
  try {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) {
      sendDeveloperAlert('LockService Failed — createOrder', 'Table: ' + orderData.tableNum + ' | Amount: ' + orderData.total);
      return { success: false, error: 'System busy. Please try again.' };
    }

    var ordersSheet = sh('Orders');
    var itemsSheet = sh('Order Items');

    var receiptNo = 'EDH-' + (1000 + ordersSheet.getLastRow());
    var now = new Date();
    var dateStr = fdate(now);
    var timeStr = Utilities.formatDate(now, tz(), 'HH:mm');
    var orderId = uid('ORD');

    ordersSheet.appendRow([
      orderId, dateStr, timeStr, receiptNo,
      orderData.tableNum, orderData.waiterId || '',
      orderData.waiterName || '', parseFloat(orderData.subtotal) || 0,
      parseFloat(orderData.serviceCharge) || 0, parseFloat(orderData.total) || 0,
      orderData.paymentMethod || 'Cash', parseFloat(orderData.amountPaid) || 0,
      orderData.cashier || 'Cashier', now
    ]);

    // Record order items
    for (var i = 0; i < orderData.items.length; i++) {
      var item = orderData.items[i];
      itemsSheet.appendRow([uid('ITM'), orderId, receiptNo, item.name, item.qty, item.price, item.price * item.qty, item.category || '']);
    }

    // Update table status to cleaning after payment
    updateTableStatus(orderData.tableNum, 'cleaning', '', 0, '', '');

    // Update waiter stats
    if (orderData.waiterId) {
      updateWaiterStats(orderData.waiterId, parseFloat(orderData.total) || 0);
    }

    lock.releaseLock();
    logAudit(orderData.waiterName || 'System', 'ORDER_CREATED', receiptNo + ' Table ' + orderData.tableNum, '', orderData.total);
    return { success: true, receipt: receiptNo, orderId: orderId };
  } catch(e) {
    logError('createOrder', e.message);
    sendDeveloperAlert('createOrder CRASHED', e.message);
    return { success: false, error: e.message };
  }
}

function sendToKitchen(kitchenData) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);

    // Save kitchen ticket to sheet
    var sheet = ss().getSheetByName('Kitchen Orders');
    if (!sheet) {
      sheet = ss().insertSheet('Kitchen Orders');
      sheet.appendRow(['ID','TableNum','WaiterName','Time','Status','ItemsJSON','CreatedAt']);
    }
    var ticketId = uid('KIT');
    sheet.appendRow([
      ticketId,
      kitchenData.tableNum,
      kitchenData.waiterName || '',
      kitchenData.time || Utilities.formatDate(new Date(), tz(), 'HH:mm'),
      'Cooking',
      JSON.stringify(kitchenData.items || []),
      new Date()
    ]);

    // Update table status to occupied
    updateTableStatus(kitchenData.tableNum, 'occupied', kitchenData.waiterName, kitchenData.subtotal, kitchenData.time, ticketId);
    lock.releaseLock();
    logAudit(kitchenData.waiterName || 'System', 'ORDER_SENT_KITCHEN', 'Table ' + kitchenData.tableNum, '', ticketId);
    return { success: true, ticketId: ticketId };
  } catch(e) {
    logError('sendToKitchen', e.message);
    return { success: false, error: e.message };
  }
}

function getKitchenOrders() {
  try {
    var sheet = ss().getSheetByName('Kitchen Orders');
    if (!sheet) return { success: true, data: [] };
    var data = sheet.getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var status = String(data[i][4] || 'Cooking');
      if (status === 'Done') continue; // Don't show completed orders
      var items = [];
      try { items = JSON.parse(String(data[i][5] || '[]')); } catch(e2) {}
      out.push({
        id: String(data[i][0]),
        tableNum: parseInt(data[i][1]),
        waiter: String(data[i][2] || ''),
        time: ftime(data[i][3]),
        status: status,
        items: items
      });
    }
    return { success: true, data: out };
  } catch(e) {
    logError('getKitchenOrders', e.message);
    return { success: false, error: e.message };
  }
}

function updateKitchenOrderStatus(id, status) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = ss().getSheetByName('Kitchen Orders');
    if (!sheet) { lock.releaseLock(); return { success: false, error: 'Kitchen Orders sheet not found' }; }
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        sheet.getRange(i+1, 5).setValue(status);
        // If done, mark table as cleaning
        if (status === 'Done') {
          updateTableStatus(parseInt(data[i][1]), 'cleaning', '', 0, '', '');
        }
        lock.releaseLock();
        logAudit('Kitchen', 'KITCHEN_ORDER_' + status.toUpperCase(), 'Table ' + data[i][1], data[i][4], status);
        return { success: true };
      }
    }
    lock.releaseLock();
    return { success: false, error: 'Ticket not found' };
  } catch(e) {
    logError('updateKitchenOrderStatus', e.message);
    return { success: false, error: e.message };
  }
}

function getOrders(limit) {
  try {
    var data = rows('Orders');
    var out = [];
    var max = limit || 200;
    for (var i = data.length - 1; i >= 1 && out.length < max; i--) {
      if (!data[i][0]) continue;
      out.push({
        id: String(data[i][0]), date: fdate(data[i][1]), time: ftime(data[i][2]),
        receiptNo: String(data[i][3]), tableNum: data[i][4],
        waiter: String(data[i][6] || ''), subtotal: parseFloat(data[i][7]) || 0,
        serviceCharge: parseFloat(data[i][8]) || 0, total: parseFloat(data[i][9]) || 0,
        payment: String(data[i][10] || '')
      });
    }
    return { success: true, data: out };
  } catch(e) {
    logError('getOrders', e.message);
    return { success: false, error: e.message };
  }
}

function getOrderItems(orderId) {
  try {
    var data = rows('Order Items');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]) === String(orderId)) {
        out.push({ name: String(data[i][3]), qty: data[i][4], price: data[i][5], total: data[i][6] });
      }
    }
    return { success: true, data: out };
  } catch(e) {
    logError('getOrderItems', e.message);
    return { success: false, error: e.message };
  }
}

function getOrdersReport(start, end) {
  try {
    var data = rows('Orders');
    var out = [], total = 0;
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var d = fdate(data[i][1]);
      if (d >= start && d <= end) {
        out.push({ date: d, receiptNo: String(data[i][3]), tableNum: data[i][4], waiter: String(data[i][6] || ''), total: parseFloat(data[i][9]) || 0, payment: String(data[i][10] || '') });
        total += parseFloat(data[i][9]) || 0;
      }
    }
    return { success: true, data: out, total: total };
  } catch(e) {
    logError('getOrdersReport', e.message);
    return { success: false, error: e.message };
  }
}

// ─── WAITERS ──────────────────────────────────────────────────────────────────
function getWaiters() {
  try {
    var data = rows('Waiters');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      out.push({ id: String(data[i][0]), name: String(data[i][1]), phone: String(data[i][2] || ''), shift: String(data[i][3] || ''), totalSales: parseFloat(data[i][4]) || 0, totalOrders: parseInt(data[i][5]) || 0, dateAdded: fdate(data[i][6]) });
    }
    return { success: true, data: out };
  } catch(e) {
    logError('getWaiters', e.message);
    return { success: false, error: e.message };
  }
}

function addWaiter(d) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var id = uid('WTR');
    sh('Waiters').appendRow([id, d.name, d.phone || '', d.shift || 'Full Day', 0, 0, new Date()]);
    lock.releaseLock();
    logAudit('Admin', 'WAITER_ADDED', d.name, '', '');
    return { success: true, id: id };
  } catch(e) {
    logError('addWaiter', e.message);
    return { success: false, error: e.message };
  }
}

function updateWaiter(d) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Waiters');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(d.id)) {
        sheet.getRange(i+1,1,1,7).setValues([[d.id, d.name, d.phone||'', d.shift||'Full Day', data[i][4], data[i][5], data[i][6]]]);
        lock.releaseLock();
        logAudit('Admin', 'WAITER_UPDATED', d.name, '', '');
        return { success: true };
      }
    }
    lock.releaseLock();
    return { success: false, error: 'Waiter not found' };
  } catch(e) {
    logError('updateWaiter', e.message);
    return { success: false, error: e.message };
  }
}

function deleteWaiter(id) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Waiters');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        sheet.deleteRow(i+1);
        lock.releaseLock();
        logAudit('Admin', 'WAITER_DELETED', id, '', '');
        return { success: true };
      }
    }
    lock.releaseLock();
    return { success: false, error: 'Waiter not found' };
  } catch(e) {
    logError('deleteWaiter', e.message);
    return { success: false, error: e.message };
  }
}

function updateWaiterStats(waiterId, amount) {
  try {
    var sheet = sh('Waiters');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(waiterId)) {
        sheet.getRange(i+1, 5).setValue((parseFloat(data[i][4]) || 0) + amount);
        sheet.getRange(i+1, 6).setValue((parseInt(data[i][5]) || 0) + 1);
        return;
      }
    }
  } catch(e) {}
}

function getWaiterReport(start, end) {
  try {
    var data = rows('Orders');
    var waiterRev = {}, waiterOrders = {};
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var d = fdate(data[i][1]);
      if (d >= start && d <= end) {
        var name = String(data[i][6] || 'Unknown');
        waiterRev[name] = (waiterRev[name] || 0) + (parseFloat(data[i][9]) || 0);
        waiterOrders[name] = (waiterOrders[name] || 0) + 1;
      }
    }
    var out = Object.keys(waiterRev).map(function(name) {
      return { name: name, revenue: waiterRev[name], orders: waiterOrders[name], avg: Math.round(waiterRev[name] / waiterOrders[name]) };
    });
    out.sort(function(a, b) { return b.revenue - a.revenue; });
    return { success: true, data: out };
  } catch(e) {
    logError('getWaiterReport', e.message);
    return { success: false, error: e.message };
  }
}

// ─── EXPENSES ─────────────────────────────────────────────────────────────────
function getExpenses() {
  try {
    var data = rows('Expenses');
    var out = [];
    for (var i = data.length - 1; i >= 1; i--) {
      if (!data[i][0]) continue;
      out.push({ id: String(data[i][0]), date: fdate(data[i][1]), category: String(data[i][2] || ''), description: String(data[i][3] || ''), amount: parseFloat(data[i][4]) || 0, notes: String(data[i][5] || ''), recordedBy: String(data[i][6] || '') });
    }
    return { success: true, data: out };
  } catch(e) {
    logError('getExpenses', e.message);
    return { success: false, error: e.message };
  }
}

function addExpense(d) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var id = uid('EXP');
    sh('Expenses').appendRow([id, fdate(new Date()), d.category, d.description, parseFloat(d.amount) || 0, d.notes || '', d.recordedBy || '']);
    lock.releaseLock();
    logAudit(d.recordedBy || 'Admin', 'EXPENSE_ADDED', d.description, '', d.amount);
    return { success: true };
  } catch(e) {
    logError('addExpense', e.message);
    return { success: false, error: e.message };
  }
}

function deleteExpense(id) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Expenses');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        logAudit('Admin', 'EXPENSE_DELETED', data[i][3], data[i][4], '');
        sheet.deleteRow(i+1);
        lock.releaseLock();
        return { success: true };
      }
    }
    lock.releaseLock();
    return { success: false, error: 'Expense not found' };
  } catch(e) {
    logError('deleteExpense', e.message);
    return { success: false, error: e.message };
  }
}

// ─── REPORTS ──────────────────────────────────────────────────────────────────
function getProfitLoss(start, end) {
  try {
    var ordersData = rows('Orders');
    var itemsData = rows('Order Items');
    var expData = rows('Expenses');
    var menuData = rows('Menu Items');

    var costMap = {};
    for (var i = 1; i < menuData.length; i++) {
      if (menuData[i][1]) costMap[String(menuData[i][1])] = parseFloat(menuData[i][4]) || 0;
    }

    var rev = 0, orderIds = {};
    for (var i = 1; i < ordersData.length; i++) {
      if (!ordersData[i][0]) continue;
      var d = fdate(ordersData[i][1]);
      if (d >= start && d <= end) {
        rev += parseFloat(ordersData[i][9]) || 0;
        orderIds[ordersData[i][0]] = true;
      }
    }

    var cogs = 0;
    for (var i = 1; i < itemsData.length; i++) {
      if (orderIds[itemsData[i][1]]) {
        cogs += (costMap[String(itemsData[i][3])] || 0) * (parseInt(itemsData[i][4]) || 0);
      }
    }

    var exps = 0;
    for (var i = 1; i < expData.length; i++) {
      if (!expData[i][0]) continue;
      var d = fdate(expData[i][1]);
      if (d >= start && d <= end) exps += parseFloat(expData[i][4]) || 0;
    }

    var gross = rev - cogs, net = gross - exps;
    return {
      success: true,
      data: { revenue: rev, cogs: cogs, grossProfit: gross, expenses: exps, netProfit: net,
              grossMargin: rev > 0 ? Math.round(gross / rev * 100) : 0,
              netMargin: rev > 0 ? Math.round(net / rev * 100) : 0 }
    };
  } catch(e) {
    logError('getProfitLoss', e.message);
    return { success: false, error: e.message };
  }
}

function getTopMenuItems(start, end) {
  try {
    var ordersData = rows('Orders');
    var itemsData = rows('Order Items');
    var orderIds = {};
    for (var i = 1; i < ordersData.length; i++) {
      if (!ordersData[i][0]) continue;
      var d = fdate(ordersData[i][1]);
      if (d >= start && d <= end) orderIds[ordersData[i][0]] = true;
    }
    var itemRev = {}, itemQty = {};
    for (var i = 1; i < itemsData.length; i++) {
      if (!itemsData[i][0]) continue;
      if (!orderIds[itemsData[i][1]]) continue;
      var name = String(itemsData[i][3]);
      itemRev[name] = (itemRev[name] || 0) + (parseFloat(itemsData[i][6]) || 0);
      itemQty[name] = (itemQty[name] || 0) + (parseInt(itemsData[i][4]) || 0);
    }
    var out = Object.keys(itemRev).map(function(name) {
      return { name: name, qty: itemQty[name], revenue: itemRev[name] };
    });
    out.sort(function(a, b) { return b.revenue - a.revenue; });
    return { success: true, data: out.slice(0, 10) };
  } catch(e) {
    logError('getTopMenuItems', e.message);
    return { success: false, error: e.message };
  }
}

// ─── MONTHLY AUTO-ARCHIVE ─────────────────────────────────────────────────────
function archiveOldOrders() {
  try {
    var sheet = sh('Orders');
    var data = sheet.getDataRange().getValues();
    var cutoff = new Date();
    cutoff.setDate(cutoff.getDate() - 60);

    var archiveSheet = ss().getSheetByName('Orders Archive');
    if (!archiveSheet) {
      archiveSheet = ss().insertSheet('Orders Archive');
      archiveSheet.appendRow(data[0]); // Copy headers
      archiveSheet.hideSheet();
    }

    var toDelete = [];
    for (var i = data.length - 1; i >= 1; i--) {
      if (!data[i][0]) continue;
      try {
        var orderDate = new Date(data[i][1]);
        if (orderDate < cutoff) {
          archiveSheet.appendRow(data[i]);
          toDelete.push(i + 1);
        }
      } catch(e2) {}
    }

    for (var i = 0; i < toDelete.length; i++) {
      sheet.deleteRow(toDelete[i] - i);
    }

    logAudit('System', 'ARCHIVE_COMPLETED', toDelete.length + ' orders archived', '', '');
    Logger.log('Archived ' + toDelete.length + ' orders');
    return { success: true, archived: toDelete.length };
  } catch(e) {
    logError('archiveOldOrders', e.message);
    return { success: false, error: e.message };
  }
}

// ─── TRIGGERS ─────────────────────────────────────────────────────────────────
function createMonthlyArchiveTrigger() {
  ScriptApp.newTrigger('archiveOldOrders')
    .timeBased()
    .onMonthDay(1)
    .atHour(2)
    .create();
  Logger.log('Monthly archive trigger created — runs 1st of every month at 2am');
}

function createDailyReportTrigger() {
  ScriptApp.newTrigger('sendDailyReport')
    .timeBased()
    .everyDays(1)
    .atHour(22)
    .create();
  Logger.log('Daily report trigger created — runs at 10pm every day');
}

function sendDailyReport() {
  try {
    var email = getProp('DEVELOPER_EMAIL') || Session.getActiveUser().getEmail();
    if (!email) return;
    var settings = getSettings();
    var name = settings.success ? (settings.data.restaurantName || 'Eat & Dine Hub') : 'Eat & Dine Hub';
    var today = fdate(new Date());
    var data = rows('Orders');
    var rev = 0, orders = 0;
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (fdate(data[i][1]) === today) { rev += parseFloat(data[i][9]) || 0; orders++; }
    }
    MailApp.sendEmail({
      to: email,
      subject: name + ' Daily Report — ' + today,
      body: 'Daily Summary\n\nDate: ' + today + '\nRevenue: KES ' + rev.toLocaleString() + '\nOrders: ' + orders + '\n\nPowered by SME Systems Studio'
    });
  } catch(e) {
    logError('sendDailyReport', e.message);
  }
}

// ─── SEED DATA ────────────────────────────────────────────────────────────────
function seedAllData() {
  try {
    seedMenuItems();
    seedTables();
    seedWaiters();
    seedExpenses();
    seedOrdersAndItems();
    Logger.log('✅ All Eat & Dine Hub data seeded successfully!');
  } catch(e) {
    Logger.log('ERROR: ' + e.message);
  }
}

function seedMenuItems() {
  var sheet = sh('Menu Items');
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow()-1, 11).clearContent();
  var items = [
    ['MNU_001','Nyama Choma (500g)','Grills',1200,550,25,'https://images.unsplash.com/photo-1544025162-d76694265947?w=300&q=80','🍖','Kenyan-style roasted goat meat','Available'],
    ['MNU_002','Grilled Tilapia','Seafood',950,400,20,'https://images.unsplash.com/photo-1519708227418-c8fd9a32b7a2?w=300&q=80','🐟','Whole tilapia grilled with herbs','Available'],
    ['MNU_003','Pilau Rice','Mains',450,150,10,'https://images.unsplash.com/photo-1596560548464-f010549b84d7?w=300&q=80','🍛','Spiced Kenyan pilau','Available'],
    ['MNU_004','Chips & Chicken','Mains',650,280,20,'https://images.unsplash.com/photo-1562967914-608f82629710?w=300&q=80','🍗','Crispy chips with fried chicken','Available'],
    ['MNU_005','Samosa (3 pcs)','Starters',180,60,8,'https://images.unsplash.com/photo-1601050690597-df0568f70950?w=300&q=80','🥟','Crispy beef samosas','Available'],
    ['MNU_006','Ugali & Sukuma','Mains',350,100,15,'https://images.unsplash.com/photo-1567364816519-cbc9c4fffbd7?w=300&q=80','🌽','Ugali served with sukuma wiki','Available'],
    ['MNU_007','Tusker Beer (500ml)','Beverages',320,180,2,'https://images.unsplash.com/photo-1535958636474-b021ee887b13?w=300&q=80','🍺','Cold Tusker lager','Available'],
    ['MNU_008','Fresh Juice','Beverages',250,80,5,'https://images.unsplash.com/photo-1534353436294-0dbd4bdac845?w=300&q=80','🥤','Seasonal fresh fruit juice','Available'],
    ['MNU_009','Kachumbari Salad','Starters',200,70,5,'https://images.unsplash.com/photo-1512621776951-a57141f2eefd?w=300&q=80','🥗','Fresh tomato and onion salad','Available'],
    ['MNU_010','Mandazi (4 pcs)','Desserts',150,50,10,'https://images.unsplash.com/photo-1551024506-0bccd828d307?w=300&q=80','🍩','Sweet fried dough','Available'],
    ['MNU_011','T-Bone Steak','Grills',2200,1100,30,'https://images.unsplash.com/photo-1546833999-b9f581a1996d?w=300&q=80','🥩','500g T-bone with fries and salad','Available'],
    ['MNU_012','Vegetable Curry','Vegetarian',550,180,15,'https://images.unsplash.com/photo-1455619452474-d2be8b1e70cd?w=300&q=80','🍲','Mixed vegetable curry with rice','Available'],
    ['MNU_013','Chicken Wings (6 pcs)','Starters',580,220,15,'https://images.unsplash.com/photo-1527477396000-e27163b481c2?w=300&q=80','🍗','Spicy grilled chicken wings','Available'],
    ['MNU_014','Mango Sorbet','Desserts',280,80,5,'https://images.unsplash.com/photo-1488900128323-21503983a07e?w=300&q=80','🥭','Fresh mango sorbet','Available'],
    ['MNU_015','Soda (500ml)','Beverages',100,50,1,'','🥤','Assorted sodas','Available'],
    ['MNU_016','Beef Burger','Mains',750,320,18,'https://images.unsplash.com/photo-1568901346375-23c9450c58cd?w=300&q=80','🍔','Beef burger with fries','Available'],
    ['MNU_017','Prawn Cocktail','Seafood',1100,550,12,'https://images.unsplash.com/photo-1565680018434-b513d5e5fd47?w=300&q=80','🦐','Chilled prawns with cocktail sauce','Available'],
    ['MNU_018','Mocktail','Cocktails',350,100,5,'https://images.unsplash.com/photo-1544145945-f90425340c7e?w=300&q=80','🍹','House special mocktail','Available'],
  ];
  for (var i = 0; i < items.length; i++) sheet.appendRow(items[i].concat([new Date()]));
  Logger.log('✅ Menu Items seeded: ' + items.length + ' items');
}

function seedTables() {
  var sheet = sh('Tables');
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow()-1, 8).clearContent();
  var tables = [
    [1,2,'available','',0,'','','Window seat'],
    [2,4,'available','',0,'','',''],
    [3,4,'available','',0,'','',''],
    [4,6,'available','',0,'','','Large group'],
    [5,2,'available','',0,'','',''],
    [6,4,'available','',0,'','',''],
    [7,8,'available','',0,'','','VIP section'],
    [8,4,'available','',0,'','',''],
    [9,2,'available','',0,'','',''],
    [10,6,'available','',0,'','','Outside terrace'],
    [11,4,'available','',0,'','',''],
    [12,10,'available','',0,'','','Private dining'],
  ];
  for (var i = 0; i < tables.length; i++) sheet.appendRow(tables[i]);
  Logger.log('✅ Tables seeded: ' + tables.length + ' tables');
}

function seedWaiters() {
  var sheet = sh('Waiters');
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow()-1, 7).clearContent();
  sheet.appendRow(['WTR_001','John Kamau','+254 712 111 000','Morning',145600,234,new Date()]);
  sheet.appendRow(['WTR_002','Faith Wanjiku','+254 723 222 111','Afternoon',98400,178,new Date()]);
  sheet.appendRow(['WTR_003','Peter Omondi','+254 734 333 222','Evening',112000,195,new Date()]);
  Logger.log('✅ Waiters seeded: 3 staff');
}

function seedExpenses() {
  var sheet = sh('Expenses');
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow()-1, 7).clearContent();
  var expenses = [
    ['EXP_001','2024-05-01','Rent','May restaurant rent',85000,'','Admin'],
    ['EXP_002','2024-05-03','Ingredients','Meat and seafood restock',45000,'','Admin'],
    ['EXP_003','2024-05-08','Ingredients','Vegetables and spices',12000,'','Admin'],
    ['EXP_004','2024-05-10','Salaries','Staff salaries — 8 staff',180000,'','Admin'],
    ['EXP_005','2024-05-12','Utilities','Electricity, water, gas',28000,'','Admin'],
    ['EXP_006','2024-05-15','Ingredients','Beverages restock',18000,'','Admin'],
    ['EXP_007','2024-05-18','Equipment','Kitchen equipment repair',15000,'','Admin'],
    ['EXP_008','2024-05-20','Marketing','Social media ads',8000,'','Admin'],
    ['EXP_009','2024-05-22','Ingredients','Weekend restock',22000,'','Admin'],
    ['EXP_010','2024-05-25','Miscellaneous','Cleaning supplies',3500,'','Admin'],
  ];
  for (var i = 0; i < expenses.length; i++) sheet.appendRow(expenses[i]);
  Logger.log('✅ Expenses seeded: ' + expenses.length + ' records');
}

function seedOrdersAndItems() {
  var ordersSheet = sh('Orders');
  var itemsSheet = sh('Order Items');
  if (ordersSheet.getLastRow() > 1) ordersSheet.getRange(2, 1, ordersSheet.getLastRow()-1, 14).clearContent();
  if (itemsSheet.getLastRow() > 1) itemsSheet.getRange(2, 1, itemsSheet.getLastRow()-1, 8).clearContent();

  var waiters = [['WTR_001','John Kamau'],['WTR_002','Faith Wanjiku'],['WTR_003','Peter Omondi']];
  var payments = ['M-Pesa','Cash','M-Pesa','Card','Cash','M-Pesa'];
  var tables = [1,2,3,4,5,6,7,8];
  var menuItems = [
    {name:'Nyama Choma (500g)',price:1200,cat:'Grills'},
    {name:'Grilled Tilapia',price:950,cat:'Seafood'},
    {name:'Chips & Chicken',price:650,cat:'Mains'},
    {name:'Pilau Rice',price:450,cat:'Mains'},
    {name:'T-Bone Steak',price:2200,cat:'Grills'},
    {name:'Fresh Juice',price:250,cat:'Beverages'},
    {name:'Tusker Beer (500ml)',price:320,cat:'Beverages'},
    {name:'Samosa (3 pcs)',price:180,cat:'Starters'},
  ];

  var itemCounter = 1;
  for (var i = 0; i < 25; i++) {
    var daysAgo = Math.floor(i / 3);
    var d = new Date(); d.setDate(d.getDate() - daysAgo);
    var dateStr = fdate(d);
    var timeStr = (9 + (i % 8)) + ':' + (i % 2 === 0 ? '00' : '30');
    var waiter = waiters[i % waiters.length];
    var table = tables[i % tables.length];
    var payment = payments[i % payments.length];
    var orderId = 'ORD_' + String(i + 1).padStart(3, '0');
    var receiptNo = 'EDH-' + (1001 + i);

    // Pick 2-3 items
    var orderItems = [];
    var numItems = 2 + (i % 2);
    for (var j = 0; j < numItems; j++) {
      var menuItem = menuItems[(i + j) % menuItems.length];
      var qty = 1 + (j % 2);
      orderItems.push({ name: menuItem.name, price: menuItem.price, qty: qty, cat: menuItem.cat });
    }

    var subtotal = orderItems.reduce(function(a, x) { return a + x.price * x.qty; }, 0);
    var serviceCharge = Math.round(subtotal * 0.1);
    var total = subtotal + serviceCharge;

    ordersSheet.appendRow([orderId, dateStr, timeStr, receiptNo, table, waiter[0], waiter[1], subtotal, serviceCharge, total, payment, total, 'Admin', new Date()]);

    for (var j = 0; j < orderItems.length; j++) {
      var item = orderItems[j];
      itemsSheet.appendRow(['ITM_' + String(itemCounter).padStart(3,'0'), orderId, receiptNo, item.name, item.qty, item.price, item.price * item.qty, item.cat]);
      itemCounter++;
    }
  }
  Logger.log('✅ Orders seeded: 25 orders, ' + (itemCounter-1) + ' line items');
}