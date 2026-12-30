// DineFlow QR — Bulletproof Two-Way Google Sheets Backend (100% Free)
// WORKS BOTH inside Google Sheets (Extensions -> Apps Script) AND standalone (script.google.com)!
// DEPLOY: Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone
// TIP: You can optionally select "authorizeScript" and click Run once to grant Sheets + Email permissions.

var SPREADSHEET_ID = ''; // Optional: paste an existing Google Sheet ID here, or leave blank to auto-detect/auto-create

function authorizeScript() {
  var ss = getDbSpreadsheet();
  var quota = 0;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (e) {}
  return 'Authorized! Sheet: ' + ss.getName() + ' (' + ss.getId() + ') | Daily email quota left: ' + quota;
}

function resetScriptAuth() {
  var sp = PropertiesService.getScriptProperties();
  ['SETUP_COMPLETED','ADMIN_PIN_HASH','OWNER_SESSION_TOKEN','OWNER_SESSION_EXP','OTP_RESET_UNTIL'].forEach(function(k) {
    try { sp.deleteProperty(k); } catch (e) {}
  });
  return 'Script auth properties cleared. You can now Save & Sync from your dashboard.';
}

function extractSpreadsheetId(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9-_]+)/);
  if (m && m[1]) return m[1];
  return s;
}

function safeEffectiveEmail() {
  try {
    return String(Session.getEffectiveUser().getEmail() || '').trim();
  } catch (e) {
    return '';
  }
}

function getDbSpreadsheet() {
  var cfgId = extractSpreadsheetId(SPREADSHEET_ID);
  if (cfgId) {
    try { return SpreadsheetApp.openById(cfgId); } catch (e) {}
  }
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  var props = PropertiesService.getScriptProperties();
  var savedId = extractSpreadsheetId(props.getProperty('DINEFLOW_SHEET_ID'));
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (e) {}
  }
  var created = SpreadsheetApp.create('DineFlow QR Database');
  props.setProperty('DINEFLOW_SHEET_ID', created.getId());
  return created;
}

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  var cb = p.callback ? String(p.callback).replace(/[^a-zA-Z0-9_$.]/g, '') : '';
  try {
    var ss = getDbSpreadsheet();
    var mode = String(p.mode || 'full');
    var tableFilter = p.table ? Number(p.table) : 0;

    // Optional GET write fallback (for strict mobile browsers)
    if (p.writeAction && p.writePayload) {
      var lock = LockService.getScriptLock();
      var gotLock = lock.tryLock(10000);
      var mailResGet = null;
      try {
        var wp = JSON.parse(p.writePayload);
        if (p.writeAction === 'alert') upsertAlert(ss, wp);
        if (p.writeAction === 'expense') appendExpense(ss, wp);
        if (p.writeAction === 'offers' && Array.isArray(wp)) {
          replaceSheet(ss, 'Offers',
            ['Offer ID','Title','Badge','Highlight','Start Date','End Date','Details','Active','Discount Type','Discount Value','Min Bill'],
            wp.map(offerToRow));
        }
        if (p.writeAction === 'order') {
          var gOrd = wp.order || wp;
          upsertOrder(ss, gOrd);
          if (wp.customer) upsertCustomerRow(ss, wp.customer);
          mailResGet = sendNewOrderEmail(ss, gOrd, wp.emailTo || '');
        }
        SpreadsheetApp.flush();
      } finally {
        if (gotLock) { try { lock.releaseLock(); } catch (le) {} }
      }
      return jsonOut({ ok: true, written: true, emailSent: Boolean(mailResGet && mailResGet.sent), sheetName: ss.getName(), sheetUrl: ss.getUrl() }, cb);
    }

    if (mode === 'test_email') {
      var priv = readOwnerPrivate(ss);
      var toAddr = String(p.to || priv.ownerEmail || safeEffectiveEmail() || '').trim();
      if (!toAddr) return jsonOut({ ok: false, error: 'No Owner Email configured yet. Save your Owner Email in Settings first.' }, cb);
      var rName = String(p.restaurant || priv.restaurantName || 'DineFlow QR');
      MailApp.sendEmail({
        to: toAddr,
        subject: rName + ' — Test Order Email Connected',
        body: 'Success! Your DineFlow QR restaurant system is connected and will automatically email you whenever a new order is placed.'
      });
      return jsonOut({ ok: true, sentTo: toAddr }, cb);
    }

    if (mode === 'send_otp') {
      var resOtp = handleSendOtp(ss, p.to || '', p.restaurant || '');
      return jsonOut(resOtp, cb);
    }

    if (mode === 'verify_otp') {
      var resVer = handleVerifyOtp(p.otp || '');
      return jsonOut(resVer, cb);
    }

    if (mode === 'ping') {
      return jsonOut({ ok: true, pong: true, sheetName: ss.getName(), sheetUrl: ss.getUrl(), menuCount: readMenu(ss).length, orderCount: readOrders(ss).length, offerCount: readOffers(ss).length, serverTime: new Date().toISOString() }, cb);
    }

    if (mode === 'bootstrap') {
      var pubB = readPublicSettings(ss);
      var privB = readOwnerPrivate(ss);
      var isConf = String(privB.setupCompleted || '').toLowerCase() === 'true' || Boolean(String(pubB.restaurantName || '').trim());
      return jsonOut({
        ok: true,
        mode: 'bootstrap',
        configured: isConf,
        restaurantName: String(pubB.restaurantName || privB.restaurantName || ''),
        restaurantLogo: String(pubB.restaurantLogo || ''),
        hasPassword: Boolean(String(privB.adminPinHash || '').trim()),
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        serverTime: new Date().toISOString()
      }, cb);
    }

    if (mode === 'owner_login') {
      var loginRes = verifyOwnerAuth(ss, p.pinHash || '', p.ownerToken || '', true);
      if (!loginRes.ok) return jsonOut(loginRes, cb);
      var privL = readOwnerPrivate(ss);
      return jsonOut({
        ok: true,
        mode: 'owner_login',
        authenticated: true,
        ownerToken: loginRes.ownerToken,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        serverTime: new Date().toISOString(),
        settings: readPublicSettings(ss),
        ownerProfile: {
          ownerName: String(privL.ownerName || ''),
          ownerEmail: String(privL.ownerEmail || ''),
          autoEmailOrders: String(privL.autoEmailOrders || 'true') !== 'false'
        },
        orders: readOrders(ss),
        customers: readCustomers(ss),
        expenses: readExpenses(ss),
        menu: readMenu(ss),
        offers: readOffers(ss),
        alerts: readAlerts(ss)
      }, cb);
    }

    if (mode === 'customer') {
      var allOrders = readOrders(ss);
      var myOrders = tableFilter > 0 ? allOrders.filter(function(o){ return Number(o.table) === tableFilter; }) : [];
      var allAlerts = readAlerts(ss);
      var myAlerts = tableFilter > 0 ? allAlerts.filter(function(a){ return Number(a.table) === tableFilter && (a.type === 'mod_approved' || a.type === 'mod_rejected' || a.type === 'payment_confirmed'); }) : [];
      return jsonOut({
        ok: true,
        mode: 'customer',
        serverTime: new Date().toISOString(),
        settings: readPublicSettings(ss),
        menu: readMenu(ss),
        offers: readOffers(ss),
        orders: myOrders,
        alerts: myAlerts
      }, cb);
    }

    var fullAuth = verifyOwnerAuth(ss, p.pinHash || '', p.ownerToken || '', false);
    if (!fullAuth.ok) return jsonOut({ ok: false, authRequired: true, error: fullAuth.error || 'Owner authentication required.' }, cb);
    var privF = readOwnerPrivate(ss);
    return jsonOut({
      ok: true,
      mode: 'full',
      sheetName: ss.getName(),
      sheetUrl: ss.getUrl(),
      serverTime: new Date().toISOString(),
      settings: readPublicSettings(ss),
      ownerProfile: {
        ownerName: String(privF.ownerName || ''),
        ownerEmail: String(privF.ownerEmail || ''),
        autoEmailOrders: String(privF.autoEmailOrders || 'true') !== 'false'
      },
      orders: readOrders(ss),
      customers: readCustomers(ss),
      expenses: readExpenses(ss),
      menu: readMenu(ss),
      offers: readOffers(ss),
      alerts: readAlerts(ss)
    }, cb);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) }, cb);
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var gotLock = false;
  try {
    gotLock = lock.tryLock(10000);
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : ((e && e.parameter && e.parameter.payload) ? e.parameter.payload : '{}');
    var data = {};
    try { data = JSON.parse(raw || '{}'); } catch (parseErr) { return jsonOut({ ok: false, error: 'Invalid JSON body: ' + String(parseErr) }); }
    var ss = getDbSpreadsheet();
    var action = String(data.action || 'sync_all');

    if (action === 'email_notify' && data.to && data.subject) {
      MailApp.sendEmail({ to: String(data.to).trim(), subject: String(data.subject), body: String(data.body || '') });
      return jsonOut({ ok: true, emailSent: true, sentTo: String(data.to).trim() });
    } else if (action === 'send_otp') {
      return jsonOut(handleSendOtp(ss, data.to || '', data.restaurant || ''));
    } else if (action === 'verify_otp') {
      return jsonOut(handleVerifyOtp(data.otp || ''));
    } else if (action === 'test_email') {
      var privT = readOwnerPrivate(ss);
      var toT = String(data.to || privT.ownerEmail || safeEffectiveEmail() || '').trim();
      if (!toT) return jsonOut({ ok: false, error: 'No Owner Email configured yet.' });
      var rNameT = String(data.restaurant || privT.restaurantName || 'DineFlow QR');
      MailApp.sendEmail({
        to: toT,
        subject: rNameT + ' — Test Order Email Connected',
        body: 'Success! Your DineFlow QR restaurant system is connected and will automatically email you whenever a new order is placed.'
      });
      return jsonOut({ ok: true, sentTo: toT });
    } else if (action === 'order' && data.payload) {
      var o = data.payload.order || data.payload;
      var cust = data.payload.customer || data.customer;
      upsertOrder(ss, o);
      if (cust) upsertCustomerRow(ss, cust);
      SpreadsheetApp.flush();
      var mailRes = data.skipServerEmail ? { sent: true, reason: 'client_notified' } : sendNewOrderEmail(ss, o, data.emailTo || '');
      return jsonOut({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        ordersSaved: readOrders(ss).length,
        emailSent: Boolean(mailRes && mailRes.sent),
        emailTo: (mailRes && mailRes.to) || '',
        emailReason: (mailRes && (mailRes.error || mailRes.reason)) || '',
        syncedAt: new Date().toISOString()
      });
    } else if (action === 'alert' && data.payload) {
      upsertAlert(ss, data.payload);
    } else if (action === 'expense' && data.payload) {
      appendExpense(ss, data.payload);
    } else if (action === 'offers' && Array.isArray(data.payload)) {
      replaceSheet(ss, 'Offers',
        ['Offer ID','Title','Badge','Highlight','Start Date','End Date','Details','Active','Discount Type','Discount Value','Min Bill'],
        data.payload.map(offerToRow));
    } else if (action === 'owner_login') {
      var postLogin = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', true);
      if (!postLogin.ok) return jsonOut(postLogin);
      var privPL = readOwnerPrivate(ss);
      return jsonOut({
        ok: true,
        authenticated: true,
        ownerToken: postLogin.ownerToken,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        settings: readPublicSettings(ss),
        ownerProfile: {
          ownerName: String(privPL.ownerName || ''),
          ownerEmail: String(privPL.ownerEmail || ''),
          autoEmailOrders: String(privPL.autoEmailOrders || 'true') !== 'false'
        },
        orders: readOrders(ss),
        customers: readCustomers(ss),
        expenses: readExpenses(ss),
        menu: readMenu(ss),
        offers: readOffers(ss),
        alerts: readAlerts(ss)
      });
    } else if (action === 'factory_reset') {
      var rstAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
      if (!rstAuth.ok) return jsonOut({ ok: false, authRequired: true, error: rstAuth.error || 'Owner authorization required for reset.' });
      var spR = PropertiesService.getScriptProperties();
      ['SETUP_COMPLETED','ADMIN_PIN_HASH','OWNER_SESSION_TOKEN','OWNER_SESSION_EXP','OWNER_EMAIL','OWNER_NAME','RESTAURANT_NAME'].forEach(function(k){ try { spR.deleteProperty(k); } catch(e){} });
      ['Settings','Owner_Private','Orders','Customers','Expenses','Menu','Offers','Alerts','Daily_Summary'].forEach(function(sn){
        try { var shR = ss.getSheetByName(sn); if (shR) shR.clearContents(); } catch (e) {}
      });
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, reset: true });
    } else if (action === 'sync_all' && data.payload) {
      var syncAuth = { ok: true, ownerToken: '' };
      var isInitialSetup = Boolean(data.isInitialSetup) && String(readOwnerPrivate(ss).setupCompleted || '').toLowerCase() !== 'true';
      if (!isInitialSetup) {
        syncAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
        if (!syncAuth.ok) return jsonOut({ ok: false, authRequired: true, error: syncAuth.error || 'Owner authentication required.' });
      }
      var sheetErrors = [];
      var safeSync = function(label, fn) { runSafeSheetSync(sheetErrors, label, fn); };
      if (data.payload.ownerPrivateConfig) {
        safeSync('Owner_Private', function() {
          var oc = data.payload.ownerPrivateConfig;
          var sp = PropertiesService.getScriptProperties();
          var cleanSheetId = extractSpreadsheetId(oc.sheetId);
          if (cleanSheetId) sp.setProperty('DINEFLOW_SHEET_ID', cleanSheetId);
          if (oc.ownerEmail !== undefined) sp.setProperty('OWNER_EMAIL', String(oc.ownerEmail || '').trim());
          if (oc.ownerName !== undefined) sp.setProperty('OWNER_NAME', String(oc.ownerName || '').trim());
          if (oc.autoEmailOrders !== undefined) sp.setProperty('AUTO_EMAIL_ORDERS', oc.autoEmailOrders ? 'true' : 'false');
          if (oc.restaurantName) sp.setProperty('RESTAURANT_NAME', String(oc.restaurantName));
          if (oc.adminPinHash && String(oc.adminPinHash).trim()) sp.setProperty('ADMIN_PIN_HASH', String(oc.adminPinHash).trim());
          if (oc.setupCompleted) sp.setProperty('SETUP_COMPLETED', 'true');
          var existingPriv = readOwnerPrivate(ss);
          var finalPinHash = String(oc.adminPinHash || existingPriv.adminPinHash || '').trim();
          var finalSetup = (oc.setupCompleted || String(existingPriv.setupCompleted || '').toLowerCase() === 'true') ? 'true' : 'false';
          replaceSheet(ss, 'Owner_Private', ['Key','Value'], [
            ['ownerEmail', String(oc.ownerEmail || '').trim()],
            ['ownerName', String(oc.ownerName || '').trim()],
            ['autoEmailOrders', oc.autoEmailOrders === false ? 'false' : 'true'],
            ['restaurantName', String(oc.restaurantName || '')],
            ['adminPinHash', finalPinHash],
            ['setupCompleted', finalSetup]
          ]);
        });
      }
      if (Array.isArray(data.payload.offers)) {
        safeSync('Offers', function() {
          replaceSheet(ss, 'Offers',
            ['Offer ID','Title','Badge','Highlight','Start Date','End Date','Details','Active','Discount Type','Discount Value','Min Bill'],
            data.payload.offers.map(offerToRow));
        });
      }
      if (Array.isArray(data.payload.orders)) {
        safeSync('Orders', function() {
          replaceSheet(ss, 'Orders',
            ['Order ID','Date','Table','Customer','WhatsApp','Items JSON','Items Summary','Note','Subtotal','Tax','Total','Order Status','Payment Status','Payment Mode','CreatedAt','Discount','Offer Applied'],
            data.payload.orders.map(orderToRow));
        });
      }
      if (Array.isArray(data.payload.customers)) {
        safeSync('Customers', function() {
          replaceSheet(ss, 'Customers',
            ['Customer ID','Name','WhatsApp','Active Lead','Visits','Total Spent','Last Table','Last Visit','Rating','Feedback'],
            data.payload.customers.map(customerToRow));
        });
      }
      if (Array.isArray(data.payload.expenses)) {
        safeSync('Expenses', function() {
          replaceSheet(ss, 'Expenses',
            ['Expense ID','Frequency','Date','Category','Description','Amount','Payment Mode'],
            data.payload.expenses.map(function(ex) {
              return [ex.id, ex.frequency || 'Daily', ex.date, ex.category, ex.desc || '', ex.amount, ex.mode];
            }));
        });
      }
      if (Array.isArray(data.payload.menu)) {
        safeSync('Menu', function() {
          replaceSheet(ss, 'Menu',
            ['Item ID','Name','Category','Subcategory','Price','Dietary','Available','ImageKey','Description','CustomImage'],
            data.payload.menu.map(function(m) {
              var cImg = String(m.customImage || '');
              if (cImg.length > 45000) cImg = '';
              return [m.id, m.name, m.category, m.subcategory || '', m.price, m.veg ? 'Veg' : 'Non-Veg', m.available ? 'In Stock' : 'Sold Out', m.imageKey || 'starter', m.desc || '', cImg];
            }));
        });
      }
      if (Array.isArray(data.payload.alerts)) {
        safeSync('Alerts', function() {
          replaceSheet(ss, 'Alerts',
            ['Alert ID','Type','Table','Customer','Detail','Method','Resolved','CreatedAt','OrderId','ProposedJSON'],
            data.payload.alerts.map(alertToRow));
        });
      }
      if (Array.isArray(data.payload.dailyArchive)) {
        safeSync('Daily_Summary', function() {
          replaceSheet(ss, 'Daily_Summary',
            ['Date','Total Orders','Gross Sales','Expenses','Net Profit'],
            data.payload.dailyArchive.map(function(d) {
              return [d.date, d.orderCount, d.sales, d.expenses, d.profit];
            }));
        });
      }
      if (data.payload.publicSettings) {
        safeSync('Settings', function() {
          var ps = data.payload.publicSettings;
          var logoStr = String(ps.restaurantLogo || '');
          if (logoStr.length > 45000) logoStr = '';
          var payQrStr = String(ps.paymentQrImage || '');
          if (payQrStr.length > 45000) payQrStr = '';
          replaceSheet(ss, 'Settings', ['Key','Value'], [
            ['restaurantName', ps.restaurantName || ''],
            ['restaurantLogo', logoStr],
            ['paymentQrImage', payQrStr],
            ['countryCode', ps.countryCode || 'IN'],
            ['currency', ps.currency || '₹'],
            ['dialCode', ps.dialCode || '+91'],
            ['taxRate', ps.taxRate || 0],
            ['taxEnabled', ps.taxEnabled === false ? 'false' : 'true'],
            ['customTaxes', JSON.stringify(Array.isArray(ps.customTaxes) ? ps.customTaxes : [])],
            ['upiId', ps.upiId || ''],
            ['paymentLink', ps.paymentLink || ''],
            ['googleMapsReviewUrl', ps.googleMapsReviewUrl || ''],
            ['instagramUrl', ps.instagramUrl || ''],
            ['theme', 'teal'],
            ['tableCount', ps.tableCount || 8]
          ]);
        });
      }
      SpreadsheetApp.flush();
      if (!syncAuth.ownerToken) {
        var issuedTok = verifyOwnerAuth(ss, (data.payload.ownerPrivateConfig && data.payload.ownerPrivateConfig.adminPinHash) || data.pinHash || '', data.ownerToken || '', true);
        if (issuedTok && issuedTok.ownerToken) syncAuth.ownerToken = issuedTok.ownerToken;
      }
      return jsonOut({ ok: true, ownerToken: syncAuth.ownerToken || '', sheetName: ss.getName(), sheetUrl: ss.getUrl(), ordersSaved: readOrders(ss).length, menuSaved: readMenu(ss).length, offersSaved: readOffers(ss).length, sheetErrors: sheetErrors, syncedAt: new Date().toISOString() });
    }
    SpreadsheetApp.flush();
    return jsonOut({ ok: true, sheetName: ss.getName(), sheetUrl: ss.getUrl(), ordersSaved: readOrders(ss).length, menuSaved: readMenu(ss).length, offersSaved: readOffers(ss).length, syncedAt: new Date().toISOString() });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (gotLock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

function runSafeSheetSync(sheetErrors, label, fn) {
  try {
    fn();
  } catch (se) {
    sheetErrors.push(label + ': ' + String(se && se.message ? se.message : se));
  }
}

function handleSendOtp(ss, explicitTo, explicitRest) {
  var privOtp = readOwnerPrivate(ss);
  var otpTo = String(explicitTo || privOtp.ownerEmail || safeEffectiveEmail() || '').trim();
  if (!otpTo) return { ok: false, error: 'No Owner Email saved yet. Enter your Owner Email first.' };
  var otpCode = String(Math.floor(100000 + Math.random() * 900000));
  var spOtp = PropertiesService.getScriptProperties();
  spOtp.setProperty('RESET_OTP_CODE', otpCode);
  spOtp.setProperty('RESET_OTP_EXP', String(Date.now() + 10 * 60 * 1000));
  var rNameOtp = String(explicitRest || privOtp.restaurantName || 'DineFlow QR');
  MailApp.sendEmail({
    to: otpTo,
    subject: '[' + rNameOtp + '] Password Reset OTP: ' + otpCode,
    body: 'Your 6-digit password reset OTP for ' + rNameOtp + ' is:\n\n' + otpCode + '\n\nThis code is valid for 10 minutes. If you did not request this, ignore this email.'
  });
  return { ok: true, sentTo: otpTo };
}

function handleVerifyOtp(entered) {
  var spVer = PropertiesService.getScriptProperties();
  var savedOtp = String(spVer.getProperty('RESET_OTP_CODE') || '');
  var expTs = Number(spVer.getProperty('RESET_OTP_EXP') || 0);
  var enteredOtp = String(entered || '').trim();
  if (!savedOtp || Date.now() > expTs || enteredOtp !== savedOtp) {
    return { ok: false, error: 'Invalid or expired OTP. Please request a new OTP.' };
  }
  spVer.deleteProperty('RESET_OTP_CODE');
  spVer.deleteProperty('RESET_OTP_EXP');
  spVer.setProperty('OTP_RESET_UNTIL', String(Date.now() + 15 * 60 * 1000));
  return { ok: true, verified: true };
}

function verifyOwnerAuth(ss, pinHash, token, issueNewToken) {
  var priv = readOwnerPrivate(ss);
  var storedHash = String(priv.adminPinHash || '').trim();
  var sp = PropertiesService.getScriptProperties();
  var savedTok = String(sp.getProperty('OWNER_SESSION_TOKEN') || '').trim();
  var savedExp = Number(sp.getProperty('OWNER_SESSION_EXP') || 0);
  var otpResetUntil = Number(sp.getProperty('OTP_RESET_UNTIL') || 0);
  var now = Date.now();
  var valid = false;
  if (!storedHash) {
    valid = true;
  } else if (otpResetUntil > now) {
    valid = true;
  } else if (token && savedTok && String(token).trim() === savedTok && now < savedExp) {
    valid = true;
  } else if (pinHash && String(pinHash).trim() === storedHash) {
    valid = true;
  }
  if (!valid) {
    return { ok: false, authFailed: true, error: 'Incorrect owner password. Please try again.' };
  }
  var outTok = savedTok && now < savedExp ? savedTok : '';
  if (issueNewToken || !outTok) {
    outTok = 'df_tok_' + now + '_' + Math.floor(100000 + Math.random() * 900000) + '_' + Math.floor(100000 + Math.random() * 900000);
    sp.setProperty('OWNER_SESSION_TOKEN', outTok);
    sp.setProperty('OWNER_SESSION_EXP', String(now + 30 * 24 * 60 * 60 * 1000));
  }
  return { ok: true, ownerToken: outTok };
}

function readOwnerPrivate(ss) {
  var obj = {};
  var sheetRows = [];
  var settingsRows = [];
  try { sheetRows = getRows(ss, 'Owner_Private'); } catch (e) {}
  try { settingsRows = getRows(ss, 'Settings'); } catch (e) {}
  var sheetHasData = sheetRows.length > 0 || settingsRows.length > 0;
  if (sheetHasData) {
    try {
      var props = PropertiesService.getScriptProperties();
      if (props.getProperty('OWNER_EMAIL')) obj.ownerEmail = props.getProperty('OWNER_EMAIL');
      if (props.getProperty('OWNER_NAME')) obj.ownerName = props.getProperty('OWNER_NAME');
      if (props.getProperty('AUTO_EMAIL_ORDERS')) obj.autoEmailOrders = props.getProperty('AUTO_EMAIL_ORDERS');
      if (props.getProperty('RESTAURANT_NAME')) obj.restaurantName = props.getProperty('RESTAURANT_NAME');
      if (props.getProperty('ADMIN_PIN_HASH')) obj.adminPinHash = props.getProperty('ADMIN_PIN_HASH');
      if (props.getProperty('SETUP_COMPLETED')) obj.setupCompleted = props.getProperty('SETUP_COMPLETED');
    } catch (e) {}
  }
  sheetRows.forEach(function(r) {
    if (r[0] && r[1] !== '' && r[1] !== null && r[1] !== undefined) obj[String(r[0])] = String(r[1]);
  });
  return obj;
}

function readOffers(ss) {
  return getRows(ss, 'Offers').map(function(r) {
    var act = String(r[7] || '').trim().toLowerCase();
    return {
      id: String(r[0] || '').trim(), title: String(r[1] || '').trim(), badge: String(r[2] || 'Special Offer').trim(),
      highlight: String(r[3] || '').trim(), startDate: fmtDateVal(r[4]), endDate: fmtDateVal(r[5]),
      details: String(r[6] || ''), active: ['no','false','0'].indexOf(act) === -1,
      discountType: String(r[8] || 'none').trim() || 'none',
      discountValue: Number(r[9]) || 0,
      minBill: Number(r[10]) || 0
    };
  }).filter(function(item) { return item.id && item.title; });
}

function sendNewOrderEmail(ss, o, explicitEmail) {
  try {
    var priv = readOwnerPrivate(ss);
    if (String(priv.autoEmailOrders) === 'false') return { sent: false, reason: 'disabled' };
    var to = String(explicitEmail || priv.ownerEmail || safeEffectiveEmail() || '').trim();
    if (!to) return { sent: false, reason: 'no_email' };
    var ps = readPublicSettings(ss);
    var rName = String(ps.restaurantName || priv.restaurantName || 'DineFlow QR');
    var cur = String(ps.currency || '₹');
    var lines = (o.items || []).map(function(i) {
      return '  • ' + i.qty + ' x ' + i.name + ' (' + cur + (Number(i.price || 0) * Number(i.qty || 1)) + ')';
    }).join('\n');
    var body = rName + ' — New Order Received\n'
      + '--------------------------------\n'
      + 'Order ID: ' + (o.id || '') + '\n'
      + 'Table: Table ' + (o.table || 1) + '\n'
      + 'Customer: ' + (o.customerName || 'Guest') + '\n'
      + 'WhatsApp: ' + (o.customerPhone || 'Not provided') + '\n'
      + (o.note ? 'Kitchen Note: ' + o.note + '\n' : '')
      + '\nItems:\n' + (lines || '  (No items)') + '\n'
      + '--------------------------------\n'
      + 'Subtotal: ' + cur + (o.subtotal || 0) + '\n'
      + (Number(o.discount || 0) > 0 ? 'Offer Discount (' + (o.offerTitle || 'Offer') + '): -' + cur + Number(o.discount) + '\n' : '')
      + 'Tax: ' + cur + (o.tax || 0) + '\n'
      + 'TOTAL: ' + cur + (o.total || 0) + '\n';
    MailApp.sendEmail({
      to: to,
      subject: '[' + rName + '] New Order ' + (o.id || '') + ' — Table ' + (o.table || 1) + ' (' + cur + (o.total || 0) + ')',
      body: body
    });
    return { sent: true, to: to };
  } catch (mailErr) {
    return { sent: false, error: String(mailErr && mailErr.message ? mailErr.message : mailErr) };
  }
}

function jsonOut(obj, cb) {
  var body = JSON.stringify(obj);
  if (cb) {
    return ContentService.createTextOutput(cb + '(' + body + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function fmtDateVal(v) {
  if (!v) return '';
  if (typeof v === 'string') {
    var cleaned = v.replace(/^'+/, '').trim();
    if (/^\d{4}-\d{2}-\d{2}/.test(cleaned)) return cleaned.slice(0, 10);
    return cleaned.slice(0, 10);
  }
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    var tz = 'UTC';
    try { tz = Session.getScriptTimeZone() || 'UTC'; } catch (e) {}
    return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  return String(v).replace(/^'+/, '').slice(0, 10);
}

function safeCellVal(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') {
    if (v.length > 48000) v = v.slice(0, 48000);
    // Prevent Google Sheets from treating phone numbers like "+91 9876543210" as formulas (#ERROR!)
    if (/^[+=@-]/.test(v) && !/^https?:\/\//i.test(v)) {
      return "'" + v;
    }
  }
  return v;
}

function cleanPhoneRead(v) {
  var s = String(v === null || v === undefined ? '' : v).replace(/^'+/, '').trim();
  if (/^#(ERROR|NAME|VALUE|REF|N\/A|DIV\/0)/i.test(s)) return '';
  return s;
}

function offerToRow(item) {
  var sd = String(item.startDate || '').replace(/^'+/, '').trim();
  var ed = String(item.endDate || '').replace(/^'+/, '').trim();
  return [String(item.id || ''), String(item.title || ''), String(item.badge || 'Special Offer'), String(item.highlight || ''),
    sd ? ("'" + sd) : '', ed ? ("'" + ed) : '', String(item.details || ''), item.active === false ? 'No' : 'Yes',
    String(item.discountType || 'none'), Number(item.discountValue) || 0, Number(item.minBill) || 0];
}

function orderToRow(o) {
  var od = String(o.date || '').replace(/^'+/, '').trim();
  return [String(o.id), od ? ("'" + od) : '', Number(o.table) || 1, String(o.customerName || ''), safeCellVal(String(o.customerPhone || '')),
    JSON.stringify(o.items || []), (o.items || []).map(function(i){ return i.qty + 'x ' + i.name; }).join(', '),
    String(o.note || ''), Number(o.subtotal) || 0, Number(o.tax) || 0, Number(o.total) || 0,
    String(o.status || 'New'), String(o.paymentStatus || 'Unpaid'), String(o.paymentMethod || 'Pending'), Number(o.createdAt) || Date.now(),
    Number(o.discount) || 0, String(o.offerTitle || '')];
}

function customerToRow(c) {
  return [String(c.id), String(c.name || ''), safeCellVal(String(c.phone || '')), c.whatsappOptIn ? 'Yes' : 'No',
    Number(c.visits) || 1, Number(c.totalSpent) || 0, Number(c.lastTable) || 1, String(c.lastVisit || ''), c.rating || '', String(c.feedback || '')];
}

function alertToRow(a) {
  return [String(a.id), String(a.type || 'waiter'), Number(a.table) || 1, String(a.customerName || ''),
    String(a.detail || ''), String(a.method || ''), a.resolved ? 'Yes' : 'No', Number(a.createdAt) || Date.now(),
    String(a.orderId || ''), a.proposedItems ? JSON.stringify(a.proposedItems) : ''];
}

function replaceSheet(ss, name, headers, rows) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  sh.clearContents();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  if (rows && rows.length > 0) {
    var cleanRows = rows.map(function(r) {
      var out = [];
      for (var c = 0; c < headers.length; c++) out.push(safeCellVal(r[c]));
      return out;
    });
    sh.getRange(2, 1, cleanRows.length, headers.length).setValues(cleanRows);
  }
}

function upsertOrder(ss, o) {
  var headers = ['Order ID','Date','Table','Customer','WhatsApp','Items JSON','Items Summary','Note','Subtotal','Tax','Total','Order Status','Payment Status','Payment Mode','CreatedAt','Discount','Offer Applied'];
  var sh = ss.getSheetByName('Orders') || ss.insertSheet('Orders');
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  }
  var rows = getRows(ss, 'Orders');
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(o.id)) {
      sh.getRange(i + 2, 1, 1, headers.length).setValues([orderToRow(o)]);
      return;
    }
  }
  sh.appendRow(orderToRow(o));
}

function upsertCustomerRow(ss, c) {
  var headers = ['Customer ID','Name','WhatsApp','Active Lead','Visits','Total Spent','Last Table','Last Visit','Rating','Feedback'];
  var sh = ss.getSheetByName('Customers') || ss.insertSheet('Customers');
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  var phoneKey = String(c.phone || '').replace(/\D/g, '');
  var rows = getRows(ss, 'Customers');
  for (var i = 0; i < rows.length; i++) {
    if (phoneKey.length >= 7 && String(rows[i][2]).replace(/\D/g, '') === phoneKey) {
      var updated = {
        id: String(rows[i][0]), name: c.name || String(rows[i][1]), phone: c.phone,
        whatsappOptIn: c.whatsappOptIn, visits: (Number(rows[i][4]) || 0) + 1,
        totalSpent: Number(rows[i][5]) || 0, lastTable: c.lastTable, lastVisit: c.lastVisit,
        rating: c.rating || rows[i][8] || '', feedback: c.feedback || rows[i][9] || ''
      };
      sh.getRange(i + 2, 1, 1, headers.length).setValues([customerToRow(updated)]);
      return;
    }
  }
  sh.appendRow(customerToRow(c));
}

function upsertAlert(ss, a) {
  var headers = ['Alert ID','Type','Table','Customer','Detail','Method','Resolved','CreatedAt','OrderId','ProposedJSON'];
  var sh = ss.getSheetByName('Alerts') || ss.insertSheet('Alerts');
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  var rows = getRows(ss, 'Alerts');
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(a.id)) {
      sh.getRange(i + 2, 1, 1, headers.length).setValues([alertToRow(a)]);
      return;
    }
  }
  sh.appendRow(alertToRow(a));
}

function appendExpense(ss, ex) {
  var sh = ss.getSheetByName('Expenses') || ss.insertSheet('Expenses');
  if (sh.getLastRow() === 0) sh.appendRow(['Expense ID','Frequency','Date','Category','Description','Amount','Payment Mode']);
  sh.appendRow([ex.id, ex.frequency || 'Daily', ex.date, ex.category, ex.desc || '', ex.amount, ex.mode]);
}

function getRows(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 1) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function readOrders(ss) {
  return getRows(ss, 'Orders').map(function(r) {
    var it = []; try { it = JSON.parse(r[5] || '[]'); } catch (e) {}
    return {
      id: String(r[0]), date: fmtDateVal(r[1]), table: Number(r[2]) || 1,
      customerName: String(r[3] || ''), customerPhone: cleanPhoneRead(r[4]),
      items: it, note: String(r[7] || ''), subtotal: Number(r[8]) || 0, tax: Number(r[9]) || 0,
      total: Number(r[10]) || 0, status: String(r[11] || 'New'),
      paymentStatus: String(r[12] || 'Unpaid'), paymentMethod: String(r[13] || 'Pending'),
      createdAt: Number(r[14]) || Date.now(),
      discount: Number(r[15]) || 0, offerTitle: String(r[16] || '')
    };
  });
}

function readCustomers(ss) {
  return getRows(ss, 'Customers').map(function(r) {
    return {
      id: String(r[0]), name: String(r[1] || ''), phone: cleanPhoneRead(r[2]),
      whatsappOptIn: String(r[3]) === 'Yes', visits: Number(r[4]) || 1, totalSpent: Number(r[5]) || 0,
      lastTable: Number(r[6]) || 1, lastVisit: fmtDateVal(r[7]),
      rating: r[8] ? Number(r[8]) : null, feedback: String(r[9] || '')
    };
  });
}

function readExpenses(ss) {
  return getRows(ss, 'Expenses').map(function(r) {
    return {
      id: String(r[0]), frequency: String(r[1] || 'Daily'), date: fmtDateVal(r[2]),
      category: String(r[3] || ''), desc: String(r[4] || ''), amount: Number(r[5]) || 0, mode: String(r[6] || 'Cash')
    };
  });
}

function readMenu(ss) {
  return getRows(ss, 'Menu').map(function(r) {
    var diet = String(r[5] || '').trim().toLowerCase();
    var isNonVeg = ['non-veg','nonveg','false','0','no'].indexOf(diet) !== -1;
    var cImg = String(r[9] || '').trim();
    return {
      id: String(r[0]), name: String(r[1] || ''), category: String(r[2] || ''), subcategory: String(r[3] || ''),
      price: Number(r[4]) || 0, veg: !isNonVeg, available: String(r[6]) !== 'Sold Out',
      imageKey: String(r[7] || 'starter'), desc: String(r[8] || ''),
      customImage: cImg
    };
  });
}

function readAlerts(ss) {
  return getRows(ss, 'Alerts').map(function(r) {
    var prop = null; try { prop = r[9] ? JSON.parse(r[9]) : null; } catch (e) {}
    return {
      id: String(r[0]), type: String(r[1] || 'waiter'), table: Number(r[2]) || 1,
      customerName: String(r[3] || ''), detail: String(r[4] || ''), method: String(r[5] || ''),
      resolved: String(r[6]) === 'Yes', createdAt: Number(r[7]) || Date.now(),
      orderId: String(r[8] || ''), proposedItems: prop
    };
  });
}

function readPublicSettings(ss) {
  var obj = {};
  getRows(ss, 'Settings').forEach(function(r) {
    if (r[0]) {
      var k = String(r[0]);
      var v = r[1];
      if (k === 'dialCode' && typeof v === 'string') v = v.replace(/^'+/, '');
      obj[k] = v;
    }
  });
  return obj;
}