const SHEET_CONTRACTS = 'Contracts';
const SHEET_SETTINGS  = 'Settings';
const SHEET_ADVANCES  = 'Advances';
const SHEET_JOURNAL   = 'ActivityLog';
const SHEET_INCOMING  = 'IncomingTransfers';
const SHEET_PRODUCTS  = 'Products';
const SHEET_CASHSALES = 'CashSales';
const PHOTOS_FOLDER_NAME = 'photo user';
const ADMIN_EMAIL = 'mohamed.aly.abdellatif@gmail.com';

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'syncAll';
  if (action === 'sendOtp') {
    return jsonResponse(sendAdminRecoveryOtp());
  }
  if (action === 'incomingSms') {
    const sender = e.parameter.sender || e.parameter.from || '';
    const text = e.parameter.text || e.parameter.msg || e.parameter.body || '';
    return jsonResponse(recordIncomingSmsTransfer(sender, text));
  }
  return jsonResponse(getAllData());
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action || 'saveAll';

    if (action === 'uploadPhoto') {
      const url = savePhotoToDrive(body.base64, body.fileName);
      return jsonResponse({ status: 'success', url: url });
    }

    if (action === 'incomingSms') {
      const sender = body.sender || body.from || '';
      const text = body.text || body.msg || body.body || body.message || '';
      return jsonResponse(recordIncomingSmsTransfer(sender, text));
    }

    if (action === 'saveAll') {
      saveAllData(
        body.contracts || [],
        body.settings || {},
        body.advances || [],
        body.activityLog || [],
        body.incomingTransfers || null,
        body.products || null,
        body.cashSales || null
      );
      return jsonResponse({ status: 'success', message: 'Saved successfully' });
    }

    return jsonResponse({ status: 'error', message: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function parseArabicOrEnglishNumber(str) {
  if (!str) return '';
  const map = {'٠':'0','١':'1','٢':'2','٣':'3','٤':'4','٥':'5','٦':'6','٧':'7','٨':'8','٩':'9'};
  return String(str).replace(/[٠-٩]/g, d => map[d]);
}

function parseSmsTransferDetails(sender, rawText) {
  const text = parseArabicOrEnglishNumber(rawText || '');
  const senderClean = parseArabicOrEnglishNumber(sender || '');

  // Detect method: InstaPay vs Wallet (VF-Cash, Etisalat Cash, Orange Cash, WE Pay)
  let method = 'wallet';
  if (/instapay|انستاباي|إنستاباي|ipn|تحويل لحظي|حسابك|بنك/i.test(senderClean + ' ' + text)) {
    method = 'instapay';
  }

  // Extract amount (supports patterns like: تم استلام 850.00 جنيه / مبلغ 1,200 ج.م / EGP 500)
  let amount = 0;
  const amtPatterns = [
    /(?:استلام|إيداع|تحويل|مبلغ|بمبلغ|بقيمة|received|credited|egp|جنيه|ج\.م)\s*[:\-]?\s*([0-9,]+(?:\.[0-9]+)?)/i,
    /([0-9,]+(?:\.[0-9]+)?)\s*(?:جنيه|ج\.م|egp)/i
  ];
  for (let i = 0; i < amtPatterns.length; i++) {
    const m = text.match(amtPatterns[i]);
    if (m && m[1]) {
      const val = parseFloat(m[1].replace(/,/g, ''));
      if (val > 0) {
        amount = val;
        break;
      }
    }
  }

  // Extract sender phone number (Egyptian 01xxxxxxxxx or 201xxxxxxxxx)
  let payerPhone = '';
  const phoneMatch = text.match(/(?:من|رقم|from)\s*[:\-]?\s*(\+?2?01[0125][0-9]{8})/i) ||
                     text.match(/(\+?2?01[0125][0-9]{8})/);
  if (phoneMatch && phoneMatch[1]) {
    payerPhone = phoneMatch[1].replace(/^\+?2/, '');
  }

  // Extract reference / transaction number if present
  let refNum = '';
  const refMatch = text.match(/(?:مرجع|رقم العملية|رقم المرجع|ref|id)\s*[:\-#]?\s*([A-Za-z0-9]{4,20})/i);
  if (refMatch && refMatch[1]) {
    refNum = refMatch[1];
  }

  return {
    amount: amount,
    method: method,
    payerPhone: payerPhone,
    refNum: refNum,
    sender: senderClean,
    rawText: rawText || ''
  };
}

function recordIncomingSmsTransfer(sender, rawText) {
  const parsed = parseSmsTransferDetails(sender, rawText);
  if (!parsed.amount || parsed.amount <= 0) {
    return { status: 'ignored', message: 'No transfer amount detected in SMS' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const iSheet = getOrCreateSheet(ss, SHEET_INCOMING, ['ID', 'STATUS', 'JSON_DATA', 'CREATED_AT']);
  const now = new Date();
  const id = 'TRF_' + now.getTime() + '_' + Math.floor(Math.random() * 1000);

  const item = {
    id: id,
    status: 'pending',
    amount: parsed.amount,
    method: parsed.method,
    payerPhone: parsed.payerPhone,
    refNum: parsed.refNum,
    sender: parsed.sender,
    rawText: parsed.rawText,
    date: Utilities.formatDate(now, 'Africa/Cairo', 'yyyy-MM-dd'),
    time: Utilities.formatDate(now, 'Africa/Cairo', 'hh:mm a'),
    createdAt: now.toISOString(),
    matchedContractId: '',
    matchedClientName: ''
  };

  iSheet.appendRow([id, 'pending', JSON.stringify(item), now.toISOString()]);
  return { status: 'success', transfer: item };
}

function getAllData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cSheet = getOrCreateSheet(ss, SHEET_CONTRACTS, ['ID', 'JSON_DATA', 'UPDATED_AT']);
  const sSheet = getOrCreateSheet(ss, SHEET_SETTINGS, ['KEY', 'VALUE']);
  const aSheet = getOrCreateSheet(ss, SHEET_ADVANCES, ['ID', 'JSON_DATA']);
  const jSheet = getOrCreateSheet(ss, SHEET_JOURNAL, ['ID', 'DATE', 'TIME', 'ACTOR', 'TYPE', 'TITLE', 'DETAILS', 'AMOUNT', 'JSON_DATA']);
  const iSheet = getOrCreateSheet(ss, SHEET_INCOMING, ['ID', 'STATUS', 'JSON_DATA', 'CREATED_AT']);
  const pSheet = getOrCreateSheet(ss, SHEET_PRODUCTS, ['ID', 'SERIAL', 'NAME', 'STATUS', 'JSON_DATA']);
  const csSheet = getOrCreateSheet(ss, SHEET_CASHSALES, ['ID', 'DATE', 'CLIENT', 'TOTAL', 'PROFIT', 'JSON_DATA']);

  const contracts = [];
  const cRows = cSheet.getDataRange().getValues();
  for (let i = 1; i < cRows.length; i++) {
    if (cRows[i][1]) {
      try { contracts.push(JSON.parse(cRows[i][1])); } catch (e) {}
    }
  }

  const settings = {};
  const sRows = sSheet.getDataRange().getValues();
  for (let i = 1; i < sRows.length; i++) {
    if (sRows[i][0]) {
      try { settings[sRows[i][0]] = JSON.parse(sRows[i][1]); } catch (e) { settings[sRows[i][0]] = sRows[i][1]; }
    }
  }

  const advances = [];
  const aRows = aSheet.getDataRange().getValues();
  for (let i = 1; i < aRows.length; i++) {
    if (aRows[i][1]) {
      try { advances.push(JSON.parse(aRows[i][1])); } catch (e) {}
    }
  }

  const activityLog = [];
  const jRows = jSheet.getDataRange().getValues();
  for (let i = 1; i < jRows.length; i++) {
    if (jRows[i][8]) {
      try { activityLog.push(JSON.parse(jRows[i][8])); } catch (e) {}
    }
  }

  const incomingTransfers = [];
  const iRows = iSheet.getDataRange().getValues();
  for (let i = 1; i < iRows.length; i++) {
    if (iRows[i][2]) {
      try { incomingTransfers.push(JSON.parse(iRows[i][2])); } catch (e) {}
    }
  }

  const products = [];
  const pRows = pSheet.getDataRange().getValues();
  for (let i = 1; i < pRows.length; i++) {
    if (pRows[i][4]) {
      try { products.push(JSON.parse(pRows[i][4])); } catch (e) {}
    }
  }

  const cashSales = [];
  const csRows = csSheet.getDataRange().getValues();
  for (let i = 1; i < csRows.length; i++) {
    if (csRows[i][5]) {
      try { cashSales.push(JSON.parse(csRows[i][5])); } catch (e) {}
    }
  }

  if (settings.adminPin !== undefined) {
    let pStr = String(settings.adminPin).trim();
    if (!pStr || pStr === '0' || pStr === '00' || pStr === '000') pStr = '0000';
    settings.adminPin = pStr;
  }

  return {
    status: 'success',
    contracts: contracts,
    settings: settings,
    advances: advances,
    activityLog: activityLog,
    incomingTransfers: incomingTransfers,
    products: products,
    cashSales: cashSales
  };
}

function saveAllData(contracts, settings, advances, activityLog, incomingTransfers, products, cashSales) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cSheet = getOrCreateSheet(ss, SHEET_CONTRACTS, ['ID', 'JSON_DATA', 'UPDATED_AT']);
  const sSheet = getOrCreateSheet(ss, SHEET_SETTINGS, ['KEY', 'VALUE']);
  const aSheet = getOrCreateSheet(ss, SHEET_ADVANCES, ['ID', 'JSON_DATA']);
  const jSheet = getOrCreateSheet(ss, SHEET_JOURNAL, ['ID', 'DATE', 'TIME', 'ACTOR', 'TYPE', 'TITLE', 'DETAILS', 'AMOUNT', 'JSON_DATA']);
  const iSheet = getOrCreateSheet(ss, SHEET_INCOMING, ['ID', 'STATUS', 'JSON_DATA', 'CREATED_AT']);
  const pSheet = getOrCreateSheet(ss, SHEET_PRODUCTS, ['ID', 'SERIAL', 'NAME', 'STATUS', 'JSON_DATA']);
  const csSheet = getOrCreateSheet(ss, SHEET_CASHSALES, ['ID', 'DATE', 'CLIENT', 'TOTAL', 'PROFIT', 'JSON_DATA']);

  cSheet.clearContents();
  cSheet.appendRow(['ID', 'JSON_DATA', 'UPDATED_AT']);
  if (contracts.length > 0) {
    const cValues = contracts.map(c => {
      if (c.photos && typeof c.photos === 'object') {
        ['cFront', 'cBack', 'gFront', 'gBack'].forEach(slot => {
          const val = c.photos[slot];
          if (val && typeof val === 'string' && val.indexOf('data:image') === 0) {
            c.photos[slot] = savePhotoToDrive(val, (c.id || 'C') + '_' + slot + '.jpg');
          }
        });
      }
      return [c.id || '', JSON.stringify(c), new Date().toISOString()];
    });
    cSheet.getRange(2, 1, cValues.length, 3).setValues(cValues);
  }

  sSheet.clearContents();
  sSheet.appendRow(['KEY', 'VALUE']);
  const sKeys = Object.keys(settings);
  if (sKeys.length > 0) {
    const sValues = sKeys.map(k => [k, JSON.stringify(settings[k])]);
    sSheet.getRange(2, 1, sValues.length, 2).setValues(sValues);
  }

  aSheet.clearContents();
  aSheet.appendRow(['ID', 'JSON_DATA']);
  if (advances.length > 0) {
    const aValues = advances.map(a => [a.id || '', JSON.stringify(a)]);
    aSheet.getRange(2, 1, aValues.length, 2).setValues(aValues);
  }

  if (Array.isArray(activityLog) && activityLog.length > 0) {
    jSheet.clearContents();
    jSheet.appendRow(['ID', 'DATE', 'TIME', 'ACTOR', 'TYPE', 'TITLE', 'DETAILS', 'AMOUNT', 'JSON_DATA']);
    const jValues = activityLog.slice(0, 1500).map(item => [
      item.id || '',
      item.date || '',
      item.time || '',
      item.actorLabel || item.actor || '',
      item.type || '',
      item.title || '',
      item.details || '',
      Number(item.amount) || 0,
      JSON.stringify(item)
    ]);
    jSheet.getRange(2, 1, jValues.length, 9).setValues(jValues);
  }

  if (Array.isArray(incomingTransfers)) {
    iSheet.clearContents();
    iSheet.appendRow(['ID', 'STATUS', 'JSON_DATA', 'CREATED_AT']);
    if (incomingTransfers.length > 0) {
      const iValues = incomingTransfers.slice(0, 500).map(tr => [
        tr.id || '',
        tr.status || 'pending',
        JSON.stringify(tr),
        tr.createdAt || new Date().toISOString()
      ]);
      iSheet.getRange(2, 1, iValues.length, 4).setValues(iValues);
    }
  }

  if (Array.isArray(products)) {
    pSheet.clearContents();
    pSheet.appendRow(['ID', 'SERIAL', 'NAME', 'STATUS', 'JSON_DATA']);
    if (products.length > 0) {
      const pValues = products.map(p => [
        p.id || '',
        p.serial || '',
        p.name || '',
        p.status || 'available',
        JSON.stringify(p)
      ]);
      pSheet.getRange(2, 1, pValues.length, 5).setValues(pValues);
    }
  }

  if (Array.isArray(cashSales)) {
    csSheet.clearContents();
    csSheet.appendRow(['ID', 'DATE', 'CLIENT', 'TOTAL', 'PROFIT', 'JSON_DATA']);
    if (cashSales.length > 0) {
      const csValues = cashSales.map(cs => [
        cs.id || '',
        cs.date || '',
        cs.clientName || '',
        Number(cs.totalAmount) || 0,
        Number(cs.profit) || 0,
        JSON.stringify(cs)
      ]);
      csSheet.getRange(2, 1, csValues.length, 6).setValues(csValues);
    }
  }
}

function savePhotoToDrive(base64Data, fileName) {
  if (!base64Data) return '';
  if (base64Data.indexOf('http') === 0) return base64Data;

  const folders = DriveApp.getFoldersByName(PHOTOS_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTOS_FOLDER_NAME);

  const safeName = fileName || ('id_' + Date.now() + '.jpg');
  const existing = folder.getFilesByName(safeName);
  if (existing.hasNext()) {
    const f = existing.next();
    return 'https://drive.google.com/uc?export=view&id=' + f.getId();
  }

  const parts = base64Data.split(',');
  const mimeMatch = parts[0].match(/:(.*?);/);
  const mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const bytes = Utilities.base64Decode(parts[1]);
  const blob = Utilities.newBlob(bytes, mime, safeName);

  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/uc?export=view&id=' + file.getId();
}

function sendAdminRecoveryOtp() {
  const otp = Math.floor(100000 + Math.random() * 900000).toString();
  const expiresAt = Date.now() + 10 * 60 * 1000;
  MailApp.sendEmail({
    to: ADMIN_EMAIL,
    subject: 'Pure Store - رمز استعادة الرقم السري للمدير',
    body: 'مرحباً،\n\nرمز التحقق لاستعادة الرقم السري لحساب المدير في نظام Pure Store هو:\n\n' + otp + '\n\nصالح لمدة 10 دقائق.'
  });
  return { status: 'success', otp: otp, expiresAt: expiresAt };
}

function authorizePermissionsTest() {
  const email = Session.getEffectiveUser().getEmail();
  const folders = DriveApp.getFoldersByName(PHOTOS_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTOS_FOLDER_NAME);
  Logger.log('Authorized for: ' + email + ' | Folder: ' + folder.getName());
}

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  }
  return sheet;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
