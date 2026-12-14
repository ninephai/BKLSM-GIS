/**
 * ระบบปักหมุดบ้านประชากร (2D/3D GIS) + ค้นหาฐานข้อมูลเจ้าบ้าน
 * Backend Script - Google Apps Script (Code.gs)
 */

const CONFIG = {
  SPREADSHEET_ID: '', // เว้นว่างไว้หากผูกสคริปต์กับ Google Sheets โดยตรง
  SHEET_NAME: 'Requests',
  POP_SHEET_NAME: 'Population',
  POP_FALLBACK_NAMES: ['Population', 'เจ้าบ้าน'],
  FOLDER_ID: '17BW4fQbI-7R15iyp7djwCmlgdMjahOhI', // โฟลเดอร์ Google Drive เก็บภาพบ้าน
  ID_PREFIX: 'HSE-',
  TIMEZONE: 'GMT+7',

  // แนะนำให้เปลี่ยนรหัสผ่านผ่าน Project Settings > Script Properties (ADMIN_USER / ADMIN_PASS)
  DEFAULT_ADMIN_USER: 'admin',
  DEFAULT_ADMIN_PASS: '1234',

  // การแจ้งเตือน (ใส่ค่าจริงเมื่อต้องการเปิดใช้งาน หรือเก็บใน Script Properties)
  LINE_ACCESS_TOKEN: 'ใส่_CHANNEL_ACCESS_TOKEN_ตรงนี้',
  LINE_TARGET_ID: 'ใส่_USER_ID_หรือ_GROUP_ID_ตรงนี้',
  TELEGRAM_TOKEN: 'ใส่_TELEGRAM_BOT_TOKEN_ตรงนี้',
  TELEGRAM_CHAT_ID: 'ใส่_TELEGRAM_CHAT_ID_ตรงนี้'
};

const REQ_HEADERS = [
  'รหัสบ้าน (ID)',             // A (0)
  'วันเวลาที่บันทึก',           // B (1)
  'ชื่อ-นามสกุล',              // C (2)
  'เบอร์โทรติดต่อ',            // D (3)
  'ที่อยู่ / บ้านเลขที่',        // E (4)
  'รายละเอียดทั้งหมด',         // F (5)
  'รูปภาพบ้าน',                // G (6)
  'สถานะ',                    // H (7)
  'บันทึกเจ้าหน้าที่',           // I (8)
  'กลุ่มครัวเรือน',              // J (9)
  'วันที่ตรวจสอบ',              // K (10)
  'เจ้าหน้าที่ผู้สำรวจ',          // L (11)
  'Latitude',                  // M (12)
  'Longitude',                 // N (13)
  'ชื่อ',                      // O (14)
  'นามสกุล',                   // P (15)
  'บ้านเลขที่',                 // Q (16)
  'หมู่ที่ / ชุมชน / ตำบล',      // R (17)
  'ประเภทบ้าน',                // S (18)
  'วิธีปักหมุด',                // T (19)
  'รหัสประจำบ้าน (HouseID)'    // U (20)
];

const POP_HEADERS = [
  'HouseID',                   // A (0)
  'Name',                      // B (1)
  'HouseNumber',               // C (2)
  'Moo',                       // D (3)
  'Ban',                       // E (4)
  'Tumboon',                   // F (5)
  'Distric',                   // G (6)
  'Province',                  // H (7)
  'สถานะปักหมุด',               // I (8)
  'รหัสอ้างอิง (ID)',            // J (9)
  'Latitude',                  // K (10)
  'Longitude'                  // L (11)
];

const ALLOWED_STATUSES = ['Pending', 'In Progress', 'Completed', 'Cancelled'];

// ==========================================
// ฟังก์ชันตั้งค่าชีต (รันครั้งแรกหลังนำเข้าชีต "เจ้าบ้าน" ไม่ลบข้อมูลเดิม)
// ==========================================
function setup() {
  const ss = getSpreadsheet();

  // 1. ชีต Requests (เก็บรายการที่ปักหมุดแล้ว)
  let reqSheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!reqSheet) {
    reqSheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }
  if (reqSheet.getMaxColumns() < REQ_HEADERS.length) {
    reqSheet.insertColumnsAfter(reqSheet.getMaxColumns(), REQ_HEADERS.length - reqSheet.getMaxColumns());
  }
  reqSheet.getRange(1, 1, 1, REQ_HEADERS.length)
    .setValues([REQ_HEADERS])
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#4f46e5')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  reqSheet.setRowHeight(1, 34);
  reqSheet.setFrozenRows(1);

  const reqRows = Math.max(reqSheet.getMaxRows() - 1, 1);
  reqSheet.getRange(2, 4, reqRows, 1).setNumberFormat('@');  // เบอร์โทร
  reqSheet.getRange(2, 17, reqRows, 1).setNumberFormat('@'); // บ้านเลขที่
  reqSheet.getRange(2, 21, reqRows, 1).setNumberFormat('@'); // HouseID
  reqSheet.getRange(2, 13, reqRows, 2).setNumberFormat('0.000000');

  // 2. ชีต เจ้าบ้าน (ฐานข้อมูลประชากรตั้งต้น)
  ensurePopulationSheet(true);

  SpreadsheetApp.flush();
}

function getSpreadsheet() {
  if (CONFIG.SPREADSHEET_ID && !isPlaceholder(CONFIG.SPREADSHEET_ID)) {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet || sheet.getLastRow() === 0 || sheet.getLastColumn() < REQ_HEADERS.length) {
    if (!sheet) sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    if (sheet.getMaxColumns() < REQ_HEADERS.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), REQ_HEADERS.length - sheet.getMaxColumns());
    }
    sheet.getRange(1, 1, 1, REQ_HEADERS.length)
      .setValues([REQ_HEADERS])
      .setFontWeight('bold')
      .setFontColor('#ffffff')
      .setBackground('#4f46e5')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function findPopulationSheet() {
  const ss = getSpreadsheet();
  let firstExisting = null;
  for (let i = 0; i < CONFIG.POP_FALLBACK_NAMES.length; i++) {
    const s = ss.getSheetByName(CONFIG.POP_FALLBACK_NAMES[i]);
    if (s) {
      if (s.getLastRow() > 1) return s;
      if (!firstExisting) firstExisting = s;
    }
  }
  return firstExisting;
}

function ensurePopulationSheet(createIfMissing) {
  const ss = getSpreadsheet();
  let sheet = findPopulationSheet();
  if (!sheet) {
    if (!createIfMissing) return null;
    sheet = ss.insertSheet(CONFIG.POP_SHEET_NAME);
  }

  if (sheet.getMaxColumns() < POP_HEADERS.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), POP_HEADERS.length - sheet.getMaxColumns());
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, POP_HEADERS.length)
      .setValues([POP_HEADERS])
      .setFontWeight('bold')
      .setFontColor('#ffffff')
      .setBackground('#4f46e5')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.getRange(1, 9, 1, 4).setBackground('#0ea5e9');
    sheet.setRowHeight(1, 30);
    sheet.setFrozenRows(1);
  } else {
    // เติมเฉพาะหัวคอลัมน์สถานะ I–L กรณีนำเข้าไฟล์ต้นฉบับที่มี 8 คอลัมน์
    const statusHeaderVals = sheet.getRange(1, 9, 1, 4).getDisplayValues()[0];
    const needsStatusHeaders = statusHeaderVals.some(function(v) { return !String(v || '').trim(); });
    if (needsStatusHeaders) {
      sheet.getRange(1, 9, 1, 4)
        .setValues([POP_HEADERS.slice(8)])
        .setFontWeight('bold')
        .setFontColor('#ffffff')
        .setBackground('#0ea5e9')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
    }
    if (sheet.getFrozenRows() === 0) {
      sheet.setFrozenRows(1);
    }
  }

  const popRows = Math.max(sheet.getMaxRows() - 1, 1);
  sheet.getRange(2, 1, popRows, 1).setNumberFormat('@'); // HouseID
  sheet.getRange(2, 3, popRows, 2).setNumberFormat('@'); // HouseNumber, Moo
  sheet.getRange(2, 11, popRows, 2).setNumberFormat('0.000000');

  return sheet;
}

function getSetting(propKey, fallbackValue) {
  const saved = PropertiesService.getScriptProperties().getProperty(propKey);
  return saved !== null && saved !== '' ? saved : fallbackValue;
}

// ==========================================
// ฟังก์ชันเสริม: ซิงก์สถานะ "ปักหมุดแล้ว" จากชีต Requests กลับไปยังชีต เจ้าบ้าน
// ==========================================
function syncPinStatusFromRequests() {
  const reqSheet = ensureSheet();
  const popSheet = ensurePopulationSheet(false);
  if (!popSheet) return 'ไม่พบชีต Population (หรือ เจ้าบ้าน)';

  const reqLast = reqSheet.getLastRow();
  const popLast = popSheet.getLastRow();
  if (reqLast <= 1 || popLast <= 1) return 'ไม่มีข้อมูลสำหรับซิงก์';

  const reqValues = reqSheet.getRange(2, 1, reqLast - 1, REQ_HEADERS.length).getValues();
  const reqDisplay = reqSheet.getRange(2, 1, reqLast - 1, REQ_HEADERS.length).getDisplayValues();
  const byHouseId = {};

  for (let i = 0; i < reqDisplay.length; i++) {
    const status = String(reqDisplay[i][7] || '').trim();
    if (status === 'Cancelled') continue;
    const hid = normalizeHouseId(reqDisplay[i][20]);
    if (!hid) continue;
    byHouseId[hid] = [
      'ปักหมุดแล้ว',
      reqDisplay[i][0] || '',
      reqValues[i][12] === '' ? '' : reqValues[i][12],
      reqValues[i][13] === '' ? '' : reqValues[i][13]
    ];
  }

  const popIds = popSheet.getRange(2, 1, popLast - 1, 1).getDisplayValues();
  const popStatusRange = popSheet.getRange(2, 9, popLast - 1, 4);
  const currentStatuses = popStatusRange.getValues();
  let updated = 0;

  for (let r = 0; r < popIds.length; r++) {
    const hid = normalizeHouseId(popIds[r][0]);
    if (hid && byHouseId[hid]) {
      currentStatuses[r] = byHouseId[hid];
      updated++;
    }
  }

  popStatusRange.setValues(currentStatuses);
  SpreadsheetApp.flush();
  return 'ซิงก์สถานะสำเร็จ ' + updated + ' หลัง';
}

// ==========================================
// Web App Entry Points (GET / POST)
// ==========================================
function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('ระบบปักหมุดครัวเรือน')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (e) {
    return createJsonResponse({
      status: 'ok',
      service: 'Population GIS API',
      timestamp: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
    });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({ status: 'error', message: 'Empty request body' });
    }
    const request = JSON.parse(e.postData.contents);
    const action = request.action;
    const data = request.data || {};
    let result;

    switch (action) {
      case 'getPopulationList':
        result = getPopulationList();
        break;
      case 'submitRequest':
        result = submitRequest(data);
        break;
      case 'checkLogin':
        result = checkLogin(data.username, data.password);
        break;
      case 'getDashboardData':
        result = getDashboardData();
        break;
      case 'updateStatus':
        result = updateStatus(data.id, data.status, data.note, data.assignee, data.date);
        break;
      case 'getMapRepairData':
        result = getMapRepairData();
        break;
      case 'getChartData':
        result = getChartData();
        break;
      case 'trackRequest':
        result = trackRequest(data.id);
        break;
      case 'importPopulationFromWeb':
        result = importPopulationFromWeb(data);
        break;
      case 'runDriveImportFromWeb':
        result = runDriveImportFromWeb(data);
        break;
      default:
        result = { status: 'error', message: 'Unknown action: ' + action };
    }
    return createJsonResponse(result);
  } catch (error) {
    console.error('doPost error:', error);
    return createJsonResponse({ status: 'error', message: error.toString() });
  }
}

function createJsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// 0. ดึงฐานข้อมูลรายชื่อเจ้าบ้าน (ส่งแบบอาร์เรย์กระชับเพื่อโหลดเร็วบนมือถือ)
// ==========================================
function getPopulationList() {
  try {
    const sheet = findPopulationSheet();
    if (!sheet) {
      return {
        status: 'missing_sheet',
        message: 'ไม่พบชีต "' + CONFIG.POP_SHEET_NAME + '" (หรือ "เจ้าบ้าน") กรุณารันฟังก์ชัน setup() หรือนำเข้าไฟล์รายชื่อก่อน',
        total: 0,
        pinned: 0,
        rows: []
      };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return {
        status: 'ok',
        sheetName: sheet.getName(),
        total: 0,
        pinned: 0,
        rows: []
      };
    }

    const colCount = Math.min(Math.max(sheet.getLastColumn(), 8), POP_HEADERS.length);
    const display = sheet.getRange(2, 1, lastRow - 1, colCount).getDisplayValues();
    const rows = [];
    let pinned = 0;

    for (let i = 0; i < display.length; i++) {
      const r = display[i];
      const houseId = String(r[0] || '').trim();
      const name = String(r[1] || '').replace(/\s+/g, ' ').trim();
      const houseNo = String(r[2] || '').trim();
      if (!houseId && !name && !houseNo) continue;

      const moo = String(r[3] || '').trim();
      const ban = String(r[4] || '').trim();
      const tumboon = String(r[5] || '').trim();
      const distric = String(r[6] || '').trim();
      const province = String(r[7] || '').trim();
      const status = colCount >= 9 ? String(r[8] || '').trim() : '';
      const refId = colCount >= 10 ? String(r[9] || '').trim() : '';
      const lat = colCount >= 11 ? String(r[10] || '').trim() : '';
      const lng = colCount >= 12 ? String(r[11] || '').trim() : '';

      if (status === 'ปักหมุดแล้ว') pinned++;

      // [0:rowNum, 1:houseId, 2:name, 3:houseNo, 4:moo, 5:ban, 6:tumboon, 7:distric, 8:province, 9:status, 10:refId, 11:lat, 12:lng]
      rows.push([
        i + 2, houseId, name, houseNo, moo, ban, tumboon, distric, province, status, refId, lat, lng
      ]);
    }

    return {
      status: 'ok',
      sheetName: sheet.getName(),
      total: rows.length,
      pinned: pinned,
      rows: rows
    };
  } catch (e) {
    console.error('getPopulationList error:', e);
    return { status: 'error', message: e.toString(), total: 0, pinned: 0, rows: [] };
  }
}

// ==========================================
// 1. ตรวจสอบสิทธิ์เข้าสู่ระบบ Admin
// ==========================================
function checkLogin(username, password) {
  var u = String(username || '').trim();
  var p = String(password || '').trim();

  // กรณีตรวจสอบจากชีตใน Google Sheets (คอลัมน์ A = Username, คอลัมน์ B = Password)
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Users') || ss.getSheetByName('Admin');
  if (sheet) {
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === u && String(data[i][1]).trim() === p) {
        return true;
      }
    }
  }

  // กรณีตั้งรหัสผ่านในโค้ดโดยตรง (เปลี่ยนรหัสผ่านตามต้องการ)
  return (u === 'admin' && p === '1234');
}

// ==========================================
// 2. บันทึกข้อมูลและพิกัดบ้านประชากรใหม่ + อัปเดตสถานะในชีต เจ้าบ้าน
// ==========================================
function submitRequest(form) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { status: 'error', message: 'ระบบกำลังบันทึกข้อมูลอื่นอยู่ กรุณากดส่งใหม่อีกครั้ง' };
  }

  try {
    const firstName = String(form.firstName || '').trim();
    const lastName = String(form.lastName || '').trim();
    const fullName = String(form.name || (firstName + ' ' + lastName)).replace(/\s+/g, ' ').trim();

    if (!fullName) {
      return { status: 'error', message: 'กรุณาระบุชื่อ-นามสกุล' };
    }

    const latNum = parseFloat(form.lat);
    const lngNum = parseFloat(form.lng);
    if (!isFinite(latNum) || !isFinite(lngNum) || latNum < -90 || latNum > 90 || lngNum < -180 || lngNum > 180) {
      return { status: 'error', message: 'ค่าพิกัด Latitude/Longitude ไม่ถูกต้อง' };
    }

    let resolvedFirst = firstName;
    let resolvedLast = lastName;
    if (!resolvedFirst && !resolvedLast) {
      const parts = fullName.split(/\s+/);
      resolvedFirst = parts[0] || '';
      resolvedLast = parts.slice(1).join(' ');
    }

    const houseId = normalizeHouseId(form.houseId || '');
    const popRow = parseInt(form.popRow, 10) || 0;
    const houseNo = String(form.houseNo || '').trim();
    const addressExtra = String(form.addressExtra || '').trim();
    const houseType = String(form.category || 'บ้านพักอาศัย').trim();
    const householdGroup = String(form.priority || 'ครัวเรือนทั่วไป').trim();
    const pinMode = String(form.pinMode || 'ไม่ระบุ').trim();
    const phone = String(form.phone || '-').trim() || '-';
    const location = String(
      form.location || (houseNo ? ('บ้านเลขที่ ' + houseNo + (addressExtra ? ' ' + addressExtra : '')) : '-')
    ).trim();
    const details = String(form.problem || '').trim();

    const sheet = ensureSheet();
    const id = getNextHouseId(sheet);
    const timestamp = new Date();

    const uploadResult = uploadPhotoToDrive(form, id, houseNo);
    const photoUrl = uploadResult.url;
    const initialNote = 'ประเภทบ้าน: ' + houseType + (uploadResult.warning ? ' | อัปโหลดรูปไม่สำเร็จ' : '');

    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 4).setNumberFormat('@');
    sheet.getRange(nextRow, 17).setNumberFormat('@');
    sheet.getRange(nextRow, 21).setNumberFormat('@');
    sheet.getRange(nextRow, 13, 1, 2).setNumberFormat('0.000000');

    sheet.getRange(nextRow, 1, 1, REQ_HEADERS.length).setValues([[
      id,                                 // A: รหัสบ้าน
      timestamp,                          // B: วันเวลาที่บันทึก
      sanitizeSheetText(fullName),        // C: ชื่อ-นามสกุล
      sanitizeSheetText(phone),           // D: เบอร์โทร
      sanitizeSheetText(location),        // E: ที่อยู่รวม
      sanitizeSheetText(details),         // F: รายละเอียดทั้งหมด
      photoUrl,                           // G: รูปภาพบ้าน
      'Pending',                          // H: สถานะ
      sanitizeSheetText(initialNote),     // I: บันทึกเจ้าหน้าที่
      sanitizeSheetText(householdGroup),  // J: กลุ่มครัวเรือน
      '',                                 // K: วันที่ตรวจสอบ
      '',                                 // L: เจ้าหน้าที่ผู้สำรวจ
      latNum,                             // M: Latitude
      lngNum,                             // N: Longitude
      sanitizeSheetText(resolvedFirst),   // O: ชื่อ
      sanitizeSheetText(resolvedLast),    // P: นามสกุล
      sanitizeSheetText(houseNo),         // Q: บ้านเลขที่
      sanitizeSheetText(addressExtra),    // R: หมู่ที่ / ชุมชน / ตำบล
      sanitizeSheetText(houseType),       // S: ประเภทบ้าน
      sanitizeSheetText(pinMode),         // T: วิธีปักหมุด
      sanitizeSheetText(houseId)          // U: รหัสประจำบ้าน (HouseID)
    ]]);

    // อัปเดตสถานะ "ปักหมุดแล้ว" กลับไปที่ชีต เจ้าบ้าน (หากเลือกหรือมีรหัสประจำบ้านตรงกัน)
    const updatedPopRow = markPopulationPinned(popRow, houseId, id, latNum, lngNum, fullName);

    SpreadsheetApp.flush();

    const record = {
      id: id,
      houseId: houseId,
      timestamp: timestamp,
      name: fullName,
      phone: phone,
      location: location,
      houseType: houseType,
      householdGroup: householdGroup,
      pinMode: pinMode,
      details: details,
      lat: latNum.toFixed(6),
      lng: lngNum.toFixed(6),
      photoUrl: photoUrl
    };

    sendNewHouseFlex(record);
    sendNewHouseTelegram(record);

    return { status: 'success', id: id, houseId: houseId, updatedPopRow: updatedPopRow };
  } catch (e) {
    console.error('submitRequest error:', e);
    return { status: 'error', message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function markPopulationPinned(popRow, houseId, refId, latNum, lngNum, fullName) {
  try {
    const popSheet = ensurePopulationSheet(false);
    if (!popSheet) return 0;

    const lastRow = popSheet.getLastRow();
    if (lastRow <= 1) return 0;

    let targetRow = 0;
    const normTarget = normalizeHouseId(houseId);

    if (popRow >= 2 && popRow <= lastRow) {
      const rowHid = normalizeHouseId(popSheet.getRange(popRow, 1).getDisplayValue());
      if (!normTarget || rowHid === normTarget) {
        targetRow = popRow;
      }
    }

    if (!targetRow && normTarget) {
      const allIds = popSheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < allIds.length; i++) {
        if (normalizeHouseId(allIds[i][0]) === normTarget) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (!targetRow) return 0;

    // หากเดิมช่องชื่อถูกทำเครื่องหมาย "[ตรวจสอบชื่อ..." ให้เขียนชื่อจริงที่เจ้าหน้าที่กรอกกลับไปด้วย
    const currentName = String(popSheet.getRange(targetRow, 2).getDisplayValue() || '').trim();
    if (fullName && currentName.indexOf('[ตรวจสอบชื่อ') === 0) {
      popSheet.getRange(targetRow, 2).setValue(sanitizeSheetText(fullName));
    }

    popSheet.getRange(targetRow, 11, 1, 2).setNumberFormat('0.000000');
    popSheet.getRange(targetRow, 9, 1, 4).setValues([['ปักหมุดแล้ว', refId, latNum, lngNum]]);
    return targetRow;
  } catch (e) {
    console.error('markPopulationPinned error:', e);
    return 0;
  }
}

// ==========================================
// 3. อัปเดตสถานะข้อมูลบ้าน (Admin)
// ==========================================
function updateStatus(id, status, note, assignee, date) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return 'Error: ระบบกำลังใช้งาน กรุณาลองใหม่อีกครั้ง';
  }

  try {
    const targetId = String(id || '').trim();
    if (!targetId) return 'Not Found';

    const validStatus = ALLOWED_STATUSES.indexOf(status) !== -1 ? status : 'Pending';
    const sheet = ensureSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return 'Not Found';

    const data = sheet.getRange(2, 1, lastRow - 1, REQ_HEADERS.length).getDisplayValues();
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === targetId) {
        const rowNum = i + 2;
        const ownerName = data[i][2] || '-';
        const location = data[i][4] || '-';
        const prevStatus = String(data[i][7] || '').trim();
        const rowHouseId = normalizeHouseId(data[i][20]);
        const rowLat = parseFloat(data[i][12]);
        const rowLng = parseFloat(data[i][13]);
        const cleanNote = sanitizeSheetText(note || '');
        const cleanAssignee = sanitizeSheetText(assignee || '');
        const parsedDate = parseIsoDate(date);

        sheet.getRange(rowNum, 8).setValue(validStatus);
        sheet.getRange(rowNum, 9).setValue(cleanNote);

        const dateCell = sheet.getRange(rowNum, 11);
        if (parsedDate) {
          dateCell.setNumberFormat('yyyy-mm-dd').setValue(parsedDate);
        } else {
          dateCell.setValue('');
        }

        sheet.getRange(rowNum, 12).setValue(cleanAssignee);

        // หากยกเลิก ให้ปลดสถานะปักหมุดในชีต Population/เจ้าบ้าน และคืนสถานะเมื่อเปลี่ยนกลับจากยกเลิก
        if (validStatus === 'Cancelled') {
          clearPopulationStatusByRefId(targetId);
        } else if (prevStatus === 'Cancelled' && rowHouseId && isFinite(rowLat) && isFinite(rowLng)) {
          markPopulationPinned(0, rowHouseId, targetId, rowLat, rowLng, ownerName);
        }

        SpreadsheetApp.flush();

        if (validStatus === 'Completed') {
          sendCompleteLineMessage(targetId, ownerName, location, cleanAssignee, cleanNote);
          const completeMsg =
            '<b>✅ สำรวจข้อมูลบ้านครบถ้วน</b>\n' +
            '<b>รหัส:</b> ' + escapeTelegramHtml(targetId) + '\n' +
            '<b>ชื่อ-สกุล:</b> ' + escapeTelegramHtml(ownerName) + '\n' +
            '<b>ที่อยู่:</b> ' + escapeTelegramHtml(location) + '\n' +
            '<b>ผู้ตรวจสอบ:</b> ' + escapeTelegramHtml(cleanAssignee || '-') + '\n' +
            '<b>บันทึก:</b> ' + escapeTelegramHtml(cleanNote || '-');
          sendTelegramTextMessage(completeMsg);
        }

        return 'Success';
      }
    }
    return 'Not Found';
  } catch (e) {
    console.error('updateStatus error:', e);
    return 'Error: ' + e.toString();
  } finally {
    lock.releaseLock();
  }
}

function clearPopulationStatusByRefId(refId) {
  try {
    const popSheet = findPopulationSheet();
    if (!popSheet || popSheet.getLastRow() <= 1 || popSheet.getLastColumn() < 10) return;
    const refs = popSheet.getRange(2, 10, popSheet.getLastRow() - 1, 1).getDisplayValues();
    for (let i = 0; i < refs.length; i++) {
      if (String(refs[i][0] || '').trim() === refId) {
        popSheet.getRange(i + 2, 9, 1, 4).setValues([['', '', '', '']]);
      }
    }
  } catch (e) {
    console.error('clearPopulationStatusByRefId error:', e);
  }
}

// ==========================================
// 4. ดึงข้อมูลตารางหลังบ้าน (Dashboard)
// ==========================================
function getDashboardData() {
  SpreadsheetApp.flush();
  const sheet = ensureSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const range = sheet.getRange(2, 1, lastRow - 1, REQ_HEADERS.length);
  const values = range.getValues();
  const display = range.getDisplayValues();
  const rows = [];

  for (let i = 0; i < values.length; i++) {
    rows.push([
      display[i][0],                                    // 0: ID
      safeFormatDate(values[i][1], 'dd/MM/yyyy HH:mm'), // 1: Timestamp
      display[i][2],                                    // 2: ชื่อ-นามสกุล
      display[i][3],                                    // 3: เบอร์โทร
      display[i][4],                                    // 4: ที่อยู่รวม
      display[i][5],                                    // 5: รายละเอียด
      display[i][6],                                    // 6: ลิงก์รูป
      display[i][7] || 'Pending',                       // 7: สถานะ
      display[i][8],                                    // 8: บันทึกเจ้าหน้าที่
      display[i][9] || 'ครัวเรือนทั่วไป',                 // 9: กลุ่มครัวเรือน
      safeFormatDate(values[i][10], 'yyyy-MM-dd'),      // 10: วันที่ตรวจสอบ
      display[i][11],                                   // 11: ผู้สำรวจ
      values[i][12] === '' ? '' : values[i][12],        // 12: Latitude
      values[i][13] === '' ? '' : values[i][13],        // 13: Longitude
      display[i][14],                                   // 14: ชื่อ
      display[i][15],                                   // 15: นามสกุล
      display[i][16],                                   // 16: บ้านเลขที่
      display[i][17],                                   // 17: หมู่/ชุมชน/ตำบล
      display[i][18],                                   // 18: ประเภทบ้าน
      display[i][19],                                   // 19: วิธีปักหมุด
      display[i][20]                                    // 20: HouseID
    ]);
  }
  return rows.reverse();
}

// ==========================================
// 5. ดึงข้อมูลหมุดแผนที่ 2D / 3D
// ==========================================
function getMapRepairData() {
  const sheet = ensureSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const range = sheet.getRange(2, 1, lastRow - 1, REQ_HEADERS.length);
  const values = range.getValues();
  const display = range.getDisplayValues();
  const result = [];

  for (let i = 0; i < values.length; i++) {
    const rawUrl = String(display[i][6] || '').trim();
    let displayUrl = '';

    if (rawUrl && rawUrl !== 'ไม่มีรูปภาพ') {
      if (rawUrl.indexOf('drive.google.com') !== -1) {
        const fileId = extractDriveFileId(rawUrl);
        displayUrl = fileId ? ('https://drive.google.com/thumbnail?id=' + fileId + '&sz=w800') : rawUrl;
      } else if (/^https?:\/\//i.test(rawUrl)) {
        displayUrl = rawUrl;
      }
    }

    const inspectDate = safeFormatDate(values[i][10], 'yyyy-MM-dd');
    const createdDate = safeFormatDate(values[i][1], 'yyyy-MM-dd');

    result.push({
      id: display[i][0],
      houseId: display[i][20],
      name: display[i][2],
      phone: display[i][3],
      location: display[i][4],
      problem: display[i][5],
      photoUrl: displayUrl,
      status: display[i][7] || 'Pending',
      priority: display[i][9] || 'ครัวเรือนทั่วไป',
      date: inspectDate || createdDate,
      lat: values[i][12],
      lng: values[i][13],
      firstName: display[i][14],
      lastName: display[i][15],
      houseNo: display[i][16],
      addressExtra: display[i][17],
      category: display[i][18],
      pinMode: display[i][19]
    });
  }
  return result;
}

// ==========================================
// 6. ดึงข้อมูลสถิติ (Analytics)
// ==========================================
function getChartData() {
  const sheet = ensureSheet();
  const lastRow = sheet.getLastRow();
  const stats = {
    status: {
      'Pending': 0,
      'In Progress': 0,
      'Completed': 0,
      'Cancelled': 0
    },
    priority: {
      'ครัวเรือนทั่วไป': 0,
      'กลุ่มเปราะบาง/ผู้สูงอายุ': 0,
      'ควรติดตาม/เฝ้าระวัง': 0
    }
  };

  if (lastRow <= 1) return stats;

  const rows = sheet.getRange(2, 8, lastRow - 1, 3).getDisplayValues();
  for (let i = 0; i < rows.length; i++) {
    const status = String(rows[i][0] || '').trim();
    const group = String(rows[i][2] || '').trim();

    if (status && stats.status[status] !== undefined) {
      stats.status[status]++;
    }
    if (group) {
      stats.priority[group] = (stats.priority[group] || 0) + 1;
    }
  }
  return stats;
}

// ==========================================
// 7. ค้นหาข้อมูลบ้านตามรหัส ID หรือ HouseID
// ==========================================
function trackRequest(id) {
  const searchRaw = String(id || '').trim().toLowerCase();
  const searchHid = normalizeHouseId(id);
  if (!searchRaw) return { status: 'not_found' };

  const sheet = ensureSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { status: 'not_found' };

  const range = sheet.getRange(2, 1, lastRow - 1, REQ_HEADERS.length);
  const values = range.getValues();
  const display = range.getDisplayValues();

  for (let i = display.length - 1; i >= 0; i--) {
    const matchId = String(display[i][0] || '').trim().toLowerCase() === searchRaw;
    const matchHid = searchHid && normalizeHouseId(display[i][20]) === searchHid;
    if (matchId || matchHid) {
      return {
        status: 'found',
        data: {
          id: display[i][0],
          houseId: display[i][20] || '-',
          timestamp: safeFormatDate(values[i][1], 'dd/MM/yyyy HH:mm น.') || '-',
          name: display[i][2] || '-',
          firstName: display[i][14] || '-',
          lastName: display[i][15] || '-',
          houseNo: display[i][16] || '-',
          addressExtra: display[i][17] || '-',
          category: display[i][18] || '-',
          pinMode: display[i][19] || '-',
          phone: display[i][3] || '-',
          location: display[i][4] || '-',
          problem: display[i][5] || '-',
          photoUrl: display[i][6] === 'ไม่มีรูปภาพ' ? '' : display[i][6],
          status: display[i][7] || 'Pending',
          statusLabel: getStatusLabel(display[i][7]),
          note: display[i][8] || '-',
          priority: display[i][9] || 'ครัวเรือนทั่วไป',
          inspectDate: safeFormatDate(values[i][10], 'dd/MM/yyyy') || '-',
          assignee: display[i][11] || '-',
          lat: values[i][12],
          lng: values[i][13]
        }
      };
    }
  }
  return { status: 'not_found' };
}

// ==========================================
// Helper Functions
// ==========================================
function normalizeHouseId(value) {
  return String(value == null ? '' : value).replace(/[-\s]/g, '').trim();
}

function getNextHouseId(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return CONFIG.ID_PREFIX + '0001';

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  const pattern = new RegExp('^' + CONFIG.ID_PREFIX + '(\\d+)$');
  let maxNum = 0;

  for (let i = 0; i < ids.length; i++) {
    const match = String(ids[i][0] || '').trim().match(pattern);
    if (match) {
      const num = parseInt(match[1], 10);
      if (num > maxNum) maxNum = num;
    }
  }
  return CONFIG.ID_PREFIX + String(maxNum + 1).padStart(4, '0');
}

function uploadPhotoToDrive(form, id, houseNo) {
  if (!form.photo || typeof form.photo !== 'string' || form.photo.trim() === '') {
    return { url: 'ไม่มีรูปภาพ', warning: '' };
  }

  try {
    const folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
    const parts = form.photo.split(',');
    const meta = parts.length > 1 ? parts[0] : '';
    const base64Data = parts.length > 1 ? parts[1] : parts[0];

    const mimeMatch = meta.match(/data:([^;]+);base64/i);
    const contentType = form.photoType || (mimeMatch ? mimeMatch[1] : 'image/jpeg');
    const safeHouse = String(houseNo || 'house').replace(/[^\u0E00-\u0E7Fa-zA-Z0-9_-]/g, '-');
    const ext = contentType.indexOf('png') !== -1 ? '.png' : '.jpg';
    const fileName = id + '_' + safeHouse + ext;

    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(bytes, contentType, fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return { url: file.getUrl(), warning: '' };
  } catch (e) {
    console.error('uploadPhotoToDrive error:', e);
    return { url: 'ไม่มีรูปภาพ', warning: e.toString() };
  }
}

function extractDriveFileId(url) {
  const match = String(url || '').match(/[-\w]{25,}/);
  return match ? match[0] : '';
}

function safeFormatDate(value, pattern) {
  if (!value) return '';
  if (typeof value === 'string') {
    const trimmed = value.trim();
    if (pattern === 'yyyy-MM-dd' && /^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
      return trimmed;
    }
  }
  const d = value instanceof Date ? value : new Date(value);
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, CONFIG.TIMEZONE, pattern);
}

function parseIsoDate(dateStr) {
  if (!dateStr) return null;
  const trimmed = String(dateStr).trim();
  const match = trimmed.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (match) {
    const d = new Date(parseInt(match[1], 10), parseInt(match[2], 10) - 1, parseInt(match[3], 10));
    return isNaN(d.getTime()) ? null : d;
  }
  const fallback = new Date(trimmed);
  return isNaN(fallback.getTime()) ? null : fallback;
}

function sanitizeSheetText(value) {
  const str = String(value == null ? '' : value).trim();
  if (/^[=+@]/.test(str)) return "'" + str;
  if (/^-[^\d]/.test(str) && str.length > 1) return "'" + str;
  return str;
}

function escapeTelegramHtml(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function isPlaceholder(value) {
  return !value || String(value).trim() === '' || String(value).indexOf('ใส่_') !== -1;
}

function getStatusLabel(status) {
  const map = {
    'Pending': 'รอตรวจสอบ',
    'In Progress': 'ยืนยันพิกัดแล้ว',
    'Completed': 'สำรวจครบถ้วน',
    'Cancelled': 'บ้านร้าง / ยกเลิก'
  };
  return map[status] || status || 'รอตรวจสอบ';
}

function getGroupColor(group) {
  if (/เฝ้าระวัง|ใหญ่/.test(group)) return '#dc2626';
  if (/เปราะบาง|สูงอายุ|กลาง/.test(group)) return '#d97706';
  return '#16a34a';
}

function getGroupEmoji(group) {
  if (/เฝ้าระวัง|ใหญ่/.test(group)) return '🔴';
  if (/เปราะบาง|สูงอายุ|กลาง/.test(group)) return '🟡';
  return '🟢';
}

// ==========================================
// Notification Functions (LINE & Telegram)
// ==========================================
function sendLineMessage(payload) {
  const token = getSetting('LINE_ACCESS_TOKEN', CONFIG.LINE_ACCESS_TOKEN);
  const targetId = getSetting('LINE_TARGET_ID', CONFIG.LINE_TARGET_ID);
  if (isPlaceholder(token) || isPlaceholder(targetId)) return;

  try {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ to: targetId, messages: [payload] }),
      muteHttpExceptions: true
    });
  } catch (e) {
    console.error('sendLineMessage error:', e);
  }
}

function sendNewHouseFlex(rec) {
  const mapsUrl = 'https://www.google.com/maps/dir/?api=1&destination=' + rec.lat + ',' + rec.lng;
  const bodyContents = [
    { type: 'text', text: '👤 ' + (rec.name || '-'), weight: 'bold', size: 'sm', wrap: true },
    { type: 'text', text: '🏠 ' + (rec.location || '-'), size: 'sm', wrap: true }
  ];
  if (rec.houseId) {
    bodyContents.push({ type: 'text', text: '🪪 รหัสประจำบ้าน: ' + rec.houseId, size: 'xs', color: '#475569' });
  }
  bodyContents.push(
    { type: 'text', text: '🏷️ ประเภท: ' + (rec.houseType || '-'), size: 'xs', color: '#475569' },
    { type: 'text', text: '📞 โทร: ' + (rec.phone || '-'), size: 'xs', color: '#475569' },
    { type: 'text', text: '🛰️ ' + (rec.pinMode || '-'), size: 'xs', color: '#64748b', wrap: true },
    { type: 'text', text: 'พิกัด: ' + rec.lat + ', ' + rec.lng, size: 'xxs', color: '#94a3b8', margin: 'sm' }
  );

  const flexData = {
    type: 'flex',
    altText: 'ปักหมุดบ้านใหม่: ' + rec.location + ' (' + rec.name + ')',
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#eef2ff',
        contents: [{
          type: 'text',
          text: '📍 ปักหมุดบ้านใหม่ (' + rec.id + ')',
          weight: 'bold',
          color: '#3730a3',
          size: 'md'
        }, {
          type: 'text',
          text: rec.householdGroup || 'ครัวเรือนทั่วไป',
          size: 'xs',
          weight: 'bold',
          color: getGroupColor(rec.householdGroup),
          margin: 'xs'
        }]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        contents: bodyContents
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        contents: [{
          type: 'button',
          style: 'primary',
          color: '#4f46e5',
          height: 'sm',
          action: { type: 'uri', label: 'เปิดแผนที่นำทาง', uri: mapsUrl }
        }]
      }
    }
  };
  sendLineMessage(flexData);
}

function sendCompleteLineMessage(id, name, location, assignee, note) {
  sendLineMessage({
    type: 'text',
    text:
      '✅ สำรวจข้อมูลบ้านครบถ้วน\n' +
      '🆔 รหัส: ' + id + '\n' +
      '👤 ชื่อ-สกุล: ' + name + '\n' +
      '🏠 ที่อยู่: ' + location + '\n' +
      '👮 ผู้ตรวจสอบ: ' + (assignee || '-') + '\n' +
      '📝 บันทึก: ' + (note || '-')
  });
}

function sendNewHouseTelegram(rec) {
  const timeText = Utilities.formatDate(rec.timestamp, CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm น.');
  const mapsUrl = 'https://www.google.com/maps/dir/?api=1&destination=' + rec.lat + ',' + rec.lng;
  const msg =
    '<b>📍 บันทึกปักหมุดบ้านประชากรใหม่</b>\n' +
    '<b>รหัส:</b> ' + escapeTelegramHtml(rec.id) + '\n' +
    (rec.houseId ? ('<b>รหัสประจำบ้าน:</b> <code>' + escapeTelegramHtml(rec.houseId) + '</code>\n') : '') +
    '<b>ชื่อ-สกุล:</b> ' + escapeTelegramHtml(rec.name) + '\n' +
    '<b>ที่อยู่:</b> ' + escapeTelegramHtml(rec.location) + '\n' +
    '<b>ประเภท:</b> ' + escapeTelegramHtml(rec.houseType) + '\n' +
    '<b>กลุ่มครัวเรือน:</b> ' + getGroupEmoji(rec.householdGroup) + ' ' + escapeTelegramHtml(rec.householdGroup) + '\n' +
    '<b>โทร:</b> ' + escapeTelegramHtml(rec.phone) + '\n' +
    '<b>วิธีปักหมุด:</b> ' + escapeTelegramHtml(rec.pinMode) + '\n' +
    '<b>พิกัด:</b> <code>' + rec.lat + ', ' + rec.lng + '</code>\n' +
    '<b>แผนที่:</b> <a href="' + mapsUrl + '">เปิดนำทาง Google Maps</a>\n' +
    '<b>เวลา:</b> ' + timeText;

  sendTelegramPhotoOrText(msg, rec.photoUrl);
}

function sendTelegramPhotoOrText(text, photoUrl) {
  const token = getSetting('TELEGRAM_TOKEN', CONFIG.TELEGRAM_TOKEN);
  const chatId = getSetting('TELEGRAM_CHAT_ID', CONFIG.TELEGRAM_CHAT_ID);
  if (isPlaceholder(token) || isPlaceholder(chatId)) return;

  try {
    if (photoUrl && photoUrl !== 'ไม่มีรูปภาพ') {
      const fileId = extractDriveFileId(photoUrl);
      const directUrl = fileId ? ('https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200') : photoUrl;
      const response = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendPhoto', {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({
          chat_id: chatId,
          photo: directUrl,
          caption: text,
          parse_mode: 'HTML'
        }),
        muteHttpExceptions: true
      });
      const resJson = JSON.parse(response.getContentText());
      if (!resJson.ok) sendTelegramTextMessage(text);
      return;
    }
    sendTelegramTextMessage(text);
  } catch (e) {
    console.error('sendTelegramPhotoOrText error:', e);
    sendTelegramTextMessage(text);
  }
}

function sendTelegramTextMessage(text) {
  const token = getSetting('TELEGRAM_TOKEN', CONFIG.TELEGRAM_TOKEN);
  const chatId = getSetting('TELEGRAM_CHAT_ID', CONFIG.TELEGRAM_CHAT_ID);
  if (isPlaceholder(token) || isPlaceholder(chatId)) return;

  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        chat_id: chatId,
        text: text,
        parse_mode: 'HTML',
        disable_web_page_preview: true
      }),
      muteHttpExceptions: true
    });
  } catch (e) {
    console.error('sendTelegramTextMessage error:', e);
  }
}
// ==========================================
// 8. ระบบนำเข้าฐานข้อมูลประชากรอัตโนมัติ (Drive Folder + อัปโหลดจากหน้า Admin)
// หมายเหตุ: โฟลเดอร์ IMPORT_FOLDER_ID ควรแยกคนละโฟลเดอร์กับ CONFIG.FOLDER_ID ที่เก็บรูปบ้าน
// สามารถตั้งค่าผ่าน Project Settings > Script Properties (คีย์: IMPORT_FOLDER_ID) ได้เช่นกัน
// ==========================================
const AUTO_IMPORT_CONFIG = {
  IMPORT_FOLDER_ID: 'ใส่_FOLDER_ID_สำหรับวางไฟล์_EXCEL_ตรงนี้',
  DONE_SUBFOLDER_NAME: 'นำเข้าแล้ว',
  MODE: 'upsert', // 'upsert' = อัปเดตเดิม+เพิ่มใหม่ | 'replace' = แทนที่ตามไฟล์ใหม่ (ยังคงสถานะปักหมุดเดิม)
  MASK_NUMERIC_NAMES: true, // true = ซ่อนช่องชื่อที่เป็นตัวเลข 13 หลัก หรือซ้ำกับ HouseID
  MAX_WEB_ROWS: 20000
};

/**
 * ฟังก์ชันสำหรับตั้ง Time-driven Trigger หรือกดเรียกใช้ตรงใน Apps Script
 */
function autoImportPopulationFromDrive() {
  const res = executeDriveImport({});
  if (res.status === 'error') {
    throw new Error(res.message);
  }
  console.log(res.message);
  return res.message;
}

/**
 * เรียกดึงไฟล์จากโฟลเดอร์ Google Drive ทันทีผ่านปุ่มในหน้า Admin
 */
function runDriveImportFromWeb(payload) {
  const req = payload || {};
  if (!checkLogin(req.username, req.password)) {
    return { status: 'error', message: 'ไม่มีสิทธิ์ดำเนินการ กรุณาเข้าสู่ระบบเจ้าหน้าที่ใหม่' };
  }
  return executeDriveImport({
    mode: req.mode,
    maskNumeric: req.maskNumeric
  });
}

/**
 * นำเข้าแถวข้อมูลที่อ่านจากไฟล์ .xlsx / .xls / .csv ผ่านหน้า Admin โดยตรง (ไม่ต้องเปิด Drive API)
 */
function importPopulationFromWeb(payload) {
  const req = payload || {};
  if (!checkLogin(req.username, req.password)) {
    return { status: 'error', message: 'ไม่มีสิทธิ์ดำเนินการ กรุณาเข้าสู่ระบบเจ้าหน้าที่ใหม่' };
  }

  const rawRows = Array.isArray(req.rows) ? req.rows : [];
  if (rawRows.length === 0) {
    return { status: 'error', message: 'ไม่พบข้อมูลแถวที่ส่งมาสำหรับนำเข้า' };
  }
  if (rawRows.length > AUTO_IMPORT_CONFIG.MAX_WEB_ROWS) {
    return {
      status: 'error',
      message: 'ข้อมูลมีมากกว่า ' + AUTO_IMPORT_CONFIG.MAX_WEB_ROWS + ' แถวต่อครั้ง แนะนำใช้วิธีโยนไฟล์ลงโฟลเดอร์ Google Drive แทน'
    };
  }

  const mode = (req.mode === 'replace') ? 'replace' : 'upsert';
  const maskNumeric = (req.maskNumeric !== undefined) ? Boolean(req.maskNumeric) : AUTO_IMPORT_CONFIG.MASK_NUMERIC_NAMES;
  const skipHeader = Boolean(req.hasHeader);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { status: 'error', message: 'ระบบกำลังบันทึกข้อมูลอื่นอยู่ กรุณาลองใหม่อีกครั้ง' };
  }

  try {
    const parsed = parsePopulationRows(rawRows, skipHeader, maskNumeric);
    if (parsed.rows.length === 0) {
      return { status: 'error', message: 'ไม่พบข้อมูลที่ถูกต้องสำหรับนำเข้า (ต้องมีรหัสประจำบ้าน ชื่อ หรือบ้านเลขที่)' };
    }

    const popSheet = ensurePopulationSheet(true);
    const summary = writeMergedPopulation(popSheet, parsed.rows, mode);
    syncPinStatusFromRequests();

    return {
      status: 'ok',
      sheetName: popSheet.getName(),
      mode: mode,
      fileName: String(req.fileName || ''),
      incoming: parsed.rows.length,
      total: summary.total,
      added: summary.added,
      updated: summary.updated,
      preservedPins: summary.preservedPins,
      maskedCount: parsed.maskedCount,
      message: 'นำเข้าสำเร็จ ' + parsed.rows.length + ' แถว (เพิ่มใหม่ ' + summary.added + ', อัปเดต ' + summary.updated + ', รวมในชีต ' + summary.total + ' หลัง)'
    };
  } catch (e) {
    console.error('importPopulationFromWeb error:', e);
    return { status: 'error', message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function executeDriveImport(options) {
  const opts = options || {};
  const folderId = getSetting('IMPORT_FOLDER_ID', AUTO_IMPORT_CONFIG.IMPORT_FOLDER_ID);
  if (isPlaceholder(folderId)) {
    return {
      status: 'error',
      message: 'ยังไม่ได้ตั้งค่า IMPORT_FOLDER_ID ใน AUTO_IMPORT_CONFIG (หรือ Script Properties)'
    };
  }

  const mode = (opts.mode === 'replace' || opts.mode === 'upsert') ? opts.mode : AUTO_IMPORT_CONFIG.MODE;
  const maskNumeric = (opts.maskNumeric !== undefined) ? Boolean(opts.maskNumeric) : AUTO_IMPORT_CONFIG.MASK_NUMERIC_NAMES;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { status: 'error', message: 'ระบบกำลังบันทึกข้อมูลอื่นอยู่ กรุณาลองใหม่สักครู่' };
  }

  try {
    const folder = DriveApp.getFolderById(folderId);
    const filesIter = folder.getFiles();
    const queue = [];

    while (filesIter.hasNext()) {
      const file = filesIter.next();
      if (/\.(xlsx|xls|csv)$/i.test(file.getName())) {
        queue.push(file);
      }
    }

    if (queue.length === 0) {
      return {
        status: 'empty',
        importedFiles: 0,
        message: 'ไม่พบไฟล์ .xlsx, .xls หรือ .csv ใหม่ในโฟลเดอร์ Google Drive'
      };
    }

    // เรียงจากไฟล์เก่าไปใหม่ เพื่อให้ไฟล์ล่าสุดมีผลท้ายสุด
    queue.sort(function(a, b) {
      return a.getLastUpdated().getTime() - b.getLastUpdated().getTime();
    });

    const popSheet = ensurePopulationSheet(true);
    const doneFolder = getOrCreateSubfolder(folder, AUTO_IMPORT_CONFIG.DONE_SUBFOLDER_NAME);
    const logs = [];
    let importedFiles = 0;
    let totalAdded = 0;
    let totalUpdated = 0;
    let totalMasked = 0;
    let lastTotal = popSheet.getLastRow() > 1 ? (popSheet.getLastRow() - 1) : 0;
    let lastPreserved = 0;

    for (let i = 0; i < queue.length; i++) {
      const file = queue[i];
      const fileName = file.getName();
      const rawRows = readImportFileRows(file);
      const parsed = parsePopulationRows(rawRows, true, maskNumeric);

      if (parsed.rows.length === 0) {
        logs.push(fileName + ': ข้าม (ไม่พบข้อมูลแถวที่นำเข้าได้)');
        continue;
      }

      const summary = writeMergedPopulation(popSheet, parsed.rows, mode);
      const stamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMdd-HHmm');
      file.setName(stamp + '_' + fileName);
      file.moveTo(doneFolder);

      importedFiles++;
      totalAdded += summary.added;
      totalUpdated += summary.updated;
      totalMasked += parsed.maskedCount;
      lastTotal = summary.total;
      lastPreserved = summary.preservedPins;
      logs.push(fileName + ' (+' + summary.added + ' ใหม่, ~' + summary.updated + ' อัปเดต)');
    }

    if (importedFiles > 0) {
      syncPinStatusFromRequests();
      return {
        status: 'ok',
        sheetName: popSheet.getName(),
        mode: mode,
        importedFiles: importedFiles,
        total: lastTotal,
        added: totalAdded,
        updated: totalUpdated,
        preservedPins: lastPreserved,
        maskedCount: totalMasked,
        details: logs,
        message: 'นำเข้าจาก Drive สำเร็จ ' + importedFiles + ' ไฟล์ | รวมในชีต ' + lastTotal + ' หลัง (' + logs.join(', ') + ')'
      };
    }

    return {
      status: 'empty',
      importedFiles: 0,
      details: logs,
      message: logs.join(' | ')
    };
  } catch (e) {
    console.error('executeDriveImport error:', e);
    return { status: 'error', message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function readImportFileRows(file) {
  const fileName = file.getName().toLowerCase();
  if (fileName.endsWith('.csv')) {
    const blob = file.getBlob();
    let csvText = blob.getDataAsString('UTF-8').replace(/^\uFEFF/, '');
    if (csvText.indexOf('\uFFFD') !== -1) {
      try {
        csvText = blob.getDataAsString('TIS-620');
      } catch (e) {}
    }
    return Utilities.parseCsv(csvText);
  }

  if (typeof Drive === 'undefined' || !Drive.Files) {
    throw new Error('กรุณาเปิดบริการ Drive API ก่อนสำหรับไฟล์ Excel (เมนู บริการ + -> Drive API -> เพิ่ม) หรืออัปโหลดผ่านหน้า Admin แทน');
  }

  const tempName = 'TEMP_POP_IMPORT_' + Date.now();
  const blob = file.getBlob();
  let tempId = '';

  try {
    if (typeof Drive.Files.create === 'function') {
      // Drive API v3 (ค่าเริ่มต้น)
      const created = Drive.Files.create(
        { name: tempName, mimeType: MimeType.GOOGLE_SHEETS },
        blob,
        { supportsAllDrives: true }
      );
      tempId = created.id;
    } else if (typeof Drive.Files.insert === 'function') {
      // Drive API v2
      const inserted = Drive.Files.insert(
        { title: tempName, mimeType: MimeType.GOOGLE_SHEETS },
        blob,
        { convert: true, supportsAllDrives: true }
      );
      tempId = inserted.id;
    } else {
      throw new Error('ไม่รองรับเวอร์ชัน Drive API ที่เปิดใช้งาน');
    }

    const tempSs = SpreadsheetApp.openById(tempId);
    let srcSheet = null;
    for (let i = 0; i < CONFIG.POP_FALLBACK_NAMES.length; i++) {
      srcSheet = tempSs.getSheetByName(CONFIG.POP_FALLBACK_NAMES[i]);
      if (srcSheet) break;
    }
    if (!srcSheet) srcSheet = tempSs.getSheets()[0];

    const lastRow = srcSheet.getLastRow();
    const lastCol = Math.min(srcSheet.getLastColumn(), POP_HEADERS.length);
    if (lastRow <= 1 || lastCol < 3) return [];

    return srcSheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  } finally {
    if (tempId) {
      try {
        DriveApp.getFileById(tempId).setTrashed(true);
      } catch (e) {
        console.warn('ลบไฟล์ชั่วคราวไม่สำเร็จ:', tempId, e);
      }
    }
  }
}

function parsePopulationRows(rawRows, skipHeader, maskNumeric) {
  const startIdx = skipHeader ? 1 : 0;
  if (!rawRows || rawRows.length <= startIdx) {
    return { rows: [], maskedCount: 0 };
  }

  const result = [];
  let maskedCount = 0;

  for (let i = startIdx; i < rawRows.length; i++) {
    const r = rawRows[i];
    if (!Array.isArray(r)) continue;

    const houseId = normalizeHouseId(r[0]);
    let name = String(r[1] == null ? '' : r[1]).replace(/\s+/g, ' ').trim();
    const houseNo = String(r[2] == null ? '' : r[2]).replace(/\s+/g, ' ').trim();
    if (!houseId && !name && !houseNo) continue;

    if (maskNumeric && /^\d+$/.test(name)) {
      if (houseId && name === houseId) {
        name = '[ตรวจสอบชื่อ - เดิมเป็นรหัสประจำบ้าน]';
        maskedCount++;
      } else if (name.length === 13) {
        name = '[ตรวจสอบชื่อ - เดิมเป็นเลข 13 หลัก]';
        maskedCount++;
      }
    }

    const latRaw = r.length >= 11 ? parseFloat(r[10]) : NaN;
    const lngRaw = r.length >= 12 ? parseFloat(r[11]) : NaN;

    result.push([
      sanitizeSheetText(houseId),
      sanitizeSheetText(name),
      sanitizeSheetText(houseNo),
      sanitizeSheetText(String(r[3] == null ? '' : r[3]).replace(/\s+/g, ' ').trim()), // Moo
      sanitizeSheetText(String(r[4] == null ? '' : r[4]).replace(/\s+/g, ' ').trim()), // Ban
      sanitizeSheetText(String(r[5] == null ? '' : r[5]).replace(/\s+/g, ' ').trim()), // Tumboon
      sanitizeSheetText(String(r[6] == null ? '' : r[6]).replace(/\s+/g, ' ').trim()), // Distric
      sanitizeSheetText(String(r[7] == null ? '' : r[7]).replace(/\s+/g, ' ').trim()), // Province
      r.length >= 9 ? String(r[8] == null ? '' : r[8]).trim() : '',
      r.length >= 10 ? String(r[9] == null ? '' : r[9]).trim() : '',
      isFinite(latRaw) ? latRaw : '',
      isFinite(lngRaw) ? lngRaw : ''
    ]);
  }
  return { rows: result, maskedCount: maskedCount };
}

function writeMergedPopulation(sheet, incomingRows, mode) {
  const lastRow = sheet.getLastRow();
  const existingRows = [];
  const existingById = {};

  if (lastRow > 1) {
    const range = sheet.getRange(2, 1, lastRow - 1, POP_HEADERS.length);
    const values = range.getValues();
    const display = range.getDisplayValues();

    for (let i = 0; i < display.length; i++) {
      const hid = normalizeHouseId(display[i][0]);
      const latNum = parseFloat(values[i][10]);
      const lngNum = parseFloat(values[i][11]);
      const rowObj = [
        sanitizeSheetText(display[i][0]),
        sanitizeSheetText(display[i][1]),
        sanitizeSheetText(display[i][2]),
        sanitizeSheetText(display[i][3]),
        sanitizeSheetText(display[i][4]),
        sanitizeSheetText(display[i][5]),
        sanitizeSheetText(display[i][6]),
        sanitizeSheetText(display[i][7]),
        String(display[i][8] || '').trim(),
        String(display[i][9] || '').trim(),
        isFinite(latNum) ? latNum : '',
        isFinite(lngNum) ? lngNum : ''
      ];
      existingRows.push(rowObj);
      if (hid && existingById[hid] === undefined) {
        existingById[hid] = existingRows.length - 1;
      }
    }
  }

  let finalRows = [];
  let added = 0;
  let updated = 0;

  if (mode === 'replace') {
    for (let i = 0; i < incomingRows.length; i++) {
      const row = incomingRows[i].slice();
      const hid = normalizeHouseId(row[0]);
      const oldIdx = hid ? existingById[hid] : undefined;
      if (oldIdx !== undefined) {
        mergePreservedFields(row, existingRows[oldIdx]);
        updated++;
      } else {
        added++;
      }
      finalRows.push(row);
    }
  } else {
    finalRows = existingRows;
    for (let j = 0; j < incomingRows.length; j++) {
      const row = incomingRows[j].slice();
      const hid = normalizeHouseId(row[0]);
      const oldIdx = hid ? existingById[hid] : undefined;
      if (oldIdx !== undefined) {
        mergePreservedFields(row, finalRows[oldIdx]);
        finalRows[oldIdx] = row;
        updated++;
      } else {
        finalRows.push(row);
        if (hid) existingById[hid] = finalRows.length - 1;
        added++;
      }
    }
  }

  let preservedPins = 0;
  for (let k = 0; k < finalRows.length; k++) {
    if (finalRows[k][8] === 'ปักหมุดแล้ว') preservedPins++;
  }

  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, POP_HEADERS.length).clearContent();
  }
  if (sheet.getMaxRows() < finalRows.length + 1) {
    sheet.insertRowsAfter(sheet.getMaxRows(), (finalRows.length + 1) - sheet.getMaxRows());
  }

  sheet.getRange(2, 1, finalRows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 3, finalRows.length, 2).setNumberFormat('@');
  sheet.getRange(2, 11, finalRows.length, 2).setNumberFormat('0.000000');
  sheet.getRange(2, 1, finalRows.length, POP_HEADERS.length).setValues(finalRows);
  SpreadsheetApp.flush();

  return {
    total: finalRows.length,
    added: added,
    updated: updated,
    preservedPins: preservedPins
  };
}

function mergePreservedFields(newRow, oldRow) {
  // คงชื่อจริงหากเจ้าหน้าที่เคยแก้ไขทับข้อความ "[ตรวจสอบชื่อ..." ไปแล้ว
  if (String(newRow[1]).indexOf('[ตรวจสอบชื่อ') === 0 && oldRow[1] && String(oldRow[1]).indexOf('[ตรวจสอบชื่อ') !== 0) {
    newRow[1] = oldRow[1];
  }
  // คงค่าหมู่เดิมหากไฟล์ใหม่เว้นว่างไว้แต่บ้านและตำบลตรงกัน
  if (!newRow[3] && oldRow[3] && newRow[4] === oldRow[4] && newRow[5] === oldRow[5]) {
    newRow[3] = oldRow[3];
  }
  // คงสถานะ "ปักหมุดแล้ว" รหัสอ้างอิง และพิกัดเดิมไว้เสมอ
  if (oldRow[8] === 'ปักหมุดแล้ว') {
    newRow[8] = oldRow[8];
    newRow[9] = oldRow[9];
    newRow[10] = oldRow[10];
    newRow[11] = oldRow[11];
  }
}

function getOrCreateSubfolder(parentFolder, name) {
  const iter = parentFolder.getFoldersByName(name);
  return iter.hasNext() ? iter.next() : parentFolder.createFolder(name);
}
