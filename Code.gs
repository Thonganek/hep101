/**
 * ระบบคัดกรองไวรัสตับอักเสบ B และ C จังหวัดร้อยเอ็ด
 * Backend: Google Apps Script (Container-bound) + Google Sheets
 *
 * วิธีติดตั้ง:
 *   1. เปิด Google Sheet → Extensions → Apps Script → วาง Code.gs นี้
 *   2. รัน initCredentials() ครั้งเดียว (ตั้ง username/password)
 *   3. รัน setupSheet() เพื่อสร้าง sheet โรงพยาบาล
 *   4. รัน setupHphtSheet() เพื่อสร้าง sheet รพ.สต.
 *   5. Deploy → New deployment → Web app
 *        Execute as: Me  |  Who has access: Anyone
 *   6. คัดลอก Web app URL ไปใส่ API_URL ใน index.html
 */

const SHEET_NAME      = 'hepatitis_screening';   // sheet โรงพยาบาล
const SHEET_HPHT_NAME = 'hpht_screening';        // sheet รพ.สต.

const HEADERS = [
  'id', 'fiscal_year', 'province_code', 'province_name',
  'district', 'service_unit_code', 'service_unit_name', 'target_group',
  'hep_b_screened', 'hep_b_positive', 'hep_b_negative',
  'hep_c_screened', 'hep_c_positive', 'hep_c_negative',
  'report_date', 'recorder_name', 'remark', 'created_at', 'updated_at',
];

const HEADERS_HPHT = [
  'id', 'fiscal_year', 'district',
  'hpht_code', 'hpht_name', 'target_group',
  'hep_b_screened', 'hep_b_positive', 'hep_b_negative',
  'hep_c_screened', 'hep_c_positive', 'hep_c_negative',
  'report_date', 'recorder_name', 'remark', 'created_at', 'updated_at',
];

// ── ENTRY POINTS ─────────────────────────────────────────────────────────────

function doGet(e) {
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('ระบบคัดกรอง HepB-C จังหวัดร้อยเอ็ด')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let payload = {};
  try {
    payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return jsonOut_({ success: false, message: 'JSON ไม่ถูกต้อง' });
  }
  return dispatch_(payload.action || '', payload);
}

// ── DISPATCHER ────────────────────────────────────────────────────────────────

function dispatch_(action, payload) {
  try {
    if (action === 'login') {
      return jsonOut_(handleLogin_(payload.username, payload.password));
    }

    switch (action) {
      // ── โรงพยาบาล ──
      case 'list':          setupSheet(); return jsonOut_({ success: true, data: listRecords_() });
      case 'create':        setupSheet(); return jsonOut_(createRecord_(payload.data || {}));
      case 'update':        setupSheet(); return jsonOut_(updateRecord_(payload.id, payload.data || {}));
      case 'delete':        setupSheet(); return jsonOut_(deleteRecord_(payload.id));

      // ── รพ.สต. ──
      case 'list_hpht':       setupHphtSheet(); return jsonOut_({ success: true, data: listHpht_() });
      case 'create_hpht':     setupHphtSheet(); return jsonOut_(createHpht_(payload.data || {}));
      case 'update_hpht':     setupHphtSheet(); return jsonOut_(updateHpht_(payload.id, payload.data || {}));
      case 'delete_hpht':     setupHphtSheet(); return jsonOut_(deleteHpht_(payload.id));
      case 'fix_hpht_codes':  setupHphtSheet(); return jsonOut_(fixHphtCodes_());

      default: return jsonOut_({ success: false, message: 'ไม่รู้จัก action: ' + action });
    }
  } catch (err) {
    return jsonOut_({ success: false, message: 'เกิดข้อผิดพลาด: ' + String(err) });
  }
}

// ── AUTH ──────────────────────────────────────────────────────────────────────

function handleLogin_(username, password) {
  const props      = PropertiesService.getScriptProperties();
  const storedUser = props.getProperty('LOGIN_USER') || 'admin';
  const storedPass = props.getProperty('LOGIN_PASS') || 'hep101';
  if (String(username || '').trim() === storedUser && String(password || '') === storedPass) {
    return { success: true, message: 'เข้าสู่ระบบสำเร็จ' };
  }
  return { success: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
}

/** รันครั้งแรกใน GAS Editor */
function initCredentials() {
  PropertiesService.getScriptProperties().setProperties({
    LOGIN_USER: 'admin',
    LOGIN_PASS: 'hep101',
  });
  Logger.log('✅ credentials: user=admin  pass=hep101');
}

// ── SHEET SETUP: โรงพยาบาล ───────────────────────────────────────────────────

function setupSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

  const firstCell = sheet.getRange(1, 1).getValue();
  if (firstCell !== 'id') {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    styleHeader_(sheet, HEADERS.length, '#075985');
  }
  sheet.setFrozenRows(1);
  Logger.log('✅ sheet โรงพยาบาล พร้อมใช้งาน');
}

// ── SHEET SETUP: รพ.สต. ──────────────────────────────────────────────────────

function setupHphtSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(SHEET_HPHT_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_HPHT_NAME);

  const firstCell = sheet.getRange(1, 1).getValue();
  if (firstCell !== 'id') {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, HEADERS_HPHT.length).setValues([HEADERS_HPHT]);
    styleHeader_(sheet, HEADERS_HPHT.length, '#0f766e');
  }
  // hpht_code = column D (4) — format as Text ('@') ป้องกัน GS auto-convert เป็นตัวเลข
  sheet.getRange(2, 4, 2000, 1).setNumberFormat('@');
  sheet.setFrozenRows(1);
}

function styleHeader_(sheet, colCount, bgColor) {
  sheet.getRange(1, 1, 1, colCount)
    .setBackground(bgColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeight(1, 36);
}

// ── CRUD: โรงพยาบาล ──────────────────────────────────────────────────────────

function listRecords_() {
  return readAllRows_(SHEET_NAME, HEADERS);
}

function createRecord_(data) {
  const rec = normalizeHosp_(data);
  rec.id         = Utilities.getUuid();
  rec.created_at = new Date();
  rec.updated_at = new Date();
  appendRow_(SHEET_NAME, HEADERS, rec);
  return { success: true, message: 'บันทึกข้อมูลสำเร็จ', id: rec.id };
}

function updateRecord_(id, data) {
  return updateRow_(SHEET_NAME, HEADERS, id, normalizeHosp_(data));
}

function deleteRecord_(id) {
  return deleteRow_(SHEET_NAME, id);
}

function normalizeHosp_(data) {
  return {
    fiscal_year:       str_(data.fiscal_year),
    province_code:     str_(data.province_code  || '45'),
    province_name:     str_(data.province_name  || 'ร้อยเอ็ด'),
    district:          str_(data.district),
    service_unit_code: str_(data.service_unit_code),
    service_unit_name: str_(data.service_unit_name),
    target_group:      num_(data.target_group),
    hep_b_screened:    num_(data.hep_b_screened),
    hep_b_positive:    num_(data.hep_b_positive),
    hep_b_negative:    num_(data.hep_b_negative),
    hep_c_screened:    num_(data.hep_c_screened),
    hep_c_positive:    num_(data.hep_c_positive),
    hep_c_negative:    num_(data.hep_c_negative),
    report_date:       str_(data.report_date),
    recorder_name:     str_(data.recorder_name),
    remark:            str_(data.remark),
  };
}

// ── CRUD: รพ.สต. ─────────────────────────────────────────────────────────────

function listHpht_() {
  return readAllRows_(SHEET_HPHT_NAME, HEADERS_HPHT);
}

function createHpht_(data) {
  const rec = normalizeHpht_(data);
  rec.id         = Utilities.getUuid();
  rec.created_at = new Date();
  rec.updated_at = new Date();
  appendRow_(SHEET_HPHT_NAME, HEADERS_HPHT, rec);
  return { success: true, message: 'บันทึกข้อมูล รพ.สต. สำเร็จ', id: rec.id };
}

function updateHpht_(id, data) {
  return updateRow_(SHEET_HPHT_NAME, HEADERS_HPHT, id, normalizeHpht_(data));
}

function deleteHpht_(id) {
  return deleteRow_(SHEET_HPHT_NAME, id);
}

function normalizeHpht_(data) {
  return {
    fiscal_year:    str_(data.fiscal_year),
    district:       str_(data.district),
    hpht_code:      (function(){ const c=str_(data.hpht_code); return c ? c.padStart(5,'0') : ''; })(),
    hpht_name:      str_(data.hpht_name),
    target_group:   num_(data.target_group),
    hep_b_screened: num_(data.hep_b_screened),
    hep_b_positive: num_(data.hep_b_positive),
    hep_b_negative: num_(data.hep_b_negative),
    hep_c_screened: num_(data.hep_c_screened),
    hep_c_positive: num_(data.hep_c_positive),
    hep_c_negative: num_(data.hep_c_negative),
    report_date:    str_(data.report_date),
    recorder_name:  str_(data.recorder_name),
    remark:         str_(data.remark),
  };
}

// ── SHARED SHEET HELPERS ──────────────────────────────────────────────────────

function readAllRows_(sheetName, headers) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet
    .getRange(2, 1, lastRow - 1, headers.length)
    .getValues()
    .filter(row => row[0] !== '' && row[0] !== null)
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });
}

function appendRow_(sheetName, headers, rec) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  sheet.appendRow(headers.map(h => (rec[h] !== undefined ? rec[h] : '')));
}

function updateRow_(sheetName, headers, id, newData) {
  if (!id) return { success: false, message: 'ไม่พบ id' };
  const sheet    = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const rowIndex = findRowById_(sheet, id);
  if (rowIndex < 0) return { success: false, message: 'ไม่พบข้อมูลที่ต้องการแก้ไข' };

  const existing = {};
  headers.forEach((h, i) => { existing[h] = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0][i]; });
  const updated = { ...existing, ...newData };
  updated.id         = id;
  updated.created_at = existing.created_at || new Date();
  updated.updated_at = new Date();
  sheet.getRange(rowIndex, 1, 1, headers.length).setValues([headers.map(h => updated[h] !== undefined ? updated[h] : '')]);
  return { success: true, message: 'แก้ไขข้อมูลสำเร็จ' };
}

function deleteRow_(sheetName, id) {
  if (!id) return { success: false, message: 'ไม่พบ id' };
  const sheet    = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const rowIndex = findRowById_(sheet, id);
  if (rowIndex < 0) return { success: false, message: 'ไม่พบข้อมูลที่ต้องการลบ' };
  sheet.deleteRow(rowIndex);
  return { success: true, message: 'ลบข้อมูลสำเร็จ' };
}

function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  const idx = ids.findIndex(v => String(v) === String(id));
  return idx >= 0 ? idx + 2 : -1;
}

// ── FIX HPHT CODES ───────────────────────────────────────────────────────────

function fixHphtCodes_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_HPHT_NAME);
  if (!sheet) return { success: false, message: 'ไม่พบ sheet hpht_screening' };
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: true, fixed: 0, message: 'ไม่มีข้อมูล' };

  const HPHT_CODE_COL = 4; // column D
  const numRows = lastRow - 1;
  const codeRange = sheet.getRange(2, HPHT_CODE_COL, numRows, 1);

  // format as text FIRST so GS won't auto-convert values to numbers
  codeRange.setNumberFormat('@');

  const values = codeRange.getValues();
  let fixed = 0;
  const newValues = values.map(([code]) => {
    const s = String(code === '' ? '' : code).trim();
    if (s.length > 0 && s.length < 5 && /^\d+$/.test(s)) {
      fixed++;
      return [s.padStart(5, '0')];
    }
    return [s];
  });
  codeRange.setValues(newValues);

  const msg = fixed > 0
    ? 'แก้ไขสำเร็จ ' + fixed + ' รายการ'
    : 'ทุกรายการครบ 5 หลักแล้ว';
  return { success: true, fixed: fixed, message: msg };
}

// ── UTILS ─────────────────────────────────────────────────────────────────────

function str_(v) {
  return v === null || v === undefined ? '' : String(v).trim();
}

function num_(v) {
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
