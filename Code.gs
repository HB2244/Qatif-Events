const ADMIN_SECRET = "Qa654321*"; // كلمة مرور المدير العام

const ALLOWED_TYPES = ['Weddings', 'Deaths'];
const LOCKED_FIELDS = ['id', 'status', 'created_at', 'updated_at', 'edit_token']; // لا يستطيع صاحب الطلب تعديلها
const IDENTITY_FIELDS = ['name', 'town', 'gender', 'photo'];                       // تغييرها يعيد السجل للاعتماد

function doGet(e) {
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
        .setTitle('مناسبات الزواج والوفيات - القطيف')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return ContentService.createTextOutput('API is running').setMimeType(ContentService.MimeType.TEXT);
  }
}

// ===== واجهة API لتطبيق الجوال (PWA) =====
const API_FUNCTIONS = { adminLogin, getData, addRecord, adminAction, importRecords, manageSubAdmins, getMyRecords, updateRecord, checkDuplicate, diagnose };

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = API_FUNCTIONS[req.fn];
    if (!fn) throw new Error('دالة غير مسموحة');
    out = fn.apply(null, req.args || []);
  } catch (err) {
    out = { error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out === undefined ? {} : out))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== أدوات مساعدة =====
function ensureHeaders_(sheet, keys) {
  if (sheet.getLastRow() === 0) { sheet.appendRow(keys); return keys.slice(); }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  keys.forEach(k => {
    if (headers.indexOf(k) === -1) {
      headers.push(k);
      sheet.getRange(1, headers.length).setValue(k);
    }
  });
  return headers;
}

// إضافة صف مع حفظ كل القيم كنص (حتى لا يحوّل Sheets التواريخ والأوقات)
function appendRecord_(sheet, record) {
  const headers = ensureHeaders_(sheet, Object.keys(record));
  const row = sheet.getLastRow() + 1;
  const range = sheet.getRange(row, 1, 1, headers.length);
  range.setNumberFormat('@');
  range.setValues([headers.map(h => record[h] !== undefined ? String(record[h]) : '')]);
}

function cleanRecord_(rec) {
  const out = {};
  Object.keys(rec || {}).forEach(k => {
    if (/^[a-z_]{1,40}$/.test(k) && LOCKED_FIELDS.indexOf(k) === -1) {
      out[k] = String(rec[k] == null ? '' : rec[k]).slice(0, 49000);
    }
  });
  return out;
}

function now_() { return new Date().toLocaleString('ar-SA'); }

// ===== الدخول =====
function verifyAdmin(pass) {
  if (pass === ADMIN_SECRET) {
    return { valid: true, role: 'super', permissions: ['approve', 'delete', 'import', 'manage_admins'] };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const adminSheet = ss.getSheetByName('SubAdmins');
  if (!adminSheet) return { valid: false };

  const rows = adminSheet.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === pass && rows[i][3] === 'active') {
      return { valid: true, role: 'sub', name: rows[i][0], permissions: rows[i][2].split(',') };
    }
  }
  return { valid: false };
}

function adminLogin(pass) {
  const auth = verifyAdmin(pass);
  if (auth.valid) {
    return { status: 'success', role: auth.role, permissions: auth.permissions, name: auth.name || 'المدير العام' };
  }
  return { status: 'error', message: 'كلمة المرور غير صحيحة!' };
}

// ===== جلب البيانات =====
function getData(type, isAdmin, pass) {
  if (ALLOWED_TYPES.indexOf(type) === -1) return { status: 'error', message: 'نوع غير صالح' };
  let auth = { valid: false };
  if (isAdmin) {
    auth = verifyAdmin(pass);
    if (!auth.valid) return { status: 'error', message: 'غير مصرح لك بالوصول!' };
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(type);
  if (!sheet) return { status: 'success', data: [] };

  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.length <= 1) return { status: 'success', data: [] };

  const headers = rows[0];
  const data = [];
  for (let i = 1; i < rows.length; i++) {
    const obj = {};
    let hasData = false;
    headers.forEach((h, idx) => {
      if (['id', 'status', 'created_at', 'updated_at', 'edit_token'].indexOf(h) === -1 && String(rows[i][idx]).trim() !== '') hasData = true;
      if (h === 'edit_token') return;
      if (!auth.valid && (h === 'contact_name' || h === 'contact_phone')) return;
      obj[h] = rows[i][idx];
    });
    obj.id = "ROW_" + (i + 1);
    const approved = String(obj.status || '').trim().toLowerCase() === 'approved';
    if (auth.valid || (approved && hasData)) data.push(obj);
  }
  return { status: 'success', data: data.reverse() };
}

// ===== إضافة سجل من الزوار =====
function addRecord(type, record) {
  if (ALLOWED_TYPES.indexOf(type) === -1) return { status: 'error', message: 'نوع غير صالح' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(type);
    if (!sheet) sheet = ss.insertSheet(type);

    const rec = cleanRecord_(record);
    rec.id = "ID_" + new Date().getTime() + "_" + Math.floor(Math.random() * 1000);
    rec.status = 'pending';
    rec.created_at = now_();
    rec.updated_at = '';
    rec.edit_token = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
    appendRecord_(sheet, rec);
    SpreadsheetApp.flush();

    return { status: 'success', token: rec.edit_token, message: 'تم إرسال البيانات بنجاح وهي الآن بانتظار اعتماد الإدارة.' };
  } finally {
    lock.releaseLock();
  }
}

// ===== طلبات صاحب الإرسال (بالرمز السري) =====
function getMyRecords(type, tokens) {
  if (ALLOWED_TYPES.indexOf(type) === -1) return { status: 'error', message: 'نوع غير صالح' };
  const wanted = {};
  (tokens || []).slice(0, 30).forEach(t => { wanted[String(t).trim().toUpperCase()] = true; });
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(type);
  if (!sheet || sheet.getLastRow() < 2) return { status: 'success', data: [] };

  const rows = sheet.getDataRange().getDisplayValues();
  const headers = rows[0];
  const tcol = headers.indexOf('edit_token');
  if (tcol === -1) return { status: 'success', data: [] };

  const data = [];
  for (let i = 1; i < rows.length; i++) {
    const tk = String(rows[i][tcol]).trim().toUpperCase();
    if (tk && wanted[tk]) {
      const obj = {};
      headers.forEach((h, idx) => { if (h !== 'edit_token') obj[h] = rows[i][idx]; });
      obj.token = tk;
      data.push(obj);
    }
  }
  return { status: 'success', data: data };
}

function updateRecord(type, token, changes) {
  if (ALLOWED_TYPES.indexOf(type) === -1) return { status: 'error', message: 'نوع غير صالح' };
  token = String(token || '').trim().toUpperCase();
  if (!token) return { status: 'error', message: 'رمز التعديل مطلوب' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(type);
    if (!sheet || sheet.getLastRow() < 2) return { status: 'error', message: 'السجل غير موجود' };

    const rows = sheet.getDataRange().getDisplayValues();
    const headers = rows[0];
    const tcol = headers.indexOf('edit_token');
    if (tcol === -1) return { status: 'error', message: 'السجل غير موجود' };

    let rowNum = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][tcol]).trim().toUpperCase() === token) { rowNum = i + 1; break; }
    }
    if (rowNum === -1) return { status: 'error', message: 'رمز التعديل غير صحيح أو أن السجل حُذف.' };

    const current = {};
    headers.forEach((h, idx) => current[h] = rows[rowNum - 1][idx]);

    const upd = cleanRecord_(changes);
    let needsReview = false;
    Object.keys(upd).forEach(k => {
      if (IDENTITY_FIELDS.indexOf(k) !== -1 && String(upd[k]) !== String(current[k] || '')) needsReview = true;
    });

    const wasApproved = String(current.status || '').trim().toLowerCase() === 'approved';
    if (needsReview && wasApproved) upd.status = 'pending';
    upd.updated_at = now_();

    const hdrs = ensureHeaders_(sheet, Object.keys(upd));
    Object.keys(upd).forEach(k => {
      const col = hdrs.indexOf(k) + 1;
      sheet.getRange(rowNum, col).setNumberFormat('@').setValue(String(upd[k]));
    });
    SpreadsheetApp.flush();

    let message;
    if (needsReview && wasApproved) message = 'تم حفظ التحديث. ولأنك غيّرت الاسم أو البلدة أو الصورة سيُعاد اعتماد السجل من الإدارة قبل ظهوره.';
    else if (!wasApproved) message = 'تم حفظ التحديث، وسيظهر للجميع بعد اعتماد الإدارة.';
    else message = 'تم تحديث المعلومات وظهرت للجميع.';
    return { status: 'success', message: message };
  } finally {
    lock.releaseLock();
  }
}

// ===== إجراءات الإدارة =====
function adminAction(type, action, id, pass) {
  if (ALLOWED_TYPES.indexOf(type) === -1) return { status: 'error', message: 'نوع غير صالح' };
  const auth = verifyAdmin(pass);
  if (!auth.valid || !auth.permissions.includes(action)) {
    return { status: 'error', message: 'ليس لديك صلاحية لتنفيذ هذا الإجراء!' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(type);
    if (!sheet) return { status: 'error', message: 'الجدول غير موجود' };

    const rowNum = parseInt(String(id).replace("ROW_", ""), 10);
    if (isNaN(rowNum) || rowNum < 2 || rowNum > sheet.getLastRow()) {
      return { status: 'error', message: 'تعذر تحديد السجل، يرجى تحديث الصفحة.' };
    }

    if (action === 'delete') {
      sheet.deleteRow(rowNum);
      SpreadsheetApp.flush();
      return { status: 'success', message: 'تم حذف السجل نهائياً.' };
    } else if (action === 'approve') {
      const headers = ensureHeaders_(sheet, ['status']);
      const statusCol = headers.indexOf('status') + 1;
      sheet.getRange(rowNum, statusCol).setNumberFormat('@').setValue('approved');
      SpreadsheetApp.flush();
      const readBack = sheet.getRange(rowNum, statusCol).getDisplayValue();
      const nameCol = Math.max(headers.indexOf('groom'), headers.indexOf('name')) + 1;
      const label = nameCol > 0 ? sheet.getRange(rowNum, nameCol).getDisplayValue() : '';
      return { status: 'success', message: `تم اعتماد: ${label} (الصف ${rowNum}، الحالة في الشيت: ${readBack})` };
    }
    return { status: 'error', message: 'إجراء غير معروف.' };
  } finally {
    lock.releaseLock();
  }
}

// ===== استيراد جماعي =====
function importRecords(type, recordsArray, pass) {
  if (ALLOWED_TYPES.indexOf(type) === -1) return { status: 'error', message: 'نوع غير صالح' };
  const auth = verifyAdmin(pass);
  if (!auth.valid || !auth.permissions.includes('import')) {
    return { status: 'error', message: 'هذه الميزة متاحة للمدير العام فقط!' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(type);
    if (!sheet) sheet = ss.insertSheet(type);

    let count = 0;
    recordsArray.forEach(record => {
      const rec = cleanRecord_(record);
      rec.id = "IMP_" + new Date().getTime() + "_" + count;
      rec.status = 'approved';
      rec.created_at = now_();
      appendRecord_(sheet, rec);
      count++;
    });
    SpreadsheetApp.flush();
    return { status: 'success', message: `تم استيراد واعتماد ${count} سجل بنجاح!` };
  } finally {
    lock.releaseLock();
  }
}

// ===== إدارة المدراء الثانويين =====
function manageSubAdmins(action, data, pass) {
  const auth = verifyAdmin(pass);
  if (!auth.valid || auth.role !== 'super') {
    return { status: 'error', message: 'غير مصرح لك بإدارة المدراء!' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('SubAdmins');
  if (!sheet) {
    sheet = ss.insertSheet('SubAdmins');
    sheet.appendRow(['name', 'password', 'permissions', 'status']);
  }

  if (action === 'add') {
    sheet.appendRow([data.name, data.password, data.permissions.join(','), 'active']);
    return { status: 'success', message: 'تم إضافة المدير الثانوي بنجاح!' };
  } else if (action === 'list') {
    const rows = sheet.getDataRange().getDisplayValues();
    const list = [];
    for (let i = 1; i < rows.length; i++) {
      list.push({ row: i + 1, name: rows[i][0], password: rows[i][1], permissions: rows[i][2], status: rows[i][3] });
    }
    return { status: 'success', data: list };
  } else if (action === 'delete') {
    sheet.deleteRow(data.row);
    return { status: 'success', message: 'تم حذف المدير الثانوي.' };
  }
}

// ===== كشف التكرار =====
function normName_(s) {
  return String(s || '')
    .replace(/[\u064B-\u0652\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه')
    .replace(/[^\u0600-\u06FFa-zA-Z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ').trim();
}
const NAME_STOP_ = { 'الحاج':1, 'الحاجه':1, 'السيد':1, 'السيده':1, 'الدكتور':1, 'دكتور':1, 'د':1, 'ال':1, 'بن':1, 'ابن':1, 'الشيخ':1, 'المرحوم':1, 'المرحومه':1, 'الفقيد':1, 'الفقيده':1 };
function nameTokens_(s) {
  return normName_(s).split(' ').filter(t => t && !NAME_STOP_[t]).map(t => (t.length > 3 && t.indexOf('ال') === 0) ? t.slice(2) : t);
}
function isNameMatch_(a, b) {
  const A = nameTokens_(a), B = nameTokens_(b);
  if (!A.length || !B.length) return false;
  const setB = {}; B.forEach(t => setB[t] = 1);
  let inter = 0; A.forEach(t => { if (setB[t]) inter++; });
  return inter >= 2 && inter / Math.min(A.length, B.length) >= 0.75;
}
function normDate_(s) {
  s = String(s || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s;
}
// قراءة أعمدة محددة فقط (لتجنب قراءة الصور الكبيرة)
function readCols_(sheet, names) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const n = sheet.getLastRow() - 1;
  const cols = {};
  names.forEach(nm => { const i = headers.indexOf(nm); if (i > -1) cols[nm] = sheet.getRange(2, i + 1, n, 1).getDisplayValues(); });
  const out = [];
  for (let r = 0; r < n; r++) {
    const o = {};
    names.forEach(nm => { o[nm] = cols[nm] ? cols[nm][r][0] : ''; });
    out.push(o);
  }
  return out;
}
function checkDuplicate(type, probe) {
  if (ALLOWED_TYPES.indexOf(type) === -1) return { status: 'error', message: 'نوع غير صالح' };
  probe = probe || {};
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(type);
  const matches = [];
  if (type === 'Weddings') {
    const pd = normDate_(probe.date), pp = normName_(probe.place_name);
    readCols_(sheet, ['groom', 'bride_father', 'date', 'time', 'town', 'place_name', 'status']).forEach(r => {
      const gm = isNameMatch_(r.groom, probe.groom);
      const bf = isNameMatch_(r.bride_father, probe.bride_father);
      const dateSame = !!pd && normDate_(r.date) === pd;
      const placeSame = !!pp && normName_(r.place_name) === pp;
      let level = '';
      if (gm && (dateSame || bf)) level = 'same';
      else if (gm || (dateSame && placeSame && bf)) level = 'similar';
      if (level) matches.push({ level: level, status: r.status, title: r.groom + ' / ' + r.bride_father, date: r.date, time: r.time, place: r.place_name, town: r.town });
    });
  } else {
    const pt = normName_(probe.town);
    readCols_(sheet, ['name', 'town', 'death_date', 'status']).forEach(r => {
      if (isNameMatch_(r.name, probe.name)) {
        matches.push({ level: normName_(r.town) === pt ? 'same' : 'similar', status: r.status, title: r.name, date: r.death_date, town: r.town });
      }
    });
  }
  matches.sort((a, b) => (a.level === 'same' ? 0 : 1) - (b.level === 'same' ? 0 : 1));
  return { status: 'success', matches: matches.slice(0, 5) };
}

// ===== فحص حالة البيانات (للمدير) =====
function diagnose(pass) {
  const auth = verifyAdmin(pass);
  if (!auth.valid) return { status: 'error', message: 'غير مصرح' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const out = {};
  ALLOWED_TYPES.forEach(t => {
    const sh = ss.getSheetByName(t);
    if (!sh || sh.getLastRow() < 1) { out[t] = 'الورقة غير موجودة أو فارغة'; return; }
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const sc = headers.indexOf('status');
    const counts = {};
    if (sc > -1 && sh.getLastRow() > 1) {
      sh.getRange(2, sc + 1, sh.getLastRow() - 1, 1).getDisplayValues().forEach(r => {
        const k = JSON.stringify(String(r[0])); counts[k] = (counts[k] || 0) + 1;
      });
    }
    out[t] = {
      rows: Math.max(0, sh.getLastRow() - 1),
      status_column: sc > -1 ? (sc + 1) : 'غير موجود',
      status_columns_count: headers.filter(h => h === 'status').length,
      status_values: counts,
      headers: headers.join(' | ')
    };
  });
  return { status: 'success', data: out };
}
