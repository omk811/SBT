/** نظام رصد السلوكيات ومتابعة التحصيل — الأستاذ خليل البلوشي */
const SBT_HEADERS = ['المعرف', 'التاريخ', 'الطالب', 'الشعبة', 'نوع التقرير', 'السلوكيات', 'الملاحظات', 'الإجراء', 'وقت الحفظ', 'آخر تحديث'];
const SBT_STUDENTS_HEADERS = ['الشعبة', 'اسم الطالب', 'رقم ولي الأمر'];
const SBT_MAX_AUTH_FAILURES = 10;
const SBT_AUTH_LOCK_SECONDS = 600;

function doGet() {
  return output_({
    success: true,
    message: 'نظام رصد السلوكيات — الأستاذ خليل البلوشي. العمليات تتطلب رمز الدخول.'
  });
}

function doPost(e) {
  let lock;
  try {
    const p = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    verifyAccessCode_(p.accessCode);

    if (!['list', 'create', 'update', 'delete', 'students'].includes(p.action)) {
      throw new Error('عملية غير مدعومة');
    }

    if (p.action === 'students') {
      return output_(readStudents_());
    }

    lock = LockService.getScriptLock();
    lock.waitLock(20000);

    const sheet = sheet_();
    const rows = sheet.getDataRange().getValues();
    if (!rows.length || rows[0].join('|') !== SBT_HEADERS.join('|')) {
      throw new Error('شغّل migrateLegacySheet أو setupSystem قبل استخدام النظام');
    }

    if (p.action === 'list') {
      return output_({
        success: true,
        records: rows.slice(1).filter(r => r[0]).map(record_)
      });
    }

    if (p.action === 'create') {
      const record = validate_(p);
      const now = new Date().toISOString();
      record.id = Utilities.getUuid();
      record.timestamp = now;
      record.updatedAt = now;
      sheet.appendRow(values_(record));
      SpreadsheetApp.flush();
      return output_({ success: true, id: record.id, record });
    }

    const index = rows.findIndex((r, i) => i > 0 && String(r[0]) === String(p.id));
    if (index < 1) throw new Error('لم يتم العثور على التقرير');

    if (p.action === 'delete') {
      sheet.deleteRow(index + 1);
      SpreadsheetApp.flush();
      return output_({ success: true });
    }

    const old = record_(rows[index]);
    const next = validate_({ ...old, ...p });
    next.id = old.id;
    next.timestamp = old.timestamp;
    next.updatedAt = new Date().toISOString();
    sheet.getRange(index + 1, 1, 1, 10).setValues([values_(next)]);
    SpreadsheetApp.flush();
    return output_({ success: true, record: next });
  } catch (error) {
    return output_({ success: false, error: String(error.message || error) });
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function verifyAccessCode_(provided) {
  const cache = CacheService.getScriptCache();
  const failKey = 'sbt_auth_failures';
  const failures = Number(cache.get(failKey) || 0);
  if (failures >= SBT_MAX_AUTH_FAILURES) {
    throw new Error('تم تعليق الدخول مؤقتاً لكثرة المحاولات الخاطئة؛ حاول بعد 10 دقائق');
  }

  const configured = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE');
  if (!configured || String(provided || '') !== configured) {
    cache.put(failKey, String(failures + 1), SBT_AUTH_LOCK_SECONDS);
    throw new Error('رمز الدخول غير صحيح أو لم يتم إعداد الخادم');
  }

  if (failures > 0) cache.remove(failKey);
}

function output_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const b = SpreadsheetApp.getActiveSpreadsheet();
  if (!b) throw new Error('أضف SPREADSHEET_ID في خصائص النص البرمجي');
  return b;
}

function sheet_() {
  const b = book_();
  const name = PropertiesService.getScriptProperties().getProperty('SHEET_NAME') || 'SBT_Reports';
  const s = b.getSheetByName(name);
  if (!s) throw new Error('شغّل setupSystem أولاً');
  return s;
}

function setupSystem() {
  const b = book_();
  const name = PropertiesService.getScriptProperties().getProperty('SHEET_NAME') || 'SBT_Reports';
  let s = b.getSheetByName(name);
  if (!s) s = b.insertSheet(name);
  if (s.getLastRow() === 0) {
    s.appendRow(SBT_HEADERS);
    s.setFrozenRows(1);
  }
  return 'تم إعداد ورقة التقارير';
}

function setupStudentsSheet() {
  const b = book_();
  const name = PropertiesService.getScriptProperties().getProperty('STUDENTS_SHEET_NAME') || 'SBT_Students';
  let s = b.getSheetByName(name);
  if (!s) s = b.insertSheet(name);
  if (s.getLastRow() === 0) {
    s.appendRow(SBT_STUDENTS_HEADERS);
    s.setFrozenRows(1);
  }
  return 'تم إعداد ورقة الطلبة بنجاح؛ يمكنك الآن تعبئة الشعب وأسماء الطلبة وأرقام أولياء الأمور';
}

function readStudents_() {
  const b = book_();
  const name = PropertiesService.getScriptProperties().getProperty('STUDENTS_SHEET_NAME') || 'SBT_Students';
  const s = b.getSheetByName(name);
  if (!s || s.getLastRow() <= 1) {
    return { success: true, configured: false, students: {} };
  }

  const rows = s.getDataRange().getValues();
  const headers = rows.shift().map(h => String(h || '').trim());
  const classIdx = headers.findIndex(h => ['الشعبة', 'الصف', 'className', 'class'].includes(h));
  const nameIdx = headers.findIndex(h => ['اسم الطالب', 'الطالب', 'studentName', 'name'].includes(h));
  const phoneIdx = headers.findIndex(h => ['رقم ولي الأمر', 'رقم الهاتف', 'الهاتف', 'واتساب', 'phone'].includes(h));

  if (classIdx < 0 || nameIdx < 0) {
    return { success: true, configured: false, students: {} };
  }

  const grouped = {};
  rows.forEach(row => {
    const className = String(row[classIdx] || '').trim();
    const studentName = String(row[nameIdx] || '').trim();
    const phone = phoneIdx >= 0 ? String(row[phoneIdx] || '').replace(/[^\d]/g, '') : '';
    if (!className || !studentName) return;
    if (!grouped[className]) grouped[className] = [];
    grouped[className].push({ name: studentName, phone });
  });

  const hasAny = Object.keys(grouped).length > 0;
  return { success: true, configured: hasAny, students: grouped };
}

function date_(v) {
  return v instanceof Date
    ? Utilities.formatDate(v, 'Asia/Muscat', 'yyyy-MM-dd')
    : String(v || '').slice(0, 10);
}

function record_(r) {
  let behaviors;
  try {
    behaviors = JSON.parse(r[5]);
  } catch (_) {
    behaviors = String(r[5] || '').split(/\n|،/).filter(Boolean);
  }
  const rawType = String(r[4] || '').trim();
  const reportType = rawType === 'تحصيلي' ? 'academic' : (r[4] === true || rawType === 'true' || rawType === 'إيجابي') ? 'positive' : 'negative';
  return {
    id: String(r[0]),
    date: date_(r[1]),
    studentName: String(r[2]),
    className: String(r[3]),
    reportType,
    isPositive: reportType === 'positive',
    behaviors: Array.isArray(behaviors) ? behaviors : [],
    notes: String(r[6] || ''),
    actionTaken: String(r[7] || ''),
    timestamp: r[8] instanceof Date ? r[8].toISOString() : String(r[8] || ''),
    updatedAt: r[9] instanceof Date ? r[9].toISOString() : String(r[9] || '')
  };
}

function validate_(p) {
  const text = (v, max) => {
    const s = String(v || '').trim();
    if (s.length > max) throw new Error('تجاوز طول الحقل المسموح');
    return s;
  };
  const reportType = p.reportType === 'academic'
    ? 'academic'
    : (p.reportType === 'positive' || p.isPositive === true)
      ? 'positive'
      : 'negative';

  const r = {
    ...p,
    studentName: text(p.studentName, 200),
    className: text(p.className, 60),
    date: text(p.date, 10),
    notes: text(p.notes, 4000),
    actionTaken: text(p.actionTaken, 4000),
    reportType,
    isPositive: reportType === 'positive'
  };

  if (
    !r.studentName ||
    !r.className ||
    !/^\d{4}-\d{2}-\d{2}$/.test(r.date) ||
    !Array.isArray(p.behaviors) ||
    !p.behaviors.length ||
    p.behaviors.length > 60
  ) {
    throw new Error('بيانات التقرير غير مكتملة');
  }

  r.behaviors = p.behaviors.map(b => text(b, 400));
  if (r.behaviors.some(b => !b)) throw new Error('سلوك فارغ');
  return r;
}

function safe_(v) {
  const s = String(v ?? '');
  return /^[=+@-]/.test(s) ? "'" + s : s;
}

function values_(r) {
  const typeLabel = r.reportType === 'academic' ? 'تحصيلي' : r.isPositive ? 'إيجابي' : 'سلبي';
  return [
    r.id,
    r.date,
    r.studentName,
    r.className,
    typeLabel,
    JSON.stringify(r.behaviors),
    r.notes,
    r.actionTaken,
    r.timestamp,
    r.updatedAt
  ].map(safe_);
}

/** ترحيل ورقة قديمة محددة صراحةً دون تعديلها. لا تُستخدم الورقة النشطة. */
function migrateLegacySheet() {
  const props = PropertiesService.getScriptProperties();
  const name = props.getProperty('LEGACY_SHEET_NAME');
  if (!name) throw new Error('أضف LEGACY_SHEET_NAME باسم ورقة البيانات القديمة');

  const b = book_();
  const source = b.getSheetByName(name);
  if (!source) throw new Error('الورقة القديمة غير موجودة');

  setupSystem();
  const target = sheet_();
  if (source.getSheetId() === target.getSheetId()) throw new Error('يجب اختلاف ورقة المصدر عن الوجهة');
  if (target.getLastRow() > 1) throw new Error('الوجهة تحتوي سجلات؛ أوقف الترحيل لمنع التكرار');

  const rows = source.getDataRange().getValues();
  const headers = rows.shift().map(String);
  const aliases = {
    id: ['id', 'المعرف'],
    date: ['date', 'التاريخ'],
    studentName: ['studentName', 'اسم الطالب', 'الطالب'],
    className: ['className', 'الشعبة', 'الصف'],
    isPositive: ['isPositive', 'نوع التقرير', 'نوع السلوك'],
    behaviors: ['behaviors', 'السلوكيات'],
    notes: ['notes', 'الملاحظات'],
    actionTaken: ['actionTaken', 'action', 'الإجراء', 'الإجراء المتخذ'],
    timestamp: ['timestamp', 'وقت الحفظ', 'الطابع الزمني']
  };

  const positions = {};
  Object.keys(aliases).forEach(k => {
    positions[k] = headers.findIndex(h => aliases[k].includes(h.trim()));
  });

  if (['date', 'studentName', 'className', 'behaviors'].some(k => positions[k] < 0)) {
    throw new Error('عناوين الورقة القديمة غير معروفة؛ لا توجد تغييرات على البيانات');
  }

  const records = rows.filter(r => r.some(v => v !== '')).map(row => {
    const p = {};
    Object.keys(positions).forEach(k => {
      p[k] = positions[k] < 0 ? '' : row[positions[k]];
    });
    p.date = date_(p.date);
    const rawType = String(p.isPositive || '').trim();
    if (rawType === 'تحصيلي') {
      p.reportType = 'academic';
      p.isPositive = false;
    } else {
      p.isPositive = p.isPositive === true || rawType === 'true' || rawType === 'إيجابي';
      p.reportType = p.isPositive ? 'positive' : 'negative';
    }
    try {
      p.behaviors = JSON.parse(p.behaviors);
    } catch (_) {
      p.behaviors = String(p.behaviors).split(/\n|،/).filter(Boolean);
    }
    const r = validate_(p);
    r.id = Utilities.getUuid();
    r.timestamp = p.timestamp instanceof Date ? p.timestamp.toISOString() : String(p.timestamp || new Date().toISOString());
    r.updatedAt = new Date().toISOString();
    return values_(r);
  });

  if (records.length) target.getRange(2, 1, records.length, 10).setValues(records);
  return 'تم نسخ ' + records.length + ' تقريرًا مع الحفاظ على الورقة القديمة';
}
