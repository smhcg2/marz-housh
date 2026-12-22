/**
 * بک‌اند «مرز هوش» — Google Apps Script
 * -----------------------------------------
 * داده‌های ارسالی از بازی را در یک گوگل‌شیت (که قابل دانلود به صورت Excel است)
 * ذخیره می‌کند.
 *
 * راه‌اندازی:
 * 1) یک گوگل‌شیت جدید بسازید (اسم مثلاً: مرز هوش - نتایج).
 * 2) از منو: Extensions → Apps Script
 * 3) این کد را کامل جایگزین کنید و Save کنید.
 * 4) Deploy → New deployment → نوع: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5) آدرس (URL) ساخته‌شده را کپی کنید و در index.html در
 *    BACKEND_CONFIG.apiUrl قرار دهید.
 */

// ============================================================
// توابع کمکی
// ============================================================

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('نتایج');
  if (!sheet) {
    sheet = ss.insertSheet('نتایج');
  }
  return sheet;
}

var HEADERS = [
  'زمان ثبت', 'شناسه جلسه', 'نسخه اپ',
  'جنسیت', 'سن', 'شهر', 'شغل',
  'درصد استفاده مفید', 'درصد فرماندهی و تولید',
  'محور سلامت (0-8)', 'محور مالکیت فکر (0-8)', 'محور تولیدکنندگی (0-8)',
  'طبقه هرم', 'مدت (ثانیه)',
  'وابستگی عاطفی (0-18)', 'درصد سلامت مرز عاطفی',
  'نوع دستگاه',
  'q1', 'q2', 'q3', 'q4', 'q5', 'q6', 'q7', 'q8', 'q9', 'q10', 'q11', 'q12',
  'e1', 'e2', 'e3', 'e4', 'e5', 'e6', 'e7', 'e8', 'e9',
  'دوره فنی', 'T5 ابزار و محصول', 'T4 سیستم و ایجنت', 'T3 داده و ارزیابی', 'T2 مدل پایه', 'T1 سخت‌افزار'
];

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  }
}

function flatten_(payload) {
  var d = payload.demographics || {};
  var s = payload.scores || {};
  var ra = payload.raw_answers || {};
  var main = ra.main || {};
  var emo = ra.emotional || {};
  var tc = ra.tech_checks || {};
  var techBranch = ra.tech_branch_used;

  var row = [
    payload.submitted_at || new Date().toISOString(),
    payload.session_id || '',
    payload.app_version || '',
    d.gender || '',
    d.age != null ? d.age : '',
    d.city || '',
    d.occupation || '',
    s.useful_health_pct != null ? s.useful_health_pct : '',
    s.command_production_pct != null ? s.command_production_pct : '',
    s.health_axis_0_8 != null ? s.health_axis_0_8 : '',
    s.thinking_ownership_0_8 != null ? s.thinking_ownership_0_8 : '',
    s.production_base_0_8 != null ? s.production_base_0_8 : '',
    s.pyramid_level != null ? s.pyramid_level : '',
    payload.duration_seconds || '',
    s.emotional_dependency_0_18 != null ? s.emotional_dependency_0_18 : '',
    s.emotional_boundary_health_pct != null ? s.emotional_boundary_health_pct : '',
    payload.device_type || ''
  ];

  for (var i = 1; i <= 12; i++) {
    row.push(main['q' + i] != null ? main['q' + i] : '');
  }
  for (var j = 1; j <= 9; j++) {
    row.push(emo['e' + j] != null ? emo['e' + j] : '');
  }
  row.push(techBranch === true ? 'بله' : (techBranch === false ? 'خیر' : ''));
  row.push(tc.tier5 ? '✅' : '');
  row.push(tc.tier4 ? '✅' : '');
  row.push(tc.tier3 ? '✅' : '');
  row.push(tc.tier2 ? '✅' : '');
  row.push(tc.tier1 ? '✅' : '');

  return row;
}

// ============================================================
// دریافت داده از بازی
// ============================================================

function doPost(e) {
  try {
    var raw = '';
    if (e && e.postData && e.postData.contents) {
      raw = e.postData.contents;
    } else if (e && e.parameter) {
      raw = e.parameter.payload || '';
    }

    var payload = {};
    try {
      payload = JSON.parse(raw);
    } catch (err) {
      payload = JSON.parse(decodeURIComponent(raw));
    }

    // تله ربات: اگر پر شده بود، بی‌صدا رد کن
    if (payload.hp_field) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, reason: 'bot' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var sheet = getOrCreateSheet_();
    ensureHeaders_(sheet);

    var row = flatten_(payload);
    sheet.appendRow(row);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return ContentService.createTextOutput('مرز هوش — بک‌اند فعال است ✅')
    .setMimeType(ContentService.MimeType.TEXT);
}
