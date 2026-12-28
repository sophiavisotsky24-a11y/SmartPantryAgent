/**
 * SmartPantryAgent — גשר השרת בין האתר לבין הגיליון SmartPantry_DB.
 *
 * הסקריפט מחובר לגיליון עצמו (Extensions > Apps Script), ולכן אין בקוד מזהה גיליון.
 * סודות נשמרים ב-Script Properties בלבד: ACCESS_CODE, GEMINI_API_KEY, GEMINI_MODEL.
 */

var TIMEZONE = 'Asia/Jerusalem';
var NEAR_EXPIRY_DAYS = 2;
var MAX_FAILED_CODES = 20;
var FAILED_CODES_WINDOW_SECONDS = 600;

var SCHEMA = {
  Inventory: ['barcode', 'product_name', 'category', 'quantity', 'unit', 'min_threshold',
    'expiry_date', 'status', 'approval_state'],
  PriceCatalog: ['barcode', 'product_name', 'department', 'shufersal_price',
    'rami_levy_price', 'victory_price'],
  ShoppingList: ['item_id', 'barcode', 'product_name', 'department', 'quantity', 'supermarket',
    'unit_price', 'total_price', 'source', 'status', 'created_at'],
  AgentLog: ['timestamp', 'run_id', 'trigger', 'route', 'skill_loaded', 'barcode',
    'product_name', 'action', 'result', 'error'],
  Settings: ['key', 'value']
};

var DEFAULT_SETTINGS = [
  ['preferred_supermarket', 'שופרסל'],
  ['weekly_budget', 400],
  ['last_daily_run', '']
];

/* ---------- נקודות כניסה ---------- */

/** קריאה בלבד. הנתונים סינתטיים ולכן הקריאה פתוחה ללא קוד גישה. */
function doGet(e) {
  return respond_(function () {
    var action = (e && e.parameter && e.parameter.action) || 'inventory';
    if (action === 'inventory') return getInventory_();
    throw clientError_('פעולה לא מוכרת');
  });
}

/** כל פעולה ב-POST דורשת קוד גישה. הגוף נשלח כ-text/plain כדי להימנע מ-preflight. */
function doPost(e) {
  return respond_(function () {
    var body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (err) {
      throw clientError_('בקשה לא תקינה');
    }
    if (!body || typeof body !== 'object') throw clientError_('בקשה לא תקינה');
    requireAccessCode_(body.code);
    if (body.action === 'verifyCode') return { verified: true };
    throw clientError_('פעולה לא מוכרת');
  });
}

/* ---------- הקמה חד-פעמית (מריצים ידנית מהעורך) ---------- */

/**
 * מוסיפה עמודות ולשוניות חסרות. אינה מוחקת ואינה דורסת שורות קיימות.
 * לפני כל שינוי נוצר גיבוי של הלשוניות הקיימות, ובסוף מאומת שהנתונים לא השתנו.
 */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var existing = ['Inventory', 'PriceCatalog', 'ShoppingList'];

  existing.forEach(function (name) {
    if (!ss.getSheetByName(name)) throw new Error('הלשונית ' + name + ' לא נמצאה. לא בוצע שינוי.');
  });

  var before = {};
  existing.forEach(function (name) { before[name] = dataSnapshot_(ss.getSheetByName(name)); });

  var needsChange = existing.some(function (name) {
    return missingColumns_(ss.getSheetByName(name), SCHEMA[name]).length > 0;
  });
  if (needsChange) backupSheets_(ss, existing);

  existing.forEach(function (name) { addMissingColumns_(ss.getSheetByName(name), SCHEMA[name]); });

  ['AgentLog', 'Settings'].forEach(function (name) {
    if (ss.getSheetByName(name)) {
      addMissingColumns_(ss.getSheetByName(name), SCHEMA[name]);
      return;
    }
    var sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]);
    sheet.setFrozenRows(1);
    if (name === 'Settings') {
      sheet.getRange(2, 1, DEFAULT_SETTINGS.length, 2).setValues(DEFAULT_SETTINGS);
    }
  });

  SpreadsheetApp.flush();
  existing.forEach(function (name) {
    if (dataSnapshot_(ss.getSheetByName(name), before[name].headers).json !== before[name].json) {
      throw new Error('הנתונים בלשונית ' + name + ' השתנו. יש לשחזר מהגיבוי.');
    }
  });

  var summary = existing.map(function (name) {
    return name + ': ' + before[name].rows + ' שורות נתונים';
  }).join(', ');
  console.log('ההקמה הושלמה והנתונים אומתו. ' + summary);
  return summary;
}

function backupSheets_(ss, names) {
  var stamp = Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMdd_HHmmss');
  names.forEach(function (name) {
    ss.getSheetByName(name).copyTo(ss).setName('backup_' + stamp + '_' + name);
  });
}

function headers_(sheet) {
  var width = sheet.getLastColumn();
  if (width === 0) return [];
  return sheet.getRange(1, 1, 1, width).getValues()[0].map(function (h) {
    return String(h).trim();
  });
}

function missingColumns_(sheet, wanted) {
  var current = headers_(sheet);
  return wanted.filter(function (name) { return current.indexOf(name) === -1; });
}

/** מוסיפה את העמודות החסרות אחרי העמודה האחרונה. הקוד קורא לפי שם כותרת, לא לפי מיקום. */
function addMissingColumns_(sheet, wanted) {
  var missing = missingColumns_(sheet, wanted);
  if (missing.length === 0) return;
  var start = sheet.getLastColumn() + 1;
  var shortage = start + missing.length - 1 - sheet.getMaxColumns();
  if (shortage > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), shortage);
  sheet.getRange(1, start, 1, missing.length).setValues([missing]);
}

function dataSnapshot_(sheet, onlyHeaders) {
  var headers = onlyHeaders || headers_(sheet);
  var rows = Math.max(sheet.getLastRow() - 1, 0);
  var values = rows && headers.length
    ? sheet.getRange(2, 1, rows, headers.length).getValues() : [];
  return { headers: headers, rows: rows, json: JSON.stringify(values) };
}

/* ---------- מלאי ---------- */

function getInventory_() {
  var today = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetTimezone = ss.getSpreadsheetTimeZone();
  var items = readRows_(ss, 'Inventory').filter(function (row) {
    return String(row.barcode).trim() !== '';
  }).map(function (row) {
    var expiry = toIsoDate_(row.expiry_date, sheetTimezone);
    var days = expiry ? daysBetween_(today, expiry) : null;
    var quantity = toNumber_(row.quantity);
    var threshold = toNumber_(row.min_threshold);
    return {
      barcode: String(row.barcode).trim(),
      product_name: String(row.product_name),
      category: String(row.category),
      quantity: quantity,
      unit: String(row.unit),
      min_threshold: threshold,
      expiry_date: expiry,
      days_to_expiry: days,
      expiry_status: expiryStatus_(days),
      stock_status: stockStatus_(quantity, threshold),
      approval_state: String(row.approval_state || '')
    };
  });
  return { today: today, items: items };
}

function readRows_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('missing sheet ' + name);
  var values = sheet.getDataRange().getValues();
  var headers = values.shift().map(function (h) { return String(h).trim(); });
  return values.map(function (line) {
    var row = {};
    headers.forEach(function (header, i) { if (header) row[header] = line[i]; });
    return row;
  });
}

/** פחות מ-0 = פג תוקף; 0–2 = עומד לפוג; מעל 2 = תקין. */
function expiryStatus_(days) {
  if (days === null) return 'unknown';
  if (days < 0) return 'expired';
  if (days <= NEAR_EXPIRY_DAYS) return 'near';
  return 'ok';
}

function stockStatus_(quantity, threshold) {
  if (quantity === null) return 'unknown';
  if (quantity <= 0) return 'out';
  if (threshold !== null && quantity < threshold) return 'low';
  return 'ok';
}

function toNumber_(value) {
  if (value === '' || value === null || value === undefined) return null;
  var number = Number(value);
  return isNaN(number) ? null : number;
}

/** מקבלת תאריך אמיתי, yyyy-mm-dd או dd/mm/yyyy. מחזירה yyyy-mm-dd או null. */
function toIsoDate_(value, sheetTimezone) {
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return isNaN(value.getTime()) ? null : Utilities.formatDate(value, sheetTimezone, 'yyyy-MM-dd');
  }
  var text = String(value || '').trim();
  var y, m, d;
  var match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (match) {
    y = +match[1]; m = +match[2]; d = +match[3];
  } else {
    match = text.match(/^(\d{1,2})[\/.](\d{1,2})[\/.](\d{4})$/);
    if (!match) return null;
    d = +match[1]; m = +match[2]; y = +match[3];
  }
  var date = new Date(Date.UTC(y, m - 1, d));
  if (date.getUTCMonth() !== m - 1 || date.getUTCDate() !== d) return null;
  return date.toISOString().slice(0, 10);
}

function daysBetween_(fromIso, toIso) {
  return Math.round((Date.parse(toIso + 'T00:00:00Z') - Date.parse(fromIso + 'T00:00:00Z')) / 86400000);
}

/* ---------- אבטחה ותשובות ---------- */

/** נכשלת סגור: ללא ACCESS_CODE מוגדר אף קוד אינו מתקבל. */
function requireAccessCode_(code) {
  var expected = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE');
  if (!expected) throw clientError_('קוד הגישה עדיין לא הוגדר בשרת');

  var cache = CacheService.getScriptCache();
  var failures = Number(cache.get('failed_codes') || 0);
  if (failures >= MAX_FAILED_CODES) throw clientError_('יותר מדי ניסיונות. יש לנסות שוב בעוד 10 דקות');

  if (typeof code !== 'string' || code !== expected) {
    cache.put('failed_codes', String(failures + 1), FAILED_CODES_WINDOW_SECONDS);
    throw clientError_('קוד הגישה שגוי');
  }
}

/** שגיאה שמותר להציג למשתמשת. כל שגיאה אחרת נרשמת בשרת ומוחזרת כהודעה כללית. */
function clientError_(message) {
  var error = new Error(message);
  error.isClientError = true;
  return error;
}

function respond_(handler) {
  var payload;
  try {
    payload = { ok: true, data: handler() };
  } catch (err) {
    if (!err.isClientError) console.error(err);
    payload = { ok: false, error: err.isClientError ? err.message : 'שגיאה בשרת. הפעולה לא בוצעה' };
  }
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
