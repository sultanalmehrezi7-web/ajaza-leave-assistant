/**
 * ============================================================================
 *  AJAZA — AI-assisted Leave Management System
 *  Code.gs — Google Apps Script server
 * ----------------------------------------------------------------------------
 *  Platform:  Google Sheets (data) + Apps Script (web app + automation)
 *             + Gmail (notifications) + Google Gemini API (AI features)
 *
 *  First-time setup (details in README):
 *   1. Create a new Google Sheet → Extensions → Apps Script.
 *   2. Add three files: Code.gs, Logic.gs and an HTML file named Index.
 *   3. Run  setupSystem  once and accept the permissions.
 *   4. Deploy → New deployment → Web app (Execute as: Me, Access: Anyone).
 *   5. In the Sheet, use the menu  🌴 Ajaza → Set Gemini API key.
 * ============================================================================
 */

var TZ = 'Asia/Dubai';

/* --------------------------- Web app entry --------------------------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Ajaza · Leave Management')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setFaviconUrl('https://fonts.gstatic.com/s/e/notoemoji/latest/1f334/72.png');
}

/** The only function the browser calls (google.script.run.api). */
function api(name, token, payload) {
  var writes = { submit: 1, decide: 1, cancel: 1, reReview: 1 };
  var lock = null;
  if (writes[name]) {                        // stops two people writing at the same moment
    lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return { ok: false, error: 'The system is busy. Please try again.' };
  }
  try {
    return LMS.handle(env_(), name, token, payload);
  } finally {
    if (lock) lock.releaseLock();
  }
}

/* --------------------------- Environment ---------------------------- */
function env_() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  var cache = CacheService.getScriptCache();
  return {
    db: SheetsDB,
    today: function () { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); },
    stamp: function () { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); },
    uuid: function () { return Utilities.getUuid(); },
    sessions: {
      get: function (k) { return cache.get(k); },
      put: function (k, v, sec) { cache.put(k, String(v), sec || 21600); },
      del: function (k) { cache.remove(k); }
    },
    mail: sendMail_,
    ai: key ? callGemini_ : null,
    calendar: addToCalendar_,
    appUrl: function () { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } },
    platform: 'Google Sheets + Apps Script + Gemini'
  };
}

/* --------------------------- Sheets database ------------------------ */
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Spreadsheet not found. Open Apps Script from your Google Sheet and run setupSystem.');
  return ss;
}

var DB_CACHE_ = {};
var SheetsDB = {
  sheet_: function (t) {
    var sh = ss_().getSheetByName(t);
    if (!sh) throw new Error('Missing sheet "' + t + '". Run setupSystem from the Apps Script editor.');
    return sh;
  },
  headers_: function (sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String); },
  all: function (t) {
    if (DB_CACHE_[t]) return DB_CACHE_[t];
    var sh = this.sheet_(t), values = sh.getDataRange().getValues(), headers = values.shift().map(String);
    var rows = [];
    values.forEach(function (r) {
      if (r.join('') === '') return;
      var o = {};
      headers.forEach(function (h, j) { o[h] = norm_(r[j]); });
      rows.push(o);
    });
    DB_CACHE_[t] = rows;
    return rows;
  },
  insert: function (t, obj) {
    var sh = this.sheet_(t), headers = this.headers_(sh);
    var row = headers.map(function (h) { return obj[h] === undefined ? '' : obj[h]; });
    var rng = sh.getRange(sh.getLastRow() + 1, 1, 1, row.length);
    rng.setNumberFormats([row.map(function (v) { return typeof v === 'string' ? '@' : 'General'; })]); // keep dates as text
    rng.setValues([row]);
    delete DB_CACHE_[t];
  },
  update: function (t, idField, id, patch) {
    var sh = this.sheet_(t), headers = this.headers_(sh), col = headers.indexOf(idField);
    var ids = sh.getRange(2, col + 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).toUpperCase() === String(id).toUpperCase()) {
        Object.keys(patch).forEach(function (k) {
          var c = headers.indexOf(k);
          if (c < 0) return;
          var cell = sh.getRange(i + 2, c + 1);
          if (typeof patch[k] === 'string') cell.setNumberFormat('@');
          cell.setValue(patch[k]);
        });
        delete DB_CACHE_[t];
        return true;
      }
    }
    return false;
  }
};

/** Sheets turns dates into Date objects; the app works with text dates. */
function norm_(v) {
  if (v instanceof Date) {
    var hasTime = v.getHours() || v.getMinutes();
    return Utilities.formatDate(v, TZ, hasTime ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  return v;
}

/* --------------------------- Automation services -------------------- */
function sendMail_(m) {
  MailApp.sendEmail({ to: m.to, subject: m.subject, htmlBody: m.html, name: m.name });
}

/** Optional: adds approved leave to a shared Google Calendar (Settings → CALENDAR_ID). */
function addToCalendar_(req, emp, settings) {
  var id = String(settings.CALENDAR_ID || '').trim();
  if (!id) return null;
  var cal = CalendarApp.getCalendarById(id);
  if (!cal) throw new Error('Calendar not found: ' + id);
  var p = function (s) { var a = s.split('-'); return new Date(+a[0], +a[1] - 1, +a[2]); };
  var end = p(req.EndDate); end.setDate(end.getDate() + 1);
  cal.createAllDayEvent('🌴 ' + req.EmployeeName + ' – ' + req.LeaveType, p(req.StartDate), end, { description: req.RequestID });
  return 'Added to the team Google Calendar';
}

/** Calls the Gemini API (generateContent). The API key is stored in Script Properties, never in the Sheet. */
function callGemini_(req) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(req.model) + ':generateContent';
  var res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify(LMS.geminiBody(req))
  });
  var code = res.getResponseCode(), text = res.getContentText();
  if (code !== 200) throw new Error('Gemini HTTP ' + code + ': ' + text.slice(0, 200));
  var json = JSON.parse(text);
  return req.raw ? json : LMS.geminiText(json);   // the agent needs the raw response to read function calls
}

/* --------------------------- Time-driven trigger -------------------- */
/** Runs every morning: emails managers about requests waiting too long. */
function dailyReminders() {
  var r = LMS.reminders(env_());
  Logger.log('Reminders sent to ' + r.managers + ' manager(s) about ' + r.requests + ' request(s).');
  return r;
}

function installReminderTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyReminders').timeBased().everyDays(1).atHour(8).inTimezone(TZ).create();
  ui_('Daily reminder installed', 'Every day at about 8:00 (Dubai time), managers get an email listing requests that have waited 2+ days.');
}

/* --------------------------- Sheet menu ----------------------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🌴 Ajaza')
    .addItem('Open the web app', 'showAppUrl')
    .addSeparator()
    .addItem('Set Gemini API key', 'setGeminiKey')
    .addItem('Test Gemini connection', 'testGemini')
    .addItem('Send my email address all demo emails', 'useMyEmailForDemo')
    .addItem('Set an employee PIN', 'setEmployeePin')
    .addItem('Install daily reminder (automation)', 'installReminderTrigger')
    .addItem('Run reminders now', 'runRemindersNow')
    .addSeparator()
    .addItem('Set up / reset demo data', 'setupSystem')
    .addToUi();
}

function ui_(title, msg) {
  try { SpreadsheetApp.getUi().alert(title, msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { Logger.log(title + ': ' + msg); }
}

function showAppUrl() {
  var url = '';
  try { url = ScriptApp.getService().getUrl(); } catch (e) { }
  if (!url) return ui_('Not deployed yet', 'In Apps Script: Deploy → New deployment → Web app. Execute as: Me. Who has access: Anyone. Then try again.');
  var html = HtmlService.createHtmlOutput('<p style="font-family:Arial">Web app URL:</p><p><a href="' + url + '" target="_blank" style="font-family:Arial">' + url + '</a></p>').setWidth(520).setHeight(140);
  SpreadsheetApp.getUi().showModalDialog(html, 'Ajaza');
}

function setGeminiKey() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Gemini API key', 'Paste your key from Google AI Studio (aistudio.google.com → Get API key). It is stored in Script Properties, not in the Sheet.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var key = r.getResponseText().trim();
  if (!key) PropertiesService.getScriptProperties().deleteProperty('GEMINI_API_KEY');
  else PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', key);
  ui.alert(key ? 'Key saved. Use "Test Gemini connection" to check it.' : 'Key removed. AI features will use the rule engine.');
}

function testGemini() {
  var env = env_();
  if (!env.ai) return ui_('No API key', 'Set the Gemini API key first.');
  var settings = {};
  SheetsDB.all('Settings').forEach(function (r) { settings[r.Key] = r.Value; });
  var models = [settings.GEMINI_MODEL || 'gemini-3.5-flash-lite', 'gemini-3.5-flash-lite', 'gemini-flash-lite-latest', 'gemini-3.5-flash', 'gemini-3.8-flash'].filter(function (m, i, a) { return a.indexOf(m) === i; });
  var errors = [];
  for (var i = 0; i < models.length; i++) {
    try {
      var text = callGemini_({ model: models[i], system: 'Reply with one short friendly sentence.', user: 'Say hello to the Ajaza leave system.' });
      return ui_('Gemini is working ✅', 'Model: ' + models[i] + '\n\n' + text);
    } catch (e) { errors.push(models[i] + ': ' + e.message); }
  }
  ui_('Gemini test failed', errors.join('\n\n'));
}

function useMyEmailForDemo() {
  var me = Session.getEffectiveUser().getEmail();
  SheetsDB.update('Settings', 'Key', 'EMAIL_REDIRECT', { Value: me });
  ui_('Demo email set', 'All notifications will be delivered to ' + me + ' (the subject shows who they were meant for). Clear EMAIL_REDIRECT in the Settings sheet to send real emails.');
}

function setEmployeePin() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('Set PIN', 'Employee ID (e.g. E01):', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var id = a.getResponseText().trim().toUpperCase();
  var b = ui.prompt('Set PIN', 'New 4–8 digit PIN for ' + id + ':', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  var pin = b.getResponseText().trim();
  if (!/^\d{4,8}$/.test(pin)) return ui.alert('The PIN must be 4–8 digits.');
  var ok = SheetsDB.update('Employees', 'EmployeeID', id, { PinHash: LMS.sha256(id + ':' + pin) });
  ui.alert(ok ? 'PIN updated for ' + id + '. Only a SHA-256 hash is stored.' : 'Employee ' + id + ' not found.');
}

function runRemindersNow() {
  var r = dailyReminders();
  ui_('Reminders', 'Sent to ' + r.managers + ' manager(s) about ' + r.requests + ' request(s).');
}

/* --------------------------- Setup ---------------------------------- */
/**
 * Creates all sheets with headers, formatting and demo data.
 * Run it once from the editor (or the 🌴 Ajaza menu). Running it again resets the demo.
 */
function setupSystem() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Run setupSystem from the Apps Script project that belongs to your Google Sheet (Extensions → Apps Script).');
  try {
    var ui = SpreadsheetApp.getUi();
    if (ss.getSheetByName('Requests')) {
      var r = ui.alert('Reset Ajaza?', 'This deletes all Ajaza data in this spreadsheet and loads fresh demo data. Continue?', ui.ButtonSet.YES_NO);
      if (r !== ui.Button.YES) return;
    }
  } catch (e) { /* running from the editor without UI is fine */ }

  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);
  var data = LMS.seed(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
  var order = ['Requests', 'Employees', 'LeaveTypes', 'Holidays', 'Policy', 'Settings', 'AuditLog', 'AILog'];
  var tabColors = { Requests: '#0d5c63', Employees: '#c08a2b', LeaveTypes: '#c08a2b', Holidays: '#c08a2b', Policy: '#7c3aed', Settings: '#5b6470', AuditLog: '#9aa3ad', AILog: '#9aa3ad' };

  order.forEach(function (name, idx) {
    var headers = LMS.TABLES[name];
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clear(); sh.clearConditionalFormatRules();
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#0d5c63').setFontColor('#ffffff');
    var rows = (data[name] || []).map(function (o) { return headers.map(function (h) { return o[h] === undefined ? '' : o[h]; }); });
    if (rows.length) {
      var rng = sh.getRange(2, 1, rows.length, headers.length);
      rng.setNumberFormats(rows.map(function (r) { return r.map(function (v) { return typeof v === 'string' ? '@' : 'General'; }); }));
      rng.setValues(rows);
    }
    sh.setFrozenRows(1);
    sh.setTabColor(tabColors[name]);
    ss.setActiveSheet(sh); ss.moveActiveSheet(idx + 1);
    try { sh.autoResizeColumns(1, headers.length); } catch (e) { }
  });

  // Requests: colour-coded status + dropdown
  var req = ss.getSheetByName('Requests'), H = LMS.TABLES.Requests, statusCol = H.indexOf('Status') + 1;
  var statusRange = req.getRange(2, statusCol, 1000, 1);
  var rule = function (txt, bg, fg) { return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(txt).setBackground(bg).setFontColor(fg).setRanges([statusRange]).build(); };
  req.setConditionalFormatRules([rule('Pending', '#fdf3dc', '#8a5a00'), rule('Approved', '#e3f4ea', '#1c7c54'), rule('Rejected', '#fde8e8', '#9b2c2c'), rule('Cancelled', '#eef0f2', '#5b6470')]);
  statusRange.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Pending', 'Approved', 'Rejected', 'Cancelled']).build());
  req.setColumnWidth(H.indexOf('Reason') + 1, 240); req.setColumnWidth(H.indexOf('AISummary') + 1, 360);
  var emp = ss.getSheetByName('Employees');
  emp.getRange(2, LMS.TABLES.Employees.indexOf('Role') + 1, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Employee', 'Manager', 'HR']).build());
  ss.getSheetByName('Policy').setColumnWidth(3, 700).getRange('C:C').setWrap(true);
  ss.getSheetByName('Settings').setColumnWidth(2, 260);

  ['Sheet1', 'Sheet 1'].forEach(function (n) { var s = ss.getSheetByName(n); if (s && ss.getSheets().length > 1) ss.deleteSheet(s); });
  ss.setActiveSheet(req);

  // Demo emails go to the person who set the system up.
  try { SheetsDB.update('Settings', 'Key', 'EMAIL_REDIRECT', { Value: Session.getEffectiveUser().getEmail() }); } catch (e) { }
  DB_CACHE_ = {};
  ui_('Ajaza is ready ✅', 'Sheets and demo data created.\n\nNext: Deploy → New deployment → Web app (Execute as: Me, Access: Anyone).\nDemo sign-in: any employee ID (e.g. E03, M01, H01) with PIN 1234.\n\nAll demo emails go to your own address (Settings → EMAIL_REDIRECT).');
}
