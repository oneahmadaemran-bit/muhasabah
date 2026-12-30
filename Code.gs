/**
 * Muhasabah - Google Sheet connection.
 * 1. In your Google Sheet: Extensions > Apps Script. Delete what is there, paste all of this, save.
 * 2. Choose "setup" at the top, press Run, and allow access.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy.
 * 4. Copy the web app link, and the key from the "Connect" tab, into the app's Settings.
 * "Anyone" only lets the app reach this script. Without your key, the script refuses.
 */
var HEAD = ['ID', 'Date', 'Start', 'End', 'Minutes', 'Type', 'Activity', 'Summary', 'What I said', 'Goals', 'Start ms', 'Updated ms', 'Goals data'];

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    props.setProperty('KEY', key);
  }
  props.setProperty('SHEET', ss.getId());

  var log = ss.getSheetByName('Log') || ss.insertSheet('Log');
  log.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  log.setFrozenRows(1);
  log.getRange('B2:B').setNumberFormat('yyyy-mm-dd');
  log.getRange('C2:D').setNumberFormat('hh:mm');
  log.hideColumns(1);
  log.hideColumns(11, 3);
  log.setColumnWidth(8, 300);
  log.setColumnWidth(9, 380);

  var day = ss.getSheetByName('Daily') || ss.insertSheet('Daily');
  day.getRange('A1').setFormula('=QUERY(Log!A1:M,"select B, sum(E) where B is not null group by B pivot F label B \'Minutes per day\'",1)');
  day.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  day.setFrozenRows(1);

  var act = ss.getSheetByName('Activities') || ss.insertSheet('Activities');
  act.getRange('A1').setFormula('=QUERY(Log!A1:M,"select F, G, count(E), avg(E), sum(E) where B is not null group by F, G order by sum(E) desc label count(E) \'Times\', avg(E) \'Average minutes\', sum(E) \'Total minutes\' format avg(E) \'0\'",1)');
  act.setFrozenRows(1);

  var con = ss.getSheetByName('Connect') || ss.insertSheet('Connect');
  con.getRange('A1:B2').setValues([
    ['Key (copy into the app, do not share)', key],
    ['Web app link (paste it here after you deploy)', con.getRange('B2').getValue()]
  ]);
  con.setColumnWidth(1, 320);
  con.setColumnWidth(2, 520);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'remind') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('remind').timeBased().everyMinutes(15).create();
}

function doGet() {
  return ContentService.createTextOutput('Muhasabah is connected. Paste this page\'s link into the app.');
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var q = JSON.parse(e.postData.contents);
    var props = PropertiesService.getScriptProperties();
    if (!q.key || q.key !== props.getProperty('KEY')) return out({ ok: false, error: 'key' });
    if (q.action === 'save') save(q.rows || [], props);
    else if (q.action === 'load') return out({ ok: true, rows: load(), goals: JSON.parse(props.getProperty('GOALS') || '[]') });
    else if (q.action === 'settings') {
      props.setProperty('REMIND', JSON.stringify(q.remind));
      props.setProperty('GOALS', JSON.stringify(q.goals || []));
    }
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function logSheet() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET');
  return SpreadsheetApp.openById(id).getSheetByName('Log');
}

// Text that starts with = + - @ would run as a formula, so mark it as plain text.
function txt(s) {
  s = String(s == null ? '' : s).slice(0, 5000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function save(rows, props) {
  var sh = logSheet();
  var last = sh.getLastRow();
  var ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  var add = [], added = {}, del = [], newest = Number(props.getProperty('LAST') || 0);
  rows.forEach(function (r) {
    var at = ids.indexOf(String(r.id));
    if (r.del) { if (at >= 0) del.push(at + 2); return; }
    newest = Math.max(newest, Number(r.s) + Number(r.min) * 60000);
    var v = [txt(r.id), r.date, r.start, r.end, Number(r.min), txt(r.type), txt(r.act), txt(r.sum), txt(r.raw), txt(r.goals), Number(r.s), Number(r.u), txt(r.g)];
    if (at >= 0) sh.getRange(at + 2, 1, 1, v.length).setValues([v]);
    else if (added[r.id] === undefined) { added[r.id] = add.length; add.push(v); }
    else add[added[r.id]] = v;
  });
  if (add.length) sh.getRange(last + 1, 1, add.length, HEAD.length).setValues(add);
  del.sort(function (a, b) { return b - a; }).forEach(function (n) { sh.deleteRow(n); });
  props.setProperty('LAST', String(newest));
}

function load() {
  var sh = logSheet(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEAD.length).getValues().filter(function (r) { return r[0] && r[10]; }).map(function (r) {
    return { id: String(r[0]), min: Number(r[4]), type: String(r[5]), act: String(r[6]), sum: String(r[7]), raw: String(r[8]), s: Number(r[10]), u: Number(r[11]), g: String(r[12]) };
  });
}

// Runs every 15 minutes. Emails you only when a check-in is due, inside your chosen hours.
function remind() {
  var props = PropertiesService.getScriptProperties();
  var c = JSON.parse(props.getProperty('REMIND') || 'null');
  if (!c || !c.on) return;
  var now = Date.now(), local = new Date(now + c.offset * 60000);
  var hm = Utilities.formatDate(local, 'UTC', 'HH:mm');
  var inside = c.from <= c.to ? (hm >= c.from && hm < c.to) : (hm >= c.from || hm < c.to);
  if (!inside) return;
  var since = Math.max(Number(props.getProperty('LAST') || 0), Number(props.getProperty('SENT') || 0));
  if (now - since < (c.every - 5) * 60000) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'How is your day going?', 'Whenever you are ready, tell me what you have been doing: ' + c.link);
  props.setProperty('SENT', String(now));
}
