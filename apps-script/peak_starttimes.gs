// ===== START TIMES (SmartSuite "Daily Start Time Text" -> Google Sheets "START TIMES" tab) =====
// Add to the same Apps Script project as the EOS / Schedule add-ons (needs ssFetch_, ssList_, dateOf_, json_ and the
// Script property SMARTSUITE_TOKEN). One line must be added to that project's doGet (see ROUTE below).
// Routes:  ?action=starttimes&days=14       pull from SmartSuite (dates from N days ago on, incl. upcoming), save to the Sheet, return rows
//          ?action=starttimessheet&days=14  read the saved rows from the Sheet only (fast, no SmartSuite call)
// ROUTE (add near the other routes in doGet, after the token check):
//   if (p.action === 'starttimes' || p.action === 'starttimessheet') return startTimesRoute_(p);
// Trigger: run installStartTimesTrigger() once; it refreshes the last 14 days every 30 minutes.
// Optional Script properties: EOS_SHEET_ID (default: the uAttend W.E. Report Sheet), ST_TABLE.
var ST_TABLE_ = '657c51a40ce31e465acf8eeb';
var ST_SHEET_DEFAULT_ = '1ZBeXa_IoMUi1nqtZLqGj7u9uacQ-5LOOBhT1uSzvWEU';
var ST_HEAD_ = ['DATE', 'SITE #', 'SITE', 'SHIFT', 'DEPARTMENT', 'POSITION', 'START TIME', 'START TIME ET', 'STATUS', 'TOTAL TEXTED',
  'TIME SENT OUT', 'START TO SEND', 'START TO END', 'VERIFIED', 'NOTES', 'RECORD ID', 'PULLED AT'];
var ST_F_ = {date: 's75ebcf413', start: 's972bd6f9f', et: 's8t3pv1l', sent: 's2276540aa', texted: 's6266064b0', shift: 'sca5961835',
  dept: 'sb4oesqp', pos: 'scz7r2ub', status: 'status', verified: 's0b491390b', notes: 'sf833ab8b9', toSend: 's6fedf8799', toEnd: 'slbfqd02'};
var ST_STATUS_ = {backlog: 'Backlog', in_progress: 'Not Ready', ready_for_review: 'Ready to Send', complete: 'Complete', Z1pTK: 'Cancelled', kwcG2: 'Time Changed'};

function stTable_() { return PropertiesService.getScriptProperties().getProperty('ST_TABLE') || ST_TABLE_; }
function stChoices_() {
  var t = ssFetch_('applications/' + stTable_() + '/'), m = {};
  (t.structure || []).forEach(function(f) {
    if (f.params && Array.isArray(f.params.choices)) { var o = m[f.slug] = {}; f.params.choices.forEach(function(c) { o[c.value] = String(c.label).trim(); }); }
  });
  return m;
}
function stTime_(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'object') v = v.value || v.time || '';
  var m = String(v).match(/(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}
function stRow_(x, ch, stamp) {
  var ds = dateOf_(x[ST_F_.date]); if (!ds) return null;
  var lab = function(f) {
    var v = x[ST_F_[f]]; if (v == null || v === '') return '';
    var map = ch[ST_F_[f]] || {};
    if (Array.isArray(v)) return v.map(function(i) { return map[i] || String(i); }).join(', ');
    if (typeof v === 'object') v = v.value;
    return map[v] || String(v);
  };
  var st = x[ST_F_.status]; if (st && typeof st === 'object') st = st.value;
  var t = String(x.title || ''), m = t.match(/Site\s+([\d.]+)/);
  var texted = x[ST_F_.texted];
  var yn = x[ST_F_.verified];
  return [ds, m ? m[1] : '', t, lab('shift'), lab('dept'), String(x[ST_F_.pos] || ''), stTime_(x[ST_F_.start]), stTime_(x[ST_F_.et]),
    ST_STATUS_[st] || String(st || ''), texted === '' || texted == null || isNaN(Number(texted)) ? '' : Number(texted),
    stTime_(x[ST_F_.sent]), stTime_(x[ST_F_.toSend]), stTime_(x[ST_F_.toEnd]), (yn === true || yn === 'true' || yn === 'Yes') ? 'Yes' : 'No',
    String(x[ST_F_.notes] || ''), x.id || '', stamp];
}
function stSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('EOS_SHEET_ID') || ST_SHEET_DEFAULT_;
  var ss = SpreadsheetApp.openById(id), sh = ss.getSheetByName('START TIMES');
  if (!sh) { sh = ss.insertSheet('START TIMES'); sh.getRange(1, 1, 1, ST_HEAD_.length).setValues([ST_HEAD_]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function stSince_(days) {
  var d = new Date(); d.setDate(d.getDate() - Math.max(0, Number(days) || 14));
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
// pull from SmartSuite and save: rows from the cut-off date on are REPLACED (no duplicates), older rows in the Sheet are kept
function stPull_(days) {
  var since = stSince_(days), ch = stChoices_(), stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  var rows = ssList_(stTable_(), ST_F_.date, since, function(x) { return stRow_(x, ch, stamp); }).filter(function(r) { return r; });
  rows.sort(function(a, b) {
    return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : (parseFloat(a[1]) || 9999) - (parseFloat(b[1]) || 9999) || String(a[6]).localeCompare(String(b[6]));
  });
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = stSheet_(), last = sh.getLastRow(), keep = [];
    if (last > 1) keep = sh.getRange(2, 1, last - 1, ST_HEAD_.length).getDisplayValues().filter(function(r) { return r[0] && r[0] < since; });
    var all = keep.concat(rows);
    if (last > 1) sh.getRange(2, 1, last - 1, ST_HEAD_.length).clearContent();
    sh.getRange(1, 1, 1, ST_HEAD_.length).setValues([ST_HEAD_]).setFontWeight('bold');
    if (all.length) {
      sh.getRange(2, 1, all.length, ST_HEAD_.length).setNumberFormat('@');
      sh.getRange(2, 1, all.length, ST_HEAD_.length).setValues(all);
    }
    sh.getRange(1, ST_HEAD_.length + 2).setValue('Last pull: ' + stamp + ' · since ' + since + ' · ' + rows.length + ' rows (' + all.length + ' in tab)');
  } finally { lock.releaseLock(); }
  return {head: ST_HEAD_, rows: rows, since: since, pulled: stamp, total: rows.length};
}
function stRead_(days) {
  var since = stSince_(days), sh = stSheet_(), last = sh.getLastRow();
  var rows = last > 1 ? sh.getRange(2, 1, last - 1, ST_HEAD_.length).getDisplayValues().filter(function(r) { return r[0] && r[0] >= since; }) : [];
  return {head: ST_HEAD_, rows: rows, since: since, pulled: String(sh.getRange(1, ST_HEAD_.length + 2).getDisplayValue() || '').replace(/^Last pull:\s*/, '').split(' · ')[0]};
}
function startTimesRoute_(p) {
  try { return json_(p.action === 'starttimessheet' ? stRead_(p.days || 14) : stPull_(p.days || 14)); }
  catch (err) { return json_({error: String(err.message || err)}); }
}
// for a time trigger: keeps the last 14 days (and anything already posted ahead) fresh in the Sheet
function pullStartTimesToSheet() { stPull_(14); }
function installStartTimesTrigger() {
  ScriptApp.getProjectTriggers().filter(function(t) { return t.getHandlerFunction() === 'pullStartTimesToSheet'; }).forEach(function(t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('pullStartTimesToSheet').timeBased().everyMinutes(30).create();
  console.log('Installed: START TIMES refresh every 30 min. First pull: ' + stPull_(14).total + ' rows.');
}
