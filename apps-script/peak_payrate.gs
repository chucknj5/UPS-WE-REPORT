// ===== PAYRATE CHANGE -> SmartSuite PAYRATE CHANGE table + Google Sheets "PAYRATE" tab =====
// Called only by the Netlify function /api/payrate (W.E. Report password), via doPost with wkey = NH_WRITE_KEY:
//   {action:'payratelist', site?} -> {ok, rows}     {action:'payratesave', pr:{...}} -> {ok, id}
// The SmartSuite table is found once (the table with the "New Pay Rate" field s93fbbb1fa) and kept in Script property PAYRATE_TABLE.
var PR_F_ = {site: 's83581d23f', emp: 's9b99db2a2', start: 'sfb7778bee', shift: 's433ba11ea', uattend: 'sf1f5f131c', ups: 'sfbecb09a7', bill: 'sacfca1370', pay: 's93fbbb1fa', prev: 'sea1c0d3f4'};
var PR_HEAD_ = ['SMARTSUITE ID', 'SITE', 'EMPLOYEE', 'SCHEDULE ID', 'NEW PAY START', 'SHIFT', 'UPDATED IN UATTEND', 'UPS APPROVED', 'PREVIOUS RATE', 'NEW PAY RATE', 'NEW BILL RATE', 'ENTERED BY', 'SAVED AT'];
function prTable_() {
  var P = PropertiesService.getScriptProperties(), t = P.getProperty('PAYRATE_TABLE');
  if (t) return t;
  var tok = P.getProperty('SMARTSUITE_TOKEN'), acct = P.getProperty('SMARTSUITE_ACCOUNT') || 'sz7b6s9h';
  var raw = function(path) { return UrlFetchApp.fetch('https://app.smartsuite.com/api/v1/' + path, {muteHttpExceptions: true, headers: {Authorization: 'Token ' + tok, 'ACCOUNT-ID': acct}}).getContentText(); };
  var find = function(sol) { // apps of one solution; look for the "New Pay Rate" slug in the raw text before parsing
    var txt = raw('applications/?solution=' + sol); if (txt.indexOf(PR_F_.pay) < 0) return '';
    var apps = JSON.parse(txt), hit = '';
    (Array.isArray(apps) ? apps : (apps.items || [])).some(function(a) { if ((a.structure || []).some(function(f) { return f.slug === PR_F_.pay; })) { hit = a.id; return true; } });
    return hit;
  };
  var home = ssFetch_('applications/' + SCH_TABLE_ + '/').solution; // same solution as the Schedule table first
  if (home) t = find(home);
  if (!t) { var sols = JSON.parse(raw('solutions/')); (Array.isArray(sols) ? sols : (sols.items || [])).some(function(s) { if (s.id === home) return false; t = find(s.id); return !!t; }); }
  if (!t) throw new Error('Could not find the PAYRATE CHANGE table in SmartSuite');
  P.setProperty('PAYRATE_TABLE', t); return t;
}
function prSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('EOS_SHEET_ID') || EOS_SHEET_DEFAULT_;
  var ss = SpreadsheetApp.openById(id), sh = ss.getSheetByName('PAYRATE');
  if (!sh) { sh = ss.insertSheet('PAYRATE'); sh.getRange(1, 1, 1, PR_HEAD_.length).setValues([PR_HEAD_]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function prKeyOk_(b) { var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY'); return want && b.wkey === want; }
function payrateListRoute_(b) {
  if (!prKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var sh = prSheet_(), last = sh.getLastRow(), out = [];
  if (last > 1) sh.getRange(2, 1, last - 1, PR_HEAD_.length).getDisplayValues().forEach(function(r) {
    if (!r[2] || (b.site && r[1] !== b.site)) return;
    out.push({id: r[0], site: r[1], name: r[2], schId: r[3], start: r[4], shift: r[5], uattend: r[6], ups: r[7], prev: r[8], pay: r[9], bill: r[10], by: r[11], savedAt: r[12]});
  });
  out.sort(function(a, c) { return String(c.savedAt).localeCompare(String(a.savedAt)); });
  return json_({ok: true, rows: out});
}
function payrateSaveRoute_(b) {
  if (!prKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var r = b.pr || {}, num = function(v) { var n = parseFloat(String(v == null ? '' : v).replace(/[$,]/g, '')); return isNaN(n) ? null : Math.round(n * 100) / 100; };
  if (!/^[a-f0-9]{24}$/i.test(r.schId || '')) return json_({ok: false, error: 'Pick the employee from the list (must be on the SmartSuite schedule)'});
  if (!/^\d{4}-\d{2}-\d{2}$/.test(r.start || '')) return json_({ok: false, error: 'New pay start date is required'});
  if (num(r.pay) == null || num(r.prev) == null) return json_({ok: false, error: 'New pay rate and previous rate are required'});
  if (r.uattend !== 'Yes' || r.ups !== 'Yes') return json_({ok: false, error: 'Confirm it is updated in uAttend and approved by UPS'});
  try {
    var table = prTable_(), st = ssFetch_('applications/' + table + '/'), ch = {};
    (st.structure || []).forEach(function(f) { if (f.params && Array.isArray(f.params.choices)) { var o = ch[f.slug] = {}; f.params.choices.forEach(function(c) { o[String(c.label).trim().toLowerCase()] = c.value; }); } });
    var pick = function(slug, label) { var v = (ch[slug] || {})[String(label || '').trim().toLowerCase()]; if (!v) throw new Error('"' + label + '" is not an option in SmartSuite'); return v; };
    var emp = ssFetch_('applications/' + SCH_TABLE_ + '/records/' + r.schId + '/');
    var siteIds = emp[SCH_F_.site]; siteIds = Array.isArray(siteIds) ? siteIds : (siteIds ? [siteIds] : []);
    if (!siteIds.length) throw new Error('That employee has no site on the SmartSuite schedule');
    var body = {};
    body[PR_F_.site] = siteIds.slice(0, 1);
    body[PR_F_.emp] = [r.schId];
    body[PR_F_.start] = {date: r.start + 'T00:00:00Z', include_time: false};
    body[PR_F_.shift] = pick(PR_F_.shift, r.shift);
    body[PR_F_.uattend] = pick(PR_F_.uattend, 'Yes');
    body[PR_F_.ups] = pick(PR_F_.ups, 'Yes');
    body[PR_F_.pay] = String(num(r.pay));
    body[PR_F_.prev] = String(num(r.prev));
    if (num(r.bill) != null) body[PR_F_.bill] = String(num(r.bill));
    var P = PropertiesService.getScriptProperties();
    var res = UrlFetchApp.fetch('https://app.smartsuite.com/api/v1/applications/' + table + '/records/', {method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify(body),
      headers: {Authorization: 'Token ' + P.getProperty('SMARTSUITE_TOKEN'), 'ACCOUNT-ID': P.getProperty('SMARTSUITE_ACCOUNT') || 'sz7b6s9h'}});
    var c = res.getResponseCode(); if (c !== 200 && c !== 201) throw new Error('SmartSuite ' + c + ': ' + res.getContentText().slice(0, 200));
    var rec = JSON.parse(res.getContentText());
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'), sh = prSheet_();
    var vals = [rec.id || '', r.site || '', r.name || '', r.schId, r.start, r.shift || '', 'Yes', 'Yes', num(r.prev), num(r.pay), num(r.bill) == null ? '' : num(r.bill), r.by || '', stamp];
    sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, 1, vals.length).setNumberFormat('@').setValues([vals.map(function(v) { return String(v); })]);
    return json_({ok: true, id: rec.id || '', savedAt: stamp});
  } catch (err) { return json_({ok: false, error: String(err.message || err)}); }
}
