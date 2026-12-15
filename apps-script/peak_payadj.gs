// ===== PAYROLL ADJUSTMENTS -> Google Sheets "PAYROLL ADJ" tab =====
// Called only by the Netlify function /api/payadj (W.E. Report password), via doPost with wkey = NH_WRITE_KEY:
//   {action:'adjlist', site?, we?} -> {ok, rows:[...]}     {action:'adjsave', adj:{...}} -> {ok, id}
var ADJ_HEAD_ = ['ID', 'SITE', 'WEEK ENDING', 'EMPLOYEE', 'PAYROLL ID', 'TYPE', 'DATE WORKED', 'HOURS', 'AMOUNT', 'REASON', 'ENTERED BY', 'STATUS', 'SAVED AT'];
function adjSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('EOS_SHEET_ID') || EOS_SHEET_DEFAULT_;
  var ss = SpreadsheetApp.openById(id), sh = ss.getSheetByName('PAYROLL ADJ');
  if (!sh) { sh = ss.insertSheet('PAYROLL ADJ'); sh.getRange(1, 1, 1, ADJ_HEAD_.length).setValues([ADJ_HEAD_]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function adjKeyOk_(b) { var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY'); return want && b.wkey === want; }
function adjListRoute_(b) {
  if (!adjKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var sh = adjSheet_(), last = sh.getLastRow(), out = [];
  if (last > 1) sh.getRange(2, 1, last - 1, ADJ_HEAD_.length).getDisplayValues().forEach(function(r) {
    if (!r[0] || (b.site && r[1] !== b.site) || (b.we && r[2] !== b.we)) return;
    out.push({id: r[0], site: r[1], we: r[2], name: r[3], pid: r[4], type: r[5], date: r[6], hours: r[7], amount: r[8], reason: r[9], by: r[10], status: r[11], savedAt: r[12]});
  });
  out.sort(function(a, c) { return String(c.savedAt).localeCompare(String(a.savedAt)); });
  return json_({ok: true, rows: out});
}
function adjSaveRoute_(b) {
  if (!adjKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var a = b.adj || {};
  if (!a.site || !a.name || !/^\d{4}-\d{2}-\d{2}$/.test(a.we || '') || !a.type) return json_({ok: false, error: 'Site, week ending, employee and type are required'});
  try { // doPost already holds the script lock
    var sh = adjSheet_(), last = sh.getLastRow(), row = -1, id = String(a.id || '');
    if (id && last > 1) { var ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues(); for (var i = 0; i < ids.length; i++) if (ids[i][0] === id) { row = i + 2; break; } }
    if (!id) id = 'ADJ-' + Utilities.getUuid().slice(0, 8);
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    var vals = [id, a.site, a.we, a.name, a.pid || '', a.type, a.date || '', a.hours === '' || a.hours == null ? '' : a.hours, a.amount === '' || a.amount == null ? '' : a.amount,
      String(a.reason || '').slice(0, 2000), a.by || '', a.status || 'Pending', stamp];
    if (row < 0) row = Math.max(last, 1) + 1;
    sh.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals.map(function(v) { return String(v); })]);
    return json_({ok: true, id: id, savedAt: stamp});
  } catch (err) { return json_({ok: false, error: String(err.message || err)}); }
}
// many at once: {action:'adjsavemany', adjs:[{...}, ...]} -> {ok, saved:[{i,id}], failed:[{i,error}]}
function adjSaveManyRoute_(b) {
  if (!adjKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var list = (b.adjs || []).slice(0, 200), saved = [], failed = [];
  try {
    var sh = adjSheet_(), last = sh.getLastRow(), ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(function(r) { return r[0]; }) : [];
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'), add = [];
    list.forEach(function(a, i) {
      if (!a || !a.site || !a.name || !/^\d{4}-\d{2}-\d{2}$/.test(a.we || '') || !a.type) { failed.push({i: i, error: 'site, week ending, employee and type are required'}); return; }
      var id = String(a.id || ''), row = id ? ids.indexOf(id) : -1;
      if (!id) id = 'ADJ-' + Utilities.getUuid().slice(0, 8);
      var vals = [id, a.site, a.we, a.name, a.pid || '', a.type, a.date || '', a.hours === '' || a.hours == null ? '' : a.hours, a.amount === '' || a.amount == null ? '' : a.amount,
        String(a.reason || '').slice(0, 2000), a.by || '', a.status || 'Pending', stamp].map(function(v) { return String(v); });
      if (row >= 0) sh.getRange(row + 2, 1, 1, vals.length).setNumberFormat('@').setValues([vals]); else add.push(vals);
      saved.push({i: i, id: id});
    });
    if (add.length) sh.getRange(Math.max(last, 1) + 1, 1, add.length, add[0].length).setNumberFormat('@').setValues(add);
    return json_({ok: failed.length === 0, saved: saved, failed: failed, savedAt: stamp});
  } catch (err) { return json_({ok: false, error: String(err.message || err), saved: saved, failed: failed}); }
}
