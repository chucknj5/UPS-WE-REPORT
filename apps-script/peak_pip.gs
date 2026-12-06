// ===== PIP (site Performance Improvement Plan reviews) -> Google Sheets "PIP" tab =====
// Called only by the Netlify function /api/pip (W.E. Report password), via doPost with wkey = NH_WRITE_KEY:
//   {action:'piplist', site?}  -> {ok, reviews:[...]}      {action:'pipsave', review:{...}} -> {ok, id}
var PIP_HEAD_ = ['ID', 'SITE', 'WEEK ENDING', 'REVIEWER', 'LEADERSHIP', 'PPH', 'STAFFING', 'WALKOUTS', 'OVERALL', 'STATUS',
  'PPH ACTUAL', 'PPH PLAN', 'FILL %', 'WALKOUT COUNT', 'ACTION PLAN', 'OWNER', 'DUE', 'SAVED AT', 'DATA (JSON)'];
function pipSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('EOS_SHEET_ID') || EOS_SHEET_DEFAULT_;
  var ss = SpreadsheetApp.openById(id), sh = ss.getSheetByName('PIP');
  if (!sh) { sh = ss.insertSheet('PIP'); sh.getRange(1, 1, 1, PIP_HEAD_.length).setValues([PIP_HEAD_]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function pipKeyOk_(b) { var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY'); return want && b.wkey === want; }
function pipListRoute_(b) {
  if (!pipKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var sh = pipSheet_(), last = sh.getLastRow(), out = [];
  if (last > 1) sh.getRange(2, 1, last - 1, PIP_HEAD_.length).getDisplayValues().forEach(function(r) {
    if (!r[0] || (b.site && r[1] !== b.site)) return;
    var d = {}; try { d = JSON.parse(r[18] || '{}'); } catch (e) {}
    d.id = r[0]; d.site = r[1]; d.we = r[2]; d.savedAt = r[17]; out.push(d);
  });
  out.sort(function(a, c) { return String(c.we).localeCompare(String(a.we)); });
  return json_({ok: true, reviews: out});
}
function pipSaveRoute_(b) {
  if (!pipKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var r = b.review || {};
  if (!r.site || !/^\d{4}-\d{2}-\d{2}$/.test(r.we || '')) return json_({ok: false, error: 'Site and week ending are required'});
  try { // doPost already holds the script lock
    var sh = pipSheet_(), last = sh.getLastRow(), row = -1, id = String(r.id || '');
    if (last > 1) {
      var ids = sh.getRange(2, 1, last - 1, 3).getDisplayValues();
      for (var i = 0; i < ids.length; i++) if ((id && ids[i][0] === id) || (!id && ids[i][1] === r.site && ids[i][2] === r.we)) { row = i + 2; id = ids[i][0]; break; }
    }
    if (!id) id = 'PIP-' + Utilities.getUuid().slice(0, 8);
    var c = r.cats || {}, g = function(k, f) { return c[k] && c[k][f] != null ? c[k][f] : ''; };
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    var vals = [id, r.site, r.we, r.reviewer || '', g('lead', 'rating'), g('pph', 'rating'), g('staff', 'rating'), g('walk', 'rating'), r.overall || '', r.status || '',
      g('pph', 'actual'), g('pph', 'plan'), g('staff', 'fill'), g('walk', 'count'), r.action || '', r.owner || '', r.due || '', stamp, JSON.stringify(r).slice(0, 45000)];
    if (row < 0) row = Math.max(last, 1) + 1;
    sh.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals.map(function(v) { return String(v); })]);
    return json_({ok: true, id: id, savedAt: stamp});
  } catch (err) { return json_({ok: false, error: String(err.message || err)}); }
}
