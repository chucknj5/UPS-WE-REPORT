// ===== ATTENDANCE MARKS (late / left early / sent home ...) -> Google Sheets "ATT MARKS" tab =====
// Called only by the Netlify function /api/attmark via doPost with wkey = NH_WRITE_KEY:
//   {action:'attmarklist', we}                         -> {ok, rows:[{key,name,site,date,mark,by,savedAt}]}
//   {action:'attmarkset', m:{name,site,date,mark,by}}  -> {ok}   (mark '' removes it)
var AM_HEAD_ = ['KEY', 'NAME', 'SITE', 'DATE', 'WEEK ENDING', 'MARK', 'POINTS', 'ENTERED BY', 'SAVED AT'];
var AM_MARKS_ = ['Arrived late', 'Late sent home', 'Left early', 'Sent home staffing', 'Sent home issue', 'Sent home no ID'];
function amSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('EOS_SHEET_ID') || EOS_SHEET_DEFAULT_;
  var ss = SpreadsheetApp.openById(id), sh = ss.getSheetByName('ATT MARKS');
  if (!sh) { sh = ss.insertSheet('ATT MARKS'); sh.getRange(1, 1, 1, AM_HEAD_.length).setValues([AM_HEAD_]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function amKeyOk_(b) { var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY'); return want && b.wkey === want; }
function amWe_(d) { var x = new Date(d + 'T12:00:00Z'); x.setUTCDate(x.getUTCDate() + (6 - x.getUTCDay())); return x.toISOString().slice(0, 10); }
function attMarkListRoute_(b) {
  if (!amKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var sh = amSheet_(), last = sh.getLastRow(), out = [];
  if (last > 1) sh.getRange(2, 1, last - 1, AM_HEAD_.length).getDisplayValues().forEach(function(r) {
    if (!r[0] || (b.we && r[4] !== b.we)) return;
    out.push({key: r[0], name: r[1], site: r[2], date: r[3], mark: r[5], by: r[7], savedAt: r[8]});
  });
  return json_({ok: true, rows: out});
}
function attMarkSetRoute_(b) {
  if (!amKeyOk_(b)) return json_({ok: false, error: 'write key rejected'});
  var m = b.m || {};
  if (!m.name || !/^\d{4}-\d{2}-\d{2}$/.test(m.date || '')) return json_({ok: false, error: 'name and date are required'});
  if (m.mark && AM_MARKS_.indexOf(m.mark) < 0) return json_({ok: false, error: 'unknown mark'});
  try { // doPost already holds the script lock
    var key = String(m.key || (String(m.name).toLowerCase().replace(/[^a-z]/g, '') + '|' + (m.site || '') + '|' + m.date));
    var sh = amSheet_(), last = sh.getLastRow(), row = -1;
    if (last > 1) { var ks = sh.getRange(2, 1, last - 1, 1).getDisplayValues(); for (var i = 0; i < ks.length; i++) if (ks[i][0] === key) { row = i + 2; break; } }
    if (!m.mark) { if (row > 0) sh.deleteRow(row); return json_({ok: true, removed: row > 0}); }
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    var vals = [key, m.name, m.site || '', m.date, amWe_(m.date), m.mark, '0.5', m.by || '', stamp];
    if (row < 0) row = Math.max(last, 1) + 1;
    sh.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals]);
    return json_({ok: true, key: key, savedAt: stamp});
  } catch (err) { return json_({ok: false, error: String(err.message || err)}); }
}
