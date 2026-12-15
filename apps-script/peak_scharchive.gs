// ===== Bulk-archive people on the SmartSuite Schedule (shift -> Archived) =====
// doPost {action:'scharchive', wkey, ids:[recordId,...]} -> {ok, done:[{id}], failed:[{id,error}]}
function schArchiveRoute_(b) {
  var P = PropertiesService.getScriptProperties();
  if (!P.getProperty('NH_WRITE_KEY') || b.wkey !== P.getProperty('NH_WRITE_KEY')) return json_({ok: false, error: 'write key rejected'});
  var ids = (b.ids || []).filter(function(x) { return /^[a-f0-9]{24}$/i.test(x); }).slice(0, 500), done = [], failed = [];
  try {
    var F = schFields_(), ch = (F.shift && F.shift.choices) || [];
    var arch = ch.filter(function(c) { return /^archived?$/i.test(c.label); })[0];
    if (!arch) return json_({ok: false, error: 'No "Archived" option on the Schedule shift field'});
    var table = P.getProperty('SCH_TABLE') || SCH_TABLE_;
    var hdr = {Authorization: 'Token ' + P.getProperty('SMARTSUITE_TOKEN'), 'ACCOUNT-ID': P.getProperty('SMARTSUITE_ACCOUNT') || 'sz7b6s9h'};
    for (var i = 0; i < ids.length; i += 25) {
      var part = ids.slice(i, i + 25), items = part.map(function(id) { var o = {id: id}; o[SCH_EDIT_.shift] = arch.value; return o; });
      var ok = false, err = '';
      for (var a = 0; a < 4 && !ok; a++) {
        var res = UrlFetchApp.fetch('https://app.smartsuite.com/api/v1/applications/' + table + '/records/bulk/', {method: 'patch', contentType: 'application/json', muteHttpExceptions: true, headers: hdr, payload: JSON.stringify({items: items})});
        var c = res.getResponseCode();
        if (c === 200 || c === 201) ok = true; else if (c === 429 || c >= 500) Utilities.sleep(1500 * (a + 1)); else { err = 'SmartSuite ' + c + ': ' + res.getContentText().slice(0, 160); break; }
      }
      if (ok) part.forEach(function(id) { done.push({id: id}); });
      else { // bulk refused: fall back to one at a time so we know exactly who failed
        part.forEach(function(id) {
          var body = {}; body[SCH_EDIT_.shift] = arch.value;
          var r = UrlFetchApp.fetch('https://app.smartsuite.com/api/v1/applications/' + table + '/records/' + id + '/', {method: 'patch', contentType: 'application/json', muteHttpExceptions: true, headers: hdr, payload: JSON.stringify(body)});
          if (r.getResponseCode() === 200) done.push({id: id}); else failed.push({id: id, error: err || ('SmartSuite ' + r.getResponseCode())});
        });
      }
    }
    // drop them from the saved SCHEDULE tab too, so the page and Whippy lists update without a full sync
    try {
      var id = P.getProperty('EOS_SHEET_ID') || EOS_SHEET_DEFAULT_, sh = SpreadsheetApp.openById(id).getSheetByName('SCHEDULE');
      if (sh && done.length) { var gone = {}; done.forEach(function(d) { gone[d.id] = 1; });
        var last = sh.getLastRow(), w = sh.getLastColumn();
        if (last > 1) { var vals = sh.getRange(2, 1, last - 1, w).getValues(), keep = vals.filter(function(r) { return !gone[r[0]]; });
          if (keep.length < vals.length) { sh.getRange(2, 1, last - 1, w).clearContent(); if (keep.length) sh.getRange(2, 1, keep.length, w).setValues(keep); } } }
    } catch (e2) {}
    return json_({ok: failed.length === 0, done: done, failed: failed});
  } catch (err2) { return json_({ok: false, error: String(err2.message || err2), done: done, failed: failed}); }
}
