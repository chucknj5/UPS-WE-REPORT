// ===== NEW HIRE STATUS WRITE-BACK (called only by the Netlify function /api/nhstatus) =====
// ?action=nhsetstatus&token=..&wkey=<NH_WRITE_KEY>&items=[["<recordId>","<status value>"],...]
// NH_WRITE_KEY lives in Script properties (and the Netlify env var of the same name) — never in the web page.
var NH_STATUS_OK_ = ['uSp4s','complete','eFl2q','A8XvB','wms09','e1314c5a-6847-49f2-a2fa-9219f4356bd2','ready_for_review','JAK5w','5QZkV','cu3Pl','zYFmY','FB983'];
function nhSetStatusRoute_(p) {
  try {
    var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY');
    if (!want || p.wkey !== want) return json_({ok: false, error: 'write key rejected'});
    var table = PropertiesService.getScriptProperties().getProperty('SMARTSUITE_TABLE') || '65a6a9106d8f8910fdeae362';
    var items = JSON.parse(p.items || '[]').slice(0, 100), done = [], failed = [];
    items.forEach(function(it) {
      var id = String(it[0] || ''), st = String(it[1] || '');
      if (!/^[a-f0-9]{24}$/i.test(id) || NH_STATUS_OK_.indexOf(st) < 0) { failed.push({id: id, error: 'bad id or status'}); return; }
      try {
        try { ssPatch_(table, id, {status: {value: st}}); }
        catch (e1) { if (e1.code && e1.code < 500) ssPatch_(table, id, {status: st}); else throw e1; }
        done.push(id);
      } catch (e) { failed.push({id: id, error: String(e.message || e)}); }
    });
    return json_({ok: failed.length === 0, done: done, failed: failed});
  } catch (err) { return json_({ok: false, error: String(err.message || err)}); }
}
function ssPatch_(table, id, body) {
  var P = PropertiesService.getScriptProperties();
  var res = UrlFetchApp.fetch('https://app.smartsuite.com/api/v1/applications/' + table + '/records/' + id + '/', {
    method: 'patch', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify(body),
    headers: {Authorization: 'Token ' + P.getProperty('SMARTSUITE_TOKEN'), 'ACCOUNT-ID': P.getProperty('SMARTSUITE_ACCOUNT') || 'sz7b6s9h'}});
  var c = res.getResponseCode();
  if (c !== 200) { var e = new Error('SmartSuite ' + c + ': ' + res.getContentText().slice(0, 160)); e.code = c; throw e; }
}
// run once from the editor to store the write key (then this function can stay — it holds no secret)
function setNhWriteKey(k) { PropertiesService.getScriptProperties().setProperty('NH_WRITE_KEY', k); }

// newHires_ (in the main file) filters to the past month only: start date from 1 month ago through today, no future starts:
//   var out = ssList_(table, 's87d5a2ff3', since, keep); if (since) out = out.filter(function(x){ var d = dateOf_(x.s87d5a2ff3); return d && d <= today; });
