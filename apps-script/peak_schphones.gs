// ===== SCHEDULE PHONES (private) for Whippy texting =====
// schPull_ also writes each person's phone into column O ("PHONE (private)") of the SCHEDULE tab.
// Phones are NEVER returned by the public schedule/schedulesheet actions — only by doPost {action:'schphones'}
// with the write key, which only the password-protected Netlify function /api/whippy has.
function schPhone_(x) {
  var pick = function(v) { if (!v) return ''; if (Array.isArray(v)) v = v[0]; if (!v) return ''; if (typeof v === 'string') return v; return v.sys_root || v.phone_number || ''; };
  var p = pick(x.sf44b0b983) || pick(x.s468f87f46);
  var d = String(p).replace(/[^\d+]/g, '');
  if (/^\d{10}$/.test(d)) d = '+1' + d; else if (/^1\d{10}$/.test(d)) d = '+' + d;
  return d;
}
function schPhonesRoute_(body) {
  var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY');
  if (!want || body.wkey !== want) return json_({ok: false, error: 'write key rejected'});
  var ids = {}; (body.ids || []).slice(0, 5000).forEach(function(i) { ids[i] = 1; });
  var sh = schSheet_(), last = sh.getLastRow(), out = [];
  if (last > 1) {
    var v = sh.getRange(2, 1, last - 1, 15).getDisplayValues();
    v.forEach(function(r) { if (ids[r[0]]) out.push({id: r[0], name: r[1], site: r[2], shift: r[4], dept: r[5], phone: r[14]}); });
  }
  return json_({ok: true, people: out});
}
