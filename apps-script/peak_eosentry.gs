// ===== EOS ENTRY (W.E. Report "ENTER EOS" form -> SmartSuite EoS table) =====
// ?action=eosform                         -> {sites:[{id,title}], depts:[{value,label}]}   (read only)
// ?action=eossave&wkey=..&data={...}      -> create or update the EoS record for date + site + department
// Writes come only from the Netlify function /api/eossave, which checks the W.E. Report password; wkey = NH_WRITE_KEY.
var EOS_IN_ = {planHrs:'sba41cac69', planVol:'s15fa89dd6', planHC:'sa2c3594bc', startAct:'s1faa34858', startReq:'s06d362c35', nh:'sdeea9499e',
  fullAct:'sa22fe0c65', fullReq:'sce0e96ea1', actHrs:'s8100fa62a', actVol:'s7e5a0529c', rolled:'s1e0adaa2e'};
var EOS_CHK_ = {setup:'sc23e13d8a', pre:'svt2n25y', eos:'srd0n6i6'};
function eosFormRoute_() {
  try {
    var sites = schSites_(), list = Object.keys(sites).map(function(id) { return {id: id, title: sites[id]}; }).filter(function(s) { return s.title; });
    list.sort(function(a, b) { var x = parseFloat((a.title.match(/[\d.]+/) || [999])[0]), y = parseFloat((b.title.match(/[\d.]+/) || [999])[0]); return x - y || a.title.localeCompare(b.title); });
    var ch = eosChoices_()[EOS_F_.dept] || {};
    return json_({sites: list, depts: Object.keys(ch).map(function(v) { return {value: v, label: ch[v]}; })});
  } catch (err) { return json_({error: String(err.message || err)}); }
}
function eosSaveRoute_(p) {
  try {
    var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY');
    if (!want || p.wkey !== want) return json_({ok: false, error: 'write key rejected'});
    var d = JSON.parse(p.data || '{}');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date || '')) return json_({ok: false, error: 'Date is required'});
    if (!/^[a-f0-9]{24}$/i.test(d.site || '')) return json_({ok: false, error: 'Site is required'});
    var ch = eosChoices_()[EOS_F_.dept] || {};
    if (!ch[d.dept]) return json_({ok: false, error: 'Department is required'});
    var body = {}; body[EOS_F_.date] = d.date; body.sd81250f0d = [d.site]; body[EOS_F_.dept] = d.dept;
    Object.keys(EOS_IN_).forEach(function(k) { if (d[k] !== '' && d[k] != null && !isNaN(Number(d[k]))) body[EOS_IN_[k]] = Number(d[k]); });
    Object.keys(EOS_CHK_).forEach(function(k) { if (d[k] === true || d[k] === false) body[EOS_CHK_[k]] = d[k]; });
    if (d.startTime && /^\d{1,2}:\d{2}$/.test(d.startTime)) body.s08ee50cd3 = d.startTime.length === 4 ? '0' + d.startTime + ':00' : d.startTime + ':00';
    var table = PropertiesService.getScriptProperties().getProperty('EOS_TABLE') || EOS_TABLE_;
    // existing report for the same date + site + department?
    var hit = '';
    var j = ssFetch_('applications/' + table + '/records/list/?limit=200&offset=0', {sort: [], filter: {operator: 'and', fields: [{field: EOS_F_.date, comparison: 'is', value: {date_mode: 'exact_date', date_mode_value: d.date}}]}});
    (j.items || []).forEach(function(x) {
      var s = x.sd81250f0d; s = Array.isArray(s) ? s : [s];
      var dep = x[EOS_F_.dept]; dep = dep && typeof dep === 'object' ? dep.value : dep;
      if (!hit && s.indexOf(d.site) >= 0 && dep === d.dept && dateOf_(x[EOS_F_.date]) === d.date) hit = x.id;
    });
    var send = function(b) {
      var P = PropertiesService.getScriptProperties();
      var res = UrlFetchApp.fetch('https://app.smartsuite.com/api/v1/applications/' + table + '/records/' + (hit ? hit + '/' : ''), {
        method: hit ? 'patch' : 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify(b),
        headers: {Authorization: 'Token ' + P.getProperty('SMARTSUITE_TOKEN'), 'ACCOUNT-ID': P.getProperty('SMARTSUITE_ACCOUNT') || 'sz7b6s9h'}});
      return res;
    };
    var res = send(body), note = '';
    if ((res.getResponseCode() === 400 || res.getResponseCode() === 422) && body.s08ee50cd3) { delete body.s08ee50cd3; res = send(body); note = 'Start time was not accepted by SmartSuite and was left out.'; }
    var c = res.getResponseCode();
    if (c !== 200 && c !== 201) return json_({ok: false, error: 'SmartSuite ' + c + ': ' + res.getContentText().slice(0, 200)});
    var rec = JSON.parse(res.getContentText());
    return json_({ok: true, id: rec.id || hit, updated: !!hit, title: rec.title || '', note: note});
  } catch (err) { return json_({ok: false, error: String(err.message || err)}); }
}
