// ===== SCHEDULE EDIT + NEW HIRES → SCHEDULE (W.E. Report Schedule tab) =====
// ?action=schform                       -> {fields:{shift,dept,pos,role,off}:{type,options:[labels]}, sites:[{id,title}]}  (read only)
// ?action=nhday&date=YYYY-MM-DD         -> new hires whose start date is that day (read only)
// ?action=schsave&wkey=..&items=[...]   -> update Schedule records (by id) or add new hires (match name + site, else create)
// Writes come only from the Netlify function /api/schsave (W.E. Report password); wkey = NH_WRITE_KEY.
var SCH_EDIT_ = {shift: 'sb7fa31096', dept: 's2ec926238', pos: 'se7150efad', role: 's4759494cd', off: 's663f8bf01'};
function schFields_() {
  var table = PropertiesService.getScriptProperties().getProperty('SCH_TABLE') || SCH_TABLE_;
  var st = ssFetch_('applications/' + table + '/'), out = {};
  (st.structure || []).forEach(function(f) {
    for (var k in SCH_EDIT_) if (f.slug === SCH_EDIT_[k]) {
      var ch = (f.params && f.params.choices) || [];
      out[k] = {type: f.field_type || '', choices: ch.map(function(c) { return {value: c.value, label: String(c.label).trim()}; })};
    }
  });
  return out;
}
function schFormRoute_() {
  try {
    var f = schFields_(), fields = {};
    Object.keys(f).forEach(function(k) { fields[k] = {type: f[k].type, options: f[k].choices.map(function(c) { return c.label; })}; });
    var sites = schSites_(), list = Object.keys(sites).map(function(id) { return {id: id, title: sites[id]}; }).filter(function(s) { return s.title; });
    return json_({fields: fields, sites: list});
  } catch (err) { return json_({error: String(err.message || err)}); }
}
function nhDayRoute_(p) {
  try {
    var day = String(p.date || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) return json_({error: 'date needed'});
    var table = PropertiesService.getScriptProperties().getProperty('SMARTSUITE_TABLE') || '65a6a9106d8f8910fdeae362';
    var rows = ssList_(table, 's87d5a2ff3', day, function(x) { return x; }).filter(function(x) { return dateOf_(x.s87d5a2ff3) === day; });
    var st = ssFetch_('applications/' + table + '/'), ch = {};
    (st.structure || []).forEach(function(f) { if (f.params && Array.isArray(f.params.choices)) { var o = ch[f.slug] = {}; f.params.choices.forEach(function(c) { o[c.value] = String(c.label).trim(); }); } });
    var lab = function(x, slug) { var v = x[slug]; if (v && typeof v === 'object' && !Array.isArray(v)) v = v.value; if (Array.isArray(v)) v = v[0]; return v == null ? '' : ((ch[slug] || {})[v] || String(v)); };
    var items = rows.map(function(x) {
      var t = String(x.title || ''), m = t.match(/^(Site\s+[\d.]+\s*-\s*.+?)\s*-\s/), pick = lab(x, 'sc418c1d53');
      return {id: x.id, name: m ? t.slice(m[0].length).trim() : t.replace(/^\s*-\s*/, '').trim(), site: m ? m[1].trim() : (pick ? 'Site ' + pick : ''),
        shift: lab(x, 'sda8290dd7'), status: lab(x, 'status'), type: lab(x, 's0d3ee7089')};
    });
    return json_({items: items});
  } catch (err) { return json_({error: String(err.message || err)}); }
}
function schSaveRoute_(p) {
  try {
    var want = PropertiesService.getScriptProperties().getProperty('NH_WRITE_KEY');
    if (!want || p.wkey !== want) return json_({ok: false, error: 'write key rejected'});
    var table = PropertiesService.getScriptProperties().getProperty('SCH_TABLE') || SCH_TABLE_;
    var F = schFields_(), items = JSON.parse(p.items || '[]').slice(0, 60), done = [], failed = [];
    var toVal = function(k, v) {
      var f = F[k]; if (!f) return undefined;
      var find = function(l) { var c = f.choices.filter(function(c) { return c.label.toLowerCase() === String(l).trim().toLowerCase(); })[0]; return c ? c.value : null; };
      if (k === 'off' || /multiple/i.test(f.type)) { var arr = (Array.isArray(v) ? v : String(v || '').split(',')).map(find).filter(function(x) { return x; }); return arr; }
      if (!f.choices.length) return String(v || '');
      if (v === '' || v == null) return '';
      var id = find(v); if (!id) throw new Error('"' + v + '" is not a ' + k + ' option in SmartSuite');
      return id;
    };
    var P = PropertiesService.getScriptProperties();
    var call = function(method, path, body) {
      var res = UrlFetchApp.fetch('https://app.smartsuite.com/api/v1/applications/' + table + '/records/' + path, {method: method, contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify(body),
        headers: {Authorization: 'Token ' + P.getProperty('SMARTSUITE_TOKEN'), 'ACCOUNT-ID': P.getProperty('SMARTSUITE_ACCOUNT') || 'sz7b6s9h'}});
      var c = res.getResponseCode(); if (c !== 200 && c !== 201) { var e = new Error('SmartSuite ' + c + ': ' + res.getContentText().slice(0, 180)); e.code = c; throw e; }
      return JSON.parse(res.getContentText());
    };
    items.forEach(function(it) {
      try {
        var body = {};
        ['shift', 'dept', 'pos', 'role', 'off'].forEach(function(k) { if (it[k] !== undefined) { var v = toVal(k, it[k]); if (v !== undefined) body[SCH_EDIT_[k]] = v; } });
        var id = /^[a-f0-9]{24}$/i.test(it.id || '') ? it.id : '';
        if (!id && it.name) { // new hire: already on the schedule? match name (+ site when given)
          var nm = String(it.name).trim();
          var j = ssFetch_('applications/' + table + '/records/list/?limit=50&offset=0', {sort: [], filter: {operator: 'and', fields: [{field: 'title', comparison: 'is', value: nm}]}});
          var hit = (j.items || []).filter(function(x) { var s = x[SCH_F_.site]; s = Array.isArray(s) ? s : [s]; return !it.site || s.indexOf(it.site) >= 0; })[0];
          if (hit) id = hit.id;
        }
        if (id) { call('patch', id + '/', body); done.push({name: it.name || '', id: id, updated: true}); return; }
        if (!it.name) throw new Error('name needed');
        var parts = String(it.name).trim().split(/\s+/), first = parts.shift(), last = parts.join(' ');
        body[SCH_F_.name] = {first_name: first, last_name: last};
        if (/^[a-f0-9]{24}$/i.test(it.site || '')) body[SCH_F_.site] = [it.site];
        var rec;
        try { var b2 = JSON.parse(JSON.stringify(body)); b2.title = String(it.name).trim(); rec = call('post', '', b2); }
        catch (e1) { if (e1.code && e1.code < 500) rec = call('post', '', body); else throw e1; }
        done.push({name: it.name, id: rec.id, created: true});
      } catch (e) { failed.push({name: it.name || it.id || '', error: String(e.message || e)}); }
    });
    return json_({ok: failed.length === 0, done: done, failed: failed});
  } catch (err) { return json_({ok: false, error: String(err.message || err)}); }
}
