// GET  /api/whippy                       -> {senders:[{name,number}]}  (no keys)
// POST /api/whippy {ids,from,body,title,preview}   (header x-we-token = W.E. Report unlock token)
//   Looks up the phone numbers for the Schedule record ids (private column, via the Peak Apps Script),
//   then (unless preview) sends one Whippy SMS campaign from the chosen sender.
// Env: WHIPPY_PHONES = JSON [{name, key:"+1…", value:"<whippy key for that number>"}], NH_WRITE_KEY.
import { valid } from "../lib/lock.mjs";
const env = k => (globalThis.Netlify ? Netlify.env.get(k) : process.env[k]) || "";
const json = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const URL_DEF = "https://script.google.com/macros/s/AKfycbyyqUBJIC4iuC7MgxT9mBnMb3o9sAWy24vBNgn2t5UWNc5_Yk_ZHn6cN3Y4CGOS_2DtEw/exec";
const senders = () => { try { return JSON.parse(env("WHIPPY_PHONES") || "[]"); } catch { return []; } };
export default async (req) => {
  if (req.method === "GET") return json({ senders: senders().map(s => ({ name: s.name, number: s.key })) });
  if (req.method !== "POST") return json({ ok: false, error: "method not allowed" }, 405);
  if (!valid(req)) return json({ ok: false, locked: true, error: "Enter the W.E. Report password to text." }, 401);
  let b = {}; try { b = await req.json(); } catch {}
  const ids = (Array.isArray(b.ids) ? b.ids : []).filter(i => /^[a-f0-9]{24}$/i.test(i)).slice(0, 3000);
  if (!ids.length) return json({ ok: false, error: "No recipients." }, 400);
  // phones from the private column of the SCHEDULE tab
  let people = [];
  try {
    const r = await fetch(env("NH_SYNC_URL") || URL_DEF, { method: "POST", redirect: "follow", headers: { "content-type": "text/plain" },
      body: JSON.stringify({ token: env("NH_SYNC_TOKEN") || "ups-K3XJWzFtm6iSQWjP8NhbqZm_", action: "schphones", wkey: env("NH_WRITE_KEY"), ids }) });
    const j = await r.json(); if (!j.ok) throw new Error(j.error || "lookup failed"); people = j.people || [];
  } catch (e) { return json({ ok: false, error: "Phone lookup failed: " + e.message }, 502); }
  const withPhone = people.filter(p => /^\+\d{10,15}$/.test(p.phone || ""));
  const seen = new Set(), to = [];
  withPhone.forEach(p => { if (seen.has(p.phone)) return; seen.add(p.phone); to.push({ name: p.name, phone: p.phone, email: null, custom_a: p.site, custom_b: p.shift, custom_c: p.dept }); });
  const summary = { requested: ids.length, found: people.length, withPhone: withPhone.length, recipients: to.length, noPhone: people.filter(p => !/^\+\d{10,15}$/.test(p.phone || "")).map(p => p.name).slice(0, 50) };
  if (b.preview) return json({ ok: true, preview: true, ...summary });
  const msg = String(b.body || "").trim(), title = String(b.title || "").trim().slice(0, 120);
  if (!msg) return json({ ok: false, error: "Message is empty." }, 400);
  if (!to.length) return json({ ok: false, error: "None of these people have a phone number in SmartSuite." }, 400);
  const s = senders().find(x => x.key === b.from); if (!s) return json({ ok: false, error: "Pick a From phone." }, 400);
  try {
    const r = await fetch("https://api.whippy.co/v1/campaigns/sms", { method: "POST",
      headers: { accept: "application/json", "content-type": "application/json", "X-WHIPPY-KEY": s.value },
      body: JSON.stringify({ to, from: s.key, body: msg.slice(0, 1600), title: title || ("Schedule text " + new Date().toISOString().slice(0, 10)) }) });
    const t = await r.text();
    if (!r.ok) return json({ ok: false, error: "Whippy replied " + r.status + ": " + t.slice(0, 200), ...summary }, 502);
    return json({ ok: true, sent: true, from: s.name, ...summary });
  } catch (e) { return json({ ok: false, error: "Could not reach Whippy: " + e.message, ...summary }, 502); }
};
export const config = { path: "/api/whippy" };
