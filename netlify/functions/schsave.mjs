// POST /api/schsave {items:[{id?,name?,site?,shift?,dept?,pos?,role?,off?}]}  (header x-we-token = W.E. Report unlock token)
// Updates people on the SmartSuite Schedule table, or adds new hires to it, via the Peak Apps Script.
import { valid } from "../lib/lock.mjs";
const env = k => (globalThis.Netlify ? Netlify.env.get(k) : process.env[k]) || "";
const json = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const URL_DEF = "https://script.google.com/macros/s/AKfycbyyqUBJIC4iuC7MgxT9mBnMb3o9sAWy24vBNgn2t5UWNc5_Yk_ZHn6cN3Y4CGOS_2DtEw/exec";
const DAYS = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
const txt = (v, n) => String(v == null ? "" : v).replace(/[\u0000-\u001f]/g, "").slice(0, n);
export default async (req) => {
  if (req.method !== "POST") return json({ ok: false, error: "method not allowed" }, 405);
  if (!valid(req)) return json({ ok: false, locked: true, error: "Enter the W.E. Report password to save." }, 401);
  const key = env("NH_WRITE_KEY"); if (!key) return json({ ok: false, error: "NH_WRITE_KEY is not set on Netlify." }, 503);
  let b = {}; try { b = await req.json(); } catch {}
  if (Array.isArray(b.archive)) { // bulk: move these Schedule records to shift = Archived
    const ids = b.archive.filter(x => /^[a-f0-9]{24}$/i.test(x)).slice(0, 300);
    if (!ids.length) return json({ ok: false, error: "nothing to archive" }, 400);
    try { const r = await fetch(env("NH_SYNC_URL") || URL_DEF, { method: "POST", redirect: "follow", headers: { "content-type": "text/plain" },
        body: JSON.stringify({ token: env("NH_SYNC_TOKEN") || "ups-K3XJWzFtm6iSQWjP8NhbqZm_", wkey: key, action: "scharchive", ids }) });
      const j = await r.json(); return json(j, j.ok || (j.done && j.done.length) ? 200 : 502); }
    catch (e) { return json({ ok: false, error: "Could not reach the Apps Script: " + e.message }, 502); }
  }
  const items = (Array.isArray(b.items) ? b.items : []).slice(0, 60).map(x => {
    const o = {};
    if (/^[a-f0-9]{24}$/i.test(x.id || "")) o.id = x.id;
    if (x.name) o.name = txt(x.name, 80);
    if (/^[a-f0-9]{24}$/i.test(x.site || "")) o.site = x.site;
    ["shift","dept","pos","role"].forEach(k => { if (x[k] !== undefined) o[k] = txt(x[k], 60); });
    if (Array.isArray(x.off)) o.off = x.off.filter(d => DAYS.includes(d));
    return o;
  }).filter(o => o.id || o.name);
  if (!items.length) return json({ ok: false, error: "nothing to save" }, 400);
  const u = new URL(env("NH_SYNC_URL") || URL_DEF);
  u.searchParams.set("action", "schsave"); u.searchParams.set("token", env("NH_SYNC_TOKEN") || "ups-K3XJWzFtm6iSQWjP8NhbqZm_");
  u.searchParams.set("wkey", key); u.searchParams.set("items", JSON.stringify(items));
  try { const r = await fetch(u, { redirect: "follow" }); const j = await r.json(); return json(j, j.ok || (j.done && j.done.length) ? 200 : 502); }
  catch (e) { return json({ ok: false, error: "Could not reach the Apps Script: " + e.message }, 502); }
};
export const config = { path: "/api/schsave" };
