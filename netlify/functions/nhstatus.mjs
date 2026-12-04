// POST /api/nhstatus  {updates:[{id,status}]}  (header x-we-token = W.E. Report unlock token)
// Pushes New Hire status changes to SmartSuite through the Peak Apps Script (SmartSuite token stays in Google).
import { valid } from "../lib/lock.mjs";
const env = k => (globalThis.Netlify ? Netlify.env.get(k) : process.env[k]) || "";
const json = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const URL_DEF = "https://script.google.com/macros/s/AKfycbyyqUBJIC4iuC7MgxT9mBnMb3o9sAWy24vBNgn2t5UWNc5_Yk_ZHn6cN3Y4CGOS_2DtEw/exec";
export default async (req) => {
  if (req.method !== "POST") return json({ ok: false, error: "method not allowed" }, 405);
  if (!valid(req)) return json({ ok: false, locked: true, error: "Enter the W.E. Report password to save statuses." }, 401);
  const key = env("NH_WRITE_KEY"); if (!key) return json({ ok: false, error: "NH_WRITE_KEY is not set on Netlify." }, 503);
  let b = {}; try { b = await req.json(); } catch {}
  const ups = (Array.isArray(b.updates) ? b.updates : []).filter(u => /^[a-f0-9]{24}$/i.test(String(u.id || "")) && /^[A-Za-z0-9_-]{2,40}$/.test(String(u.status || ""))).slice(0, 100);
  if (!ups.length) return json({ ok: false, error: "nothing to save" }, 400);
  const u = new URL(env("NH_SYNC_URL") || URL_DEF);
  u.searchParams.set("action", "nhsetstatus"); u.searchParams.set("token", env("NH_SYNC_TOKEN") || "ups-K3XJWzFtm6iSQWjP8NhbqZm_");
  u.searchParams.set("wkey", key); u.searchParams.set("items", JSON.stringify(ups.map(x => [x.id, x.status])));
  try {
    const r = await fetch(u, { redirect: "follow" }); const j = await r.json();
    return json(j, j.ok ? 200 : 502);
  } catch (e) { return json({ ok: false, error: "Could not reach the Apps Script: " + e.message }, 502); }
};
export const config = { path: "/api/nhstatus" };
