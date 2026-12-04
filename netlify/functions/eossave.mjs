// POST /api/eossave {date,site,dept,...}  (header x-we-token = W.E. Report unlock token)
// Creates or updates the SmartSuite EoS record for date + site + department via the Peak Apps Script.
import { valid } from "../lib/lock.mjs";
const env = k => (globalThis.Netlify ? Netlify.env.get(k) : process.env[k]) || "";
const json = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const URL_DEF = "https://script.google.com/macros/s/AKfycbyyqUBJIC4iuC7MgxT9mBnMb3o9sAWy24vBNgn2t5UWNc5_Yk_ZHn6cN3Y4CGOS_2DtEw/exec";
const NUM = ["planHrs","planVol","planHC","startAct","startReq","nh","fullAct","fullReq","actHrs","actVol","rolled"], CHK = ["setup","pre","eos"];
export default async (req) => {
  if (req.method !== "POST") return json({ ok: false, error: "method not allowed" }, 405);
  if (!valid(req)) return json({ ok: false, locked: true, error: "Enter the W.E. Report password to save." }, 401);
  const key = env("NH_WRITE_KEY"); if (!key) return json({ ok: false, error: "NH_WRITE_KEY is not set on Netlify." }, 503);
  let b = {}; try { b = await req.json(); } catch {}
  const d = { date: String(b.date || ""), site: String(b.site || ""), dept: String(b.dept || "").slice(0, 60), startTime: String(b.startTime || "").slice(0, 5) };
  NUM.forEach(k => { const v = b[k]; if (v !== "" && v != null && isFinite(+v) && +v >= 0 && +v < 1e8) d[k] = +v; });
  CHK.forEach(k => { if (typeof b[k] === "boolean") d[k] = b[k]; });
  const u = new URL(env("NH_SYNC_URL") || URL_DEF);
  u.searchParams.set("action", "eossave"); u.searchParams.set("token", env("NH_SYNC_TOKEN") || "ups-K3XJWzFtm6iSQWjP8NhbqZm_");
  u.searchParams.set("wkey", key); u.searchParams.set("data", JSON.stringify(d));
  try { const r = await fetch(u, { redirect: "follow" }); const j = await r.json(); return json(j, j.ok ? 200 : 502); }
  catch (e) { return json({ ok: false, error: "Could not reach the Apps Script: " + e.message }, 502); }
};
export const config = { path: "/api/eossave" };
