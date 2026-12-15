// GET /api/payadj?site=&we=  -> payroll adjustments      POST /api/payadj {adj} -> save (create / update)
// Both need the W.E. Report password (header x-we-token). Data lives in the "PAYROLL ADJ" tab of the uAttend Google Sheet.
import { valid } from "../lib/lock.mjs";
const env = k => (globalThis.Netlify ? Netlify.env.get(k) : process.env[k]) || "";
const json = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const URL_DEF = "https://script.google.com/macros/s/AKfycbyyqUBJIC4iuC7MgxT9mBnMb3o9sAWy24vBNgn2t5UWNc5_Yk_ZHn6cN3Y4CGOS_2DtEw/exec";
async function gs(payload) {
  const r = await fetch(env("NH_SYNC_URL") || URL_DEF, { method: "POST", redirect: "follow", headers: { "content-type": "text/plain" },
    body: JSON.stringify({ token: env("NH_SYNC_TOKEN") || "ups-K3XJWzFtm6iSQWjP8NhbqZm_", wkey: env("NH_WRITE_KEY"), ...payload }) });
  return r.json();
}
export default async (req) => {
  if (!valid(req)) return json({ ok: false, locked: true, error: "Enter the W.E. Report password." }, 401);
  try {
    if (req.method === "GET") { const q = new URL(req.url).searchParams; return json(await gs({ action: "adjlist", site: (q.get("site") || "").slice(0, 80), we: (q.get("we") || "").slice(0, 10) })); }
    if (req.method === "POST") {
      let b = {}; try { b = await req.json(); } catch {}
      if (Array.isArray(b.adjs)) { if (JSON.stringify(b.adjs).length > 400000 || b.adjs.length > 200) return json({ ok: false, error: "too many rows (max 200)" }, 400); return json(await gs({ action: "adjsavemany", adjs: b.adjs })); }
      const s = JSON.stringify(b.adj || {}); if (s.length > 8000) return json({ ok: false, error: "too large" }, 400);
      return json(await gs({ action: "adjsave", adj: b.adj || {} }));
    }
    return json({ ok: false, error: "method not allowed" }, 405);
  } catch (e) { return json({ ok: false, error: "Google Sheets not reachable: " + e.message }, 502); }
};
export const config = { path: "/api/payadj" };
