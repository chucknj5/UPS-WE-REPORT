// GET /api/attmark?we=YYYY-MM-DD -> attendance marks for that week (no password needed to read)
// POST /api/attmark {m:{name,site,date,mark,by}} -> set / clear a mark (needs the W.E. Report password, header x-we-token)
// Data lives in the "ATT MARKS" tab of the uAttend Google Sheet.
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
  try {
    if (req.method === "GET") { const we = (new URL(req.url).searchParams.get("we") || "").slice(0, 10); if (!/^\d{4}-\d{2}-\d{2}$/.test(we)) return json({ ok: false, error: "we required" }, 400); return json(await gs({ action: "attmarklist", we })); }
    if (req.method === "POST") {
      if (!valid(req)) return json({ ok: false, locked: true, error: "Enter the W.E. Report password." }, 401);
      let b = {}; try { b = await req.json(); } catch {}
      const m = b.m || {}; if (JSON.stringify(m).length > 2000) return json({ ok: false, error: "too large" }, 400);
      return json(await gs({ action: "attmarkset", m }));
    }
    return json({ ok: false, error: "method not allowed" }, 405);
  } catch (e) { return json({ ok: false, error: "Google Sheets not reachable: " + e.message }, 502); }
};
export const config = { path: "/api/attmark" };
