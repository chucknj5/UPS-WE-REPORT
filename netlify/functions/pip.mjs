// GET /api/pip?site=…  -> saved PIP reviews (all sites, or one)      POST /api/pip {review} -> save (create / update)
// Both need the W.E. Report password (header x-we-token). Data lives in the "PIP" tab of the uAttend Google Sheet.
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
    if (req.method === "GET") { const site = new URL(req.url).searchParams.get("site") || ""; return json(await gs({ action: "piplist", site: site.slice(0, 80) })); }
    if (req.method === "POST") {
      let b = {}; try { b = await req.json(); } catch {}
      const s = JSON.stringify(b.review || {}); if (s.length > 40000) return json({ ok: false, error: "review too large" }, 400);
      return json(await gs({ action: "pipsave", review: b.review || {} }));
    }
    return json({ ok: false, error: "method not allowed" }, 405);
  } catch (e) { return json({ ok: false, error: "Google Sheets not reachable: " + e.message }, 502); }
};
export const config = { path: "/api/pip" };
