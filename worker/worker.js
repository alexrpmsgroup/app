// @ts-nocheck  (plain JavaScript: tells the Cloudflare editor not to type-check it)
/* CENTURY 21 Rustenburg – online rental applications and online register search (Cloudflare Worker, paid plan).
   The tenant's page (app.rpmsgroup.co.za/apply.html) talks only to this service. It checks the
   one-time link, then writes the application into the vault with the app's own Microsoft identity
   ("C21 apply service", permission on the vault site only).

   Settings (Cloudflare → Worker → Settings → Variables):
     TENANT_ID, CLIENT_ID          – from the Entra app registration
     CLIENT_SECRET   (secret)      – from the Entra app registration
     SITE_HOST  = rpmsgroup.sharepoint.com
     SITE_PATH  = /sites/vault
     RENTALS_EMAIL = bernadette.coetzer@century21.co.za
     OFFICE_EMAIL  = rustenburg@century21.co.za
     ALLOW_ORIGIN  = https://app.rpmsgroup.co.za
   SMS code check (optional; switched on when SMS_PROVIDER is set):
     SMS_PROVIDER  = smsportal | bulksms
     SMS_KEY       (secret) – SMSPortal client ID, or BulkSMS username / token ID
     SMS_SECRET    (secret) – SMSPortal API secret, or BulkSMS password / token secret
*/
const MAX_TOTAL = 60e6, MAX_FILE = 15e6, MAX_FILES = 40;
let TOKEN = null, SITE = null, LISTS = null, DRIVE = null;

export default {
  async fetch(req, env) {
    const cors = { "Access-Control-Allow-Origin": env.ALLOW_ORIGIN || "*", "Access-Control-Allow-Methods": "GET,POST,OPTIONS", "Access-Control-Allow-Headers": "Content-Type, Authorization, X-Key", "Access-Control-Max-Age": "86400", "Timing-Allow-Origin": env.ALLOW_ORIGIN || "*", "Vary": "Origin" };
    const out = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { ...cors, "Content-Type": "application/json", "Cache-Control": "no-store" } });
    if (req.method === "OPTIONS") return new Response(null, { headers: cors });
    const url = new URL(req.url);
    try {
      if (url.pathname === "/" ) return out({ ok: true, service: "C21 Rustenburg applications" });
      if (url.pathname === "/diag") { // checks the Microsoft connection; shows no secrets
        const d = { secret: !!env.CLIENT_SECRET, sms: !!env.SMS_PROVIDER };
        try { await token(env); d.token = "ok"; } catch (e) { d.token = e.message.slice(0, 200); return out(d); }
        try { await site(env); d.site = "ok"; await listId(env, "Tenants"); d.lists = "ok"; await drive(env); d.library = "ok"; } catch (e) { d.error = e.message.slice(0, 300); }
        return out(d);
      }
      if (url.pathname === "/api/deals/mine") return out(await dealsMine(env, req));
      if (url.pathname === "/api/deals/scan" && req.method === "POST") return out(await dealsScan(env, req));
      if (url.pathname === "/api/deals/daily" && req.method === "POST") return out(await dealsDaily(env, req));
      if (url.pathname === "/api/deals/run" && req.method === "POST") return out(await dealsScanVault(env, req));
      if (url.pathname === "/api/deals/morning" && req.method === "POST") return out(await dealsDailyOnce(env));
      if (url.pathname === "/api/reg/file") return await regFileOut(env, req, url, cors);
      if (url.pathname === "/api/offer/sellers") return out(await offerSellers(env, req, url));
      if (url.pathname.startsWith("/api/reg/")) return out(await regApi(env, req, url));
      if (url.pathname === "/api/app" && req.method === "GET") {
        const { item } = await checkLink(env, url.searchParams.get("a"));
        const X = item.X, a0 = (X.apps || [])[0] || {};
        const otp = X.otp || {};
        return out({ property: item.f.Property || (X.A || {}).property || "", rent: item.f.Rent || (X.A || {}).rent || "", type: (X.A || {}).type || "Individual", occupy: (X.A || {}).occupy || "", pre: !!(X.A || {}).pre,
          first: a0.first || "", surname: a0.surname || "", cell: a0.cell || "", email: a0.email || "", agent: item.f.AgentName || "", expires: X.invite.exp,
          otp: !!env.SMS_PROVIDER && !!intl(a0.cell), otpTo: mask(a0.cell), otpDone: !!otp.verifiedAt });
      }
      if (url.pathname === "/api/otp" && req.method === "POST") {
        const b = await req.json(), { item, id } = await checkLink(env, b.a);
        return out(await otpSend(env, id, item, !!b.reset));
      }
      if (url.pathname === "/api/otp/verify" && req.method === "POST") {
        const b = await req.json(), { item, id } = await checkLink(env, b.a);
        return out(await otpVerify(env, id, item, String(b.code || "")));
      }
      if (url.pathname === "/api/app" && req.method === "POST") {
        const len = +req.headers.get("content-length") || 0; if (len > MAX_TOTAL * 1.4) return out({ error: "The documents are too big. Please send fewer or smaller files." }, 413);
        const body = await req.json();
        const { item, id } = await checkLink(env, body.a);
        if (env.SMS_PROVIDER && intl(((item.X.apps || [])[0] || {}).cell)) {
          const o = item.X.otp || {};
          if (!o.verifiedAt || !o.proof || !eq(await sha256(String(body.proof || "")), o.proof)) throw bad("Please confirm your cell number with the SMS code first.", 403);
        }
        const res = await submit(env, id, item, body, req);
        return out(res);
      }
      return out({ error: "Not found" }, 404);
    } catch (e) {
      const s = e.status || 500;
      if (s >= 500) console.error(e.stack || e.message);
      return out({ error: s >= 500 ? "Something went wrong on our side. Please try again in a few minutes, or phone the office on 014 592 1629." : e.message }, s);
    }
  }
};

const bad = (m, s = 400) => Object.assign(new Error(m), { status: s });
async function sha256(s) { const d = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s)); return [...new Uint8Array(d)].map(b => b.toString(16).padStart(2, "0")).join(""); }
function eq(a, b) { if (a.length !== b.length) return false; let r = 0; for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i); return r === 0; }

async function checkLink(env, code) {
  const m = /^(\d{1,9})\.([\w-]{20,80})$/.exec(code || ""); if (!m) throw bad("This link is incomplete. Please open the full link from your email or WhatsApp.");
  const id = +m[1], item = await getItem(env, "Tenants", id).catch(e => { console.error("getItem " + id + ": " + e.message); return null; });
  const gone = bad("This link has expired or was already used. Please ask the agent for a new one.", 410);
  if (!item) throw gone;
  let X = {}; try { X = JSON.parse(item.f.AppData || "{}"); } catch (e) {}
  const inv = X.invite || {};
  if (item.f.AppStatus !== "Sent to tenant" || !inv.hash || !inv.exp || new Date(inv.exp) < new Date()) throw gone;
  if (!eq(await sha256(m[2]), inv.hash)) throw gone;
  item.X = X; return { item, id };
}

/* ---------- Microsoft Graph ---------- */
async function token(env) {
  if (TOKEN && TOKEN.exp > Date.now() + 60000) return TOKEN.v;
  const r = await fetch(`https://login.microsoftonline.com/${env.TENANT_ID}/oauth2/v2.0/token`, { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: env.CLIENT_ID, client_secret: env.CLIENT_SECRET, scope: "https://graph.microsoft.com/.default", grant_type: "client_credentials" }) });
  const j = await r.json(); if (!r.ok) throw new Error("token " + r.status + " " + JSON.stringify(j).slice(0, 300));
  TOKEN = { v: j.access_token, exp: Date.now() + j.expires_in * 1000 }; return TOKEN.v;
}
async function g(env, path, o = {}) {
  const h = { Authorization: "Bearer " + await token(env), ...(o.headers || {}) };
  let body = o.body; if (body && !(body instanceof ArrayBuffer) && !(body instanceof Uint8Array)) { h["Content-Type"] = "application/json"; body = JSON.stringify(body); }
  const r = await fetch(path.startsWith("http") ? path : "https://graph.microsoft.com/v1.0" + path, { method: o.method || (body ? "POST" : "GET"), headers: h, body });
  if (!r.ok) { const t = await r.text(); throw new Error(`graph ${r.status} ${path.slice(0, 120)} ${t.slice(0, 300)}`); }
  return r.status === 204 ? null : r.json();
}
async function site(env) { if (!SITE) SITE = (await g(env, `/sites/${env.SITE_HOST}:${env.SITE_PATH}?$select=id`)).id; return SITE; }
async function listId(env, title) {
  if (!LISTS) { LISTS = {}; for (const l of (await g(env, `/sites/${await site(env)}/lists?$select=id,displayName,name&$top=200`)).value) LISTS[l.displayName] = LISTS[l.name] = l.id; }
  if (!LISTS[title]) throw new Error("list not found: " + title); return LISTS[title];
}
async function getItem(env, list, id) { const it = await g(env, `/sites/${await site(env)}/lists/${await listId(env, list)}/items/${id}?$expand=fields`); return { id: it.id, f: it.fields }; }
async function setFields(env, list, id, f) { return g(env, `/sites/${await site(env)}/lists/${await listId(env, list)}/items/${id}/fields`, { method: "PATCH", body: f }); }
async function addItem(env, list, f) { return g(env, `/sites/${await site(env)}/lists/${await listId(env, list)}/items`, { body: { fields: f } }); }
async function drive(env) {
  if (!DRIVE) { const d = (await g(env, `/sites/${await site(env)}/drives?$select=id,name,webUrl`)).value.find(x => /\/TenantDocs$/i.test(decodeURIComponent(x.webUrl))); if (!d) throw new Error("TenantDocs library missing"); DRIVE = d.id; }
  return DRIVE;
}
async function upload(env, folder, name, bytes, type) {
  const d = await drive(env), p = `/drives/${d}/root:/${folder}/${encodeURIComponent(name)}`;
  if (bytes.length < 3.9e6) return g(env, p + ":/content", { method: "PUT", body: bytes, headers: { "Content-Type": type || "application/octet-stream" } });
  const s = await g(env, p + ":/createUploadSession", { body: { item: { "@microsoft.graph.conflictBehavior": "rename" } } });
  const r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Range": `bytes 0-${bytes.length - 1}/${bytes.length}` }, body: bytes });
  if (!r.ok) throw new Error("upload " + r.status + " " + (await r.text()).slice(0, 200));
}

/* ---------- SMS code check ---------- */
const intl = c => { const d = String(c || "").replace(/\D/g, ""); return /^0\d{9}$/.test(d) ? "27" + d.slice(1) : /^27\d{9}$/.test(d) ? d : ""; };
const mask = c => { const d = String(c || "").replace(/\D/g, ""); return d.length >= 10 ? d.slice(0, 3) + " *** " + d.slice(-4) : ""; };
async function saveX(env, id, X) { await setFields(env, "Tenants", id, { AppData: JSON.stringify(X) }); }
async function otpSend(env, id, item, reset) {
  if (!env.SMS_PROVIDER) throw bad("The SMS check isn't switched on.", 400);
  const X = item.X, cell = ((X.apps || [])[0] || {}).cell, to = intl(cell); if (!to) throw bad("There is no cell number on this application. Please ask the agent.", 400);
  const o = { ...(X.otp || {}) }; if (o.verifiedAt && !reset) return { ok: true, done: true }; if (reset) { o.verifiedAt = null; o.proof = null; }
  if ((o.sends || 0) >= 4) throw bad("Too many codes were sent. Please ask the agent for a new link.", 429);
  if (o.sentAt && Date.now() - new Date(o.sentAt) < 45000) throw bad("Please wait a minute before asking for another code.", 429);
  const code = String(100000 + (crypto.getRandomValues(new Uint32Array(1))[0] % 900000));
  await sms(env, to, `CENTURY 21 Rustenburg: your code is ${code}. It works for 10 minutes. Don't share it with anyone.`);
  X.otp = { ...o, hash: await sha256(id + ":" + code), exp: new Date(Date.now() + 600000).toISOString(), tries: 0, sends: (o.sends || 0) + 1, sentAt: new Date().toISOString(), to: mask(cell) };
  await saveX(env, id, X);
  return { ok: true, to: mask(cell) };
}
async function otpVerify(env, id, item, code) {
  const X = item.X, o = X.otp || {};
  if (o.verifiedAt) return { ok: true, done: true };
  if (!o.hash) throw bad("Ask for a code first.", 400);
  if ((o.tries || 0) >= 3) throw bad("Too many wrong codes. Ask for a new code.", 429);
  if (new Date(o.exp) < new Date()) throw bad("The code has expired. Ask for a new one.", 400);
  if (!eq(await sha256(id + ":" + code.replace(/\D/g, "")), o.hash)) { X.otp = { ...o, tries: (o.tries || 0) + 1 }; await saveX(env, id, X); throw bad(`That code is wrong. ${2 - (o.tries || 0) > 0 ? (2 - (o.tries || 0)) + " tries left." : "Ask for a new code."}`, 400); }
  const proof = [...crypto.getRandomValues(new Uint8Array(18))].map(b => b.toString(16).padStart(2, "0")).join("");
  X.otp = { ...o, hash: null, verifiedAt: new Date().toISOString(), proof: await sha256(proof) };
  await saveX(env, id, X);
  return { ok: true, proof };
}
async function sms(env, to, text) {
  const p = String(env.SMS_PROVIDER || "").toLowerCase(); let r;
  if (p === "smsportal") {
    const a = await fetch("https://rest.smsportal.com/v1/Authentication", { headers: { Authorization: "Basic " + btoa(env.SMS_KEY + ":" + env.SMS_SECRET) } });
    const j = await a.json(); if (!a.ok) throw new Error("sms auth " + a.status);
    r = await fetch("https://rest.smsportal.com/v1/bulkmessages", { method: "POST", headers: { Authorization: "Bearer " + j.token, "Content-Type": "application/json" }, body: JSON.stringify({ messages: [{ content: text, destination: to }] }) });
  } else if (p === "bulksms") {
    r = await fetch("https://api.bulksms.com/v1/messages", { method: "POST", headers: { Authorization: "Basic " + btoa(env.SMS_KEY + ":" + env.SMS_SECRET), "Content-Type": "application/json" }, body: JSON.stringify({ to: "+" + to, body: text }) });
  } else throw new Error("unknown SMS_PROVIDER");
  if (!r.ok) throw new Error("sms " + r.status + " " + (await r.text()).slice(0, 200));
}

/* ---------- property register: online search, so phones don't download the whole register ----------
   The caller sends their own SharePoint sign-in (Bearer token). It is only used to ask SharePoint whether
   that person may open the register files (and the owners folder); it is never stored. The data itself is
   read with this service's own vault permission and kept in memory, refreshed when the register version changes. */
const REG_DIR = "Property Register/6 App data/", OWN_DIR = "Property Register/5 Owners (restricted)/App owners/";
const RG = { drive: null, idx: null, idxAt: 0, v: null, search: null, own: null, subs: new Map(), ok: new Map() };
const SYN = [[/\blaan\b/g, "avenue"], [/\bstraat\b/g, "street"], [/\bstr\b/g, "street"], [/\bst\b/g, "street"], [/\bave?\b/g, "avenue"], [/\brd\b/g, "road"], [/\bweg\b/g, "road"], [/\brylaan\b/g, "drive"], [/\bdr\b/g, "drive"], [/\bsingel\b/g, "crescent"], [/\bcres\b/g, "crescent"], [/\bext\.?\s*(\d+)/g, "ext $1"], [/\bx\s*0*(\d+)/g, "ext $1"]];
const nrm = s => { s = " " + String(s || "").toLowerCase().replace(/[^a-z0-9 ]+/g, " ") + " "; SYN.forEach(([a, b]) => s = s.replace(a, b)); return s.replace(/\s+/g, " ").trim(); }; // same as the app
async function salesDrive(env) {
  if (!RG.drive) { const d = (await g(env, `/sites/${await site(env)}/drives?$select=id,name,webUrl`)).value.find(x => /\/Sales$/i.test(decodeURIComponent(x.webUrl))); if (!d) throw new Error("Sales library missing"); RG.drive = d.id; }
  return RG.drive;
}
async function regJson(env, path) {
  const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${await salesDrive(env)}/root:/${path.split("/").map(encodeURIComponent).join("/")}:/content`, { headers: { Authorization: "Bearer " + await token(env) } });
  if (!r.ok) throw new Error("register file " + r.status + " " + path.split("/").pop());
  return r.json();
}
async function regLoad(env) {
  if (!RG.idx || Date.now() - RG.idxAt > 5 * 60e3) { RG.idx = await regJson(env, REG_DIR + "reg-index.json"); RG.idxAt = Date.now(); }
  if (RG.v !== RG.idx.v) { RG.v = RG.idx.v; RG.search = null; RG.own = null; RG.subs.clear(); }
  if (!RG.search) { const parts = await Promise.all(["reg-search-1.json", "reg-search-2.json"].map(f => regJson(env, REG_DIR + f))); const sn = Object.fromEntries((RG.idx.suburbs || []).map(x => [x.k, x.name]));
    RG.search = parts.flat().map(x => [x[0], x[1], x[2], nrm(x[2] + " " + (sn[x[1]] || ""))]); }
  return RG.idx;
}
// may this person open the register (and the owners)? Checked against SharePoint with their own sign-in, remembered 10 minutes
async function regAccess(env, req) {
  const tok = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, ""); if (tok.length < 100) throw bad("Please sign in to the app again.", 401);
  const key = await sha256(tok), hit = RG.ok.get(key); if (hit && hit.at > Date.now() - 10 * 60e3) return hit;
  const can = async p => (await fetch(`https://${env.SITE_HOST}${env.SITE_PATH}/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent((env.SITE_PATH + "/Sales/" + p).replace(/'/g, "''"))}')?$select=Length`, { headers: { Authorization: "Bearer " + tok, Accept: "application/json;odata=nometadata" } })).ok;
  if (!(await can(REG_DIR + "reg-index.json"))) throw bad("Your account can't open the property register.", 403);
  const a = { at: Date.now(), own: await can(OWN_DIR + "access.json") };
  if (RG.ok.size > 500) RG.ok.clear(); RG.ok.set(key, a); return a;
}
// any register data file, compressed by Cloudflare on the way (SharePoint sends them uncompressed: about 8 times smaller)
const FILE_OK = /^(6 App data\/reg-[a-z0-9-]+\.json|5 Owners \(restricted\)\/App owners\/(own-[a-z0-9-]+|access)\.json)$/;
async function regFileOut(env, req, url, cors) {
  const p = String(url.searchParams.get("p") || ""); if (!FILE_OK.test(p)) throw bad("Not found", 404);
  const acc = await regAccess(env, req); if (p.startsWith("5 ") && !acc.own) throw bad("No access to owners.", 403);
  const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${await salesDrive(env)}/root:/${("Property Register/" + p).split("/").map(encodeURIComponent).join("/")}:/content`, { headers: { Authorization: "Bearer " + await token(env) } });
  if (r.status === 404) throw bad("Not found", 404); if (!r.ok) throw new Error("register file " + r.status);
  return new Response(r.body, { headers: { ...cors, "Content-Type": "application/json; charset=utf-8", "Cache-Control": "private, no-store" } });
}
async function regApi(env, req, url) {
  const acc = await regAccess(env, req), idx = await regLoad(env);
  if (url.pathname === "/api/reg/search") {
    const q = nrm(url.searchParams.get("q")).slice(0, 80), lim = Math.min(+url.searchParams.get("n") || 40, 60);
    if (q.length < 2) return { v: idx.v, subs: [], hits: [], total: 0, own: [] };
    const toks = q.split(" "), nums = toks.filter(t => /^\d+[a-z]?$/.test(t)), words = toks.filter(t => !/^\d+[a-z]?$/.test(t));
    const nre = nums.map(n => new RegExp("(^| )" + n + "( |$)")), first = nums.length ? new RegExp("^" + nums[0] + " ") : null;
    const subs = nums.length ? [] : (idx.suburbs || []).filter(s => words.length && words.every(w => nrm(s.name).includes(w))).slice(0, 4).map(s => ({ k: s.k, name: s.name, n: s.n }));
    const a = [], b = []; let total = 0;
    for (const r of RG.search) { const t = r[3]; if (!words.every(w => t.includes(w))) continue; if (nums.length && !nre.every(x => x.test(t))) continue;
      total++; const row = [r[0], r[1], r[2]]; if (first && first.test(t)) { if (a.length < lim) a.push(row); } else if (b.length < lim) b.push(row); if (total > 400) break; }
    let own = [];
    if (acc.own && words.length && !nums.length) {
      if (!RG.own) { try { RG.own = (await regJson(env, OWN_DIR + "own-search.json")).map(x => [x[0], x[1], x[2], nrm(x[2])]); } catch (e) { RG.own = []; } }
      for (const r of RG.own) if (words.every(w => r[3].includes(w))) { own.push([r[0], r[1], r[2]]); if (own.length > 30) break; }
    }
    return { v: idx.v, subs, hits: [...a, ...b].slice(0, lim), total, own };
  }
  if (url.pathname === "/api/reg/prop") {
    const k = S(url.searchParams.get("k"), 60), id = S(url.searchParams.get("id"), 30);
    if (!(idx.suburbs || []).some(s => s.k === k)) throw bad("Unknown suburb.", 404);
    let rows = RG.subs.get(k); if (!rows) { rows = (await regJson(env, REG_DIR + `reg-${k}.json`)).rows; if (RG.subs.size >= 6) RG.subs.delete(RG.subs.keys().next().value); RG.subs.set(k, rows); }
    const row = rows.find(x => String(x[0]) === id); if (!row) throw bad("Property not found.", 404);
    return { v: idx.v, k, row };
  }
  throw bad("Not found", 404);
}

/* ---------- seller ID numbers for an offer to purchase ----------
   Any agent making an offer gets the registered owners (and their ID numbers from the original valuation roll)
   of that one listing's property, nothing else. The property must match the listing's erf or street address.
   Every lookup is logged in App owners/ID lookups log/. */
async function offerSellers(env, req, url) {
  const acc = await regAccess(env, req), idx = await regLoad(env);
  const lid = S(url.searchParams.get("listing"), 12), k = S(url.searchParams.get("k"), 60), pid = S(url.searchParams.get("id"), 30);
  if (!/^\d+$/.test(lid) || !(idx.suburbs || []).some(s => s.k === k)) throw bad("Unknown listing or property.", 404);
  const tok = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  const meR = await fetch(`https://${env.SITE_HOST}${env.SITE_PATH}/_api/web/currentuser?$select=Title,Email`, { headers: { Authorization: "Bearer " + tok, Accept: "application/json;odata=nometadata" } });
  if (!meR.ok) throw bad("Please sign in to the app again.", 401); const me = await meR.json();
  const L = (await getItem(env, "Listings", lid)).f;
  let rows = RG.subs.get(k); if (!rows) { rows = (await regJson(env, REG_DIR + `reg-${k}.json`)).rows; if (RG.subs.size >= 6) RG.subs.delete(RG.subs.keys().next().value); RG.subs.set(k, rows); }
  const row = rows.find(x => String(x[0]) === pid); if (!row) throw bad("Property not found.", 404);
  // the property must be this listing's: same erf, or same street number and street name
  const erfL = String(L.ErfNumber || "").replace(/\D.*$/, ""), title = nrm(L.Title || [L.StreetNumber, L.StreetName].join(" "));
  const stno = String(row[6] || ""), street = nrm(row[7] || "").split(" ")[0] || "";
  const okErf = erfL && erfL === String(row[2] || ""), okAddr = stno && street && new RegExp("(^| )" + stno + " " + street).test(title);
  const unit = String(row[4] || ""), okUnit = unit && new RegExp("unit " + unit + "\\b").test(title) && nrm(row[5] || "").split(" ").filter(w => w.length > 2).some(w => title.includes(w));
  if (!okErf && !okAddr && !okUnit) throw bad("That property doesn't match the listing's address.", 403);
  if (!RG.ids || RG.idsV !== RG.v) { RG.ids = await regJson(env, OWN_DIR + "own-ids.json"); RG.idsV = RG.v; }
  let own = null; try { own = (await regJson(env, OWN_DIR + `own-${k}.json`))[pid] || null; } catch (e) {}
  const owners = own && own.o ? own.o.split(";").map(x => x.trim()).filter(Boolean) : [];
  const ids = own && own.d ? [] : (RG.ids[pid] || []); // sold since the roll: the roll's IDs are the previous owner's
  const at = new Date().toISOString();
  try { await fetch(`https://graph.microsoft.com/v1.0/drives/${await salesDrive(env)}/root:/${(OWN_DIR + "ID lookups log/" + at.replace(/[:.]/g, "-") + " L" + lid + ".json").split("/").map(encodeURIComponent).join("/")}:/content`,
    { method: "PUT", headers: { Authorization: "Bearer " + await token(env), "Content-Type": "application/json" }, body: JSON.stringify({ at, by: me.Title, email: me.Email, listing: lid, title: L.Title || "", k, pid, ids: ids.length, ownerAccess: !!acc.own }) }); } catch (e) { console.error("id log", e.message); }
  return { owners, ids, src: own && own.d ? "LOOM transfer " + own.d : "valuation roll" };
}

/* ---------- submit ---------- */
const S = (v, n = 300) => String(v == null ? "" : v).replace(/[\u0000-\u001f]/g, " ").trim().slice(0, n);
const num = v => +String(v || "").replace(/[^\d.]/g, "") || 0;
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const R = n => "R " + Math.round(num(n)).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ");
const PERSON = ["renting", "title", "first", "surname", "idno", "marital", "cell", "email", "address", "years", "curLandlord", "curLandlordTel", "curRent", "employer", "position", "empTel", "empYears", "gross", "net"];
const COMPANY = ["name", "kind", "reg", "vatReg", "vat", "business", "address", "tel", "email", "years", "turnover", "profit", "occupant", "occupantCell"];
const AFIELDS = ["occupy", "lease", "adults", "children", "pets", "petsNote", "vehicles"];

async function submit(env, id, item, b, req) {
  const X = item.X, now = new Date().toISOString(), co = b.A && b.A.type === "Company";
  const pick = (o, keys, n) => Object.fromEntries(keys.map(k => [k, S((o || {})[k], n)]));
  const apps = (Array.isArray(b.apps) ? b.apps : []).slice(0, co ? 1 : 2).map(p => pick(p, PERSON));
  if (!apps.length || !apps[0].first || !apps[0].surname || !apps[0].idno) throw bad("Please fill in the name and ID number.");
  const sigs = (Array.isArray(b.sigs) ? b.sigs : []).slice(0, apps.length);
  if (sigs.length < apps.length || sigs.some(s => typeof s !== "string" || s.length < 200)) throw bad("Each person must sign.");
  const files = (Array.isArray(b.files) ? b.files : []).slice(0, MAX_FILES);
  // documents and signatures into the locked TenantDocs library, folder = application number
  const docs = {}, saved = [];
  for (const [i, f] of files.entries()) {
    if (!/^(image\/(jpeg|png|webp|heic|heif)|application\/pdf)$/.test(f.type || "")) continue;
    const bytes = Uint8Array.from(atob(String(f.b64 || "")), c => c.charCodeAt(0)); if (!bytes.length || bytes.length > MAX_FILE) continue;
    const slug = S(f.doc, 60).toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "") || "document";
    const name = `doc-${slug}-${i + 1}-${Date.now()}.${f.type === "application/pdf" ? "pdf" : f.type === "image/png" ? "png" : "jpg"}`;
    await upload(env, String(id), name, bytes, f.type); saved.push(name); docs[S(f.doc, 60)] = (docs[S(f.doc, 60)] || 0) + 1;
  }
  for (const [i, s] of sigs.entries()) { const bytes = Uint8Array.from(atob(s), c => c.charCodeAt(0)); await upload(env, String(id), `sig-applicant${i + 1}-${Date.now()}.png`, bytes, "image/png"); }
  const A = { ...(X.A || {}), ...pick(b.A, AFIELDS), type: co ? "Company" : "Individual", notes: S((b.A || {}).notes, 2000), docs, company: co ? pick((b.A || {}).company, COMPANY) : (X.A || {}).company };
  const nx = { ...X, A, apps: apps.map(p => ({ ...p, sigSaved: true, sigAt: now })), docFolder: true,
    consent: { text: S(b.consent, 4000), at: now, comms: !!b.comms, commsText: S(b.commsText, 600) },
    remote: { submittedAt: now, ip: req.headers.get("cf-connecting-ip") || "", ua: S(req.headers.get("user-agent"), 200), cellVerified: X.otp && X.otp.verifiedAt ? { to: X.otp.to, at: X.otp.verifiedAt } : null },
    invite: { ...X.invite, hash: null, usedAt: now },
    log: [...(X.log || []), { status: "Submitted", by: "Tenant (online form)", at: now }] };
  const title = co && A.company && A.company.name ? A.company.name : `${apps[0].first} ${apps[0].surname}`;
  await setFields(env, "Tenants", id, { Title: title, AppStatus: "Submitted", ApplicantCell: apps[0].cell, ApplicantEmail: apps[0].email, NetIncome: apps.reduce((t, p) => t + num(p.net), 0), AppData: JSON.stringify(nx) });
  // contacts register, for future property-related communication when the tenant agreed
  for (const p of apps) await upsertContact(env, { first: p.first, surname: p.surname, cell: p.cell, email: p.email, property: item.f.Property, listingId: item.f.ListingId, agentName: item.f.AgentName, agentUid: X.agentUid || 0, comms: !!b.comms, at: now }).catch(e => console.error("contact", e.message));
  // emails through the Outbox (Zapier sends them)
  const staff = [env.RENTALS_EMAIL, item.f.AgentEmail].filter(Boolean);
  const gross = co ? num(A.company && A.company.turnover) : apps.reduce((t, p) => t + num(p.gross), 0), rent = num(item.f.Rent || A.rent), af = rent && gross ? Math.round(100 * rent / gross) + "%" : "not given";
  await addItem(env, "Outbox", { Title: `New rental application (online): ${title} for ${item.f.Property || "a property"}`, Kind: "Application submitted", To: env.RENTALS_EMAIL, Cc: [env.OFFICE_EMAIL, item.f.AgentEmail].filter(Boolean).join(";"), ReplyTo: staff.join(";"), ...(item.f.ListingId ? { ListingId: item.f.ListingId } : {}),
    Body: wrap(`Good day,<br><br><b>${esc(title)}</b> filled in the online rental application that ${esc(item.f.AgentName || "the agent")} sent. It is under <b>Applications</b> in the app, with ${saved.length} document${saved.length === 1 ? "" : "s"}.`,
      [["Property", item.f.Property], ["Applicant", title + (co ? " (company / trust)" : "")], ["Wants to move in", A.occupy || "not given"], ["Rent", R(rent)], [co ? "Rent vs turnover" : "Rent vs income", af], ["Occupants", `${A.adults || 0} adult(s), ${A.children || 0} child(ren)`], ["Future property communication", b.comms ? "Yes" : "No"]], true) });
  const to = apps.map(p => p.email).filter(Boolean).join(";");
  if (to) await addItem(env, "Outbox", { Title: A.pre ? "We received your rental pre-qualification application" : `We received your rental application for ${item.f.Property || "the property"}`, Kind: "Application received", To: to, Cc: staff.join(";"), ReplyTo: staff.join(";"),
    Body: wrap(`Good day ${esc(apps[0].first.split(" ")[0])},<br><br>Thank you. We received your ${A.pre ? "rental pre-qualification application" : `application to rent <b>${esc(item.f.Property || "the property")}</b>`}. Our Rental Administrator will check it, do the credit check and let you know the outcome.`, [], false, `<p>Please don't pay anything until we send you the outcome and our payment details. Phone the office on 014 592 1629 if you have questions.</p>`) });
  return { ok: true };
}
// writes into the vault's master Contacts list (existing columns only); finds the person by cell, then email
async function upsertContact(env, c) {
  const cell = String(c.cell || "").replace(/\D/g, "").replace(/^27/, "0"), email = S(c.email, 200), q = v => String(v).replace(/'/g, "''");
  const lid = await listId(env, "Contacts"), sid = await site(env);
  let hit = null;
  for (const flt of [cell && `fields/Cell eq '${q(cell)}'`, email && `fields/Email eq '${q(email)}'`].filter(Boolean)) {
    hit = ((await g(env, `/sites/${sid}/lists/${lid}/items?$expand=fields&$filter=${encodeURIComponent(flt)}&$top=1`, { headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" } })).value || [])[0];
    if (hit) break;
  }
  const note = `${c.at.slice(0, 10)}: Rental application (online)${c.property ? " for " + S(c.property, 200) : ""}${c.agentName ? ` (agent ${S(c.agentName, 80)})` : ""}; future property-related communication: ${c.comms ? "yes" : "no"}`;
  const MS = "Collection(Edm.String)";
  if (hit) {
    const h = hit.fields || {};
    const f = { "ContactRole@odata.type": MS, ContactRole: [...new Set([...(h.ContactRole || []), "Tenant"])], MarketingOptIn: !!c.comms, ContactNotes: [h.ContactNotes, note].filter(Boolean).join("\n") };
    if (!h.Cell && cell) f.Cell = cell; if (!h.Email && email) f.Email = email;
    await setFields(env, "Contacts", hit.id, f);
    const have = (h.LinkedAgents || []).map(x => String(x.LookupId));
    if (c.agentUid && !have.includes(String(c.agentUid))) await setFields(env, "Contacts", hit.id, { "LinkedAgentsLookupId@odata.type": MS, LinkedAgentsLookupId: [...have, String(c.agentUid)] }).catch(e => console.error("contact agent", e.message));
    return;
  }
  const it = await addItem(env, "Contacts", { Title: `${c.first} ${c.surname}`.trim() || "Contact", "ContactRole@odata.type": MS, ContactRole: ["Tenant"], EntityType: "Individual", Cell: cell, Email: email, LeadSource: "Rental application", MarketingOptIn: !!c.comms, ContactNotes: note });
  if (c.agentUid && it && it.id) await setFields(env, "Contacts", it.id, { "LinkedAgentsLookupId@odata.type": MS, LinkedAgentsLookupId: [String(c.agentUid)] }).catch(e => console.error("contact agent", e.message));
}
function wrap(head, rows, staff, foot) {
  const row = (k, v) => `<tr><td style="padding:4px 14px 4px 0;color:#727273">${esc(k)}</td><td style="padding:4px 0">${esc(v || "")}</td></tr>`;
  return `<div style="font-family:Arial,sans-serif;font-size:14px;color:#252526"><p>${head}</p>${rows.length ? `<table style="border-collapse:collapse;font-size:14px">${rows.map(r => row(...r)).join("")}</table>` : ""}${foot || ""}` +
    (staff ? `<p style="margin-top:18px"><a href="https://app.rpmsgroup.co.za/" style="background:#BEAF87;color:#252526;padding:10px 16px;text-decoration:none;font-weight:bold">Open the office app</a></p><p style="color:#727273;font-size:12px">Sent by the CENTURY 21 Rustenburg office app.</p></div>`
      : `<p style="margin-top:18px">Kind regards<br><b>Rental Administrator</b><br>CENTURY 21 Rustenburg<br>261 Beyers Naude Drive, Rustenburg · 014 592 1629</p></div>`);
}

/* DEAL-RULES:START */
const DR = (() => {
  // party: orig (bond originator or bank), bondatt, transfer (transferring attorney), cancel (cancellation attorneys), buyer, seller, agent, office
  const M = [
    { k: "1", t: "OTP sent", w: 5, feed: "att", party: "transfer", from: "deal", wd: 1,
      steps: [["sent", "Signed OTP to the attorneys and the originator"], ["fica", "Welcome letters and FICA lists to buyer and seller"], ["rcpt", "Attorneys and originator confirmed receipt"]],
      ask: { en: "confirm that you have received the signed offer to purchase and the instruction", af: "bevestig dat julle die getekende koopkontrak en die opdrag ontvang het" } },
    { k: "2", t: "Bond approval", w: 15, bond: 1, feed: "bond", party: "orig", from: "1", wd: 10, checks: [2, 5, 8],
      steps: [["docs", "Originator has all the buyer's documents"], ["sub", "Application submitted to the banks"], ["val", "Valuation done"], ["aip", "Approval in principle"], ["grant", "Grant received"], ["acc", "Buyer accepted the grant"], ["tot", "Grant sent to the transferring attorney"]],
      ask: { en: "give us an update on the bond application: are all the buyer's documents in, has it been submitted (to which banks), and has the valuation been done", af: "ons 'n opdatering gee oor die verbandaansoek: is al die koper se dokumente ontvang, is dit by die banke ingedien (watter banke), en is die waardasie al gedoen" } },
    { k: "2b", t: "Bond attorneys instructed", w: 5, bond: 1, feed: "bond", party: "orig", from: "2", wd: 3,
      steps: [["named", "Bond attorneys named"], ["conf", "Bond attorneys confirmed receipt"], ["greq", "Guarantee requirements sent to them"]],
      ask: { en: "confirm which bond attorneys the bank has instructed", af: "bevestig watter verbandprokureurs die bank aangestel het" } },
    { k: "3", t: "Deposit or purchase price paid", w: 5, cashW: 43, feed: "att", party: "transfer", from: "1", wd: 10, due: "payDue",
      steps: [["paid", "Paid"], ["clr", "Cleared in the attorney's trust account"]],
      ask: { en: "confirm whether the deposit has been received in your trust account", af: "bevestig of die deposito in julle trustrekening ontvang is" } },
    { k: "4", t: "Guarantees", w: 15, bond: 1, feed: "bond", party: "bondatt", from: "2b", wd: 13,
      steps: [["notice", "Seller's bank given notice of the sale"], ["canc", "Cancellation attorneys appointed"], ["cfig", "Cancellation figures received"], ["bsign", "Buyer signed the bond documents"], ["greq", "Guarantees requested"], ["giss", "Guarantees issued"]],
      ask: { en: "confirm whether the buyer has signed the bond documents and when you expect the guarantees to be issued", af: "bevestig of die koper die verbanddokumente geteken het en wanneer julle verwag dat die waarborge uitgereik sal word" } },
    { k: "5", t: "Municipal and levy figures requested", w: 3, feed: "att", party: "transfer", from: "1", wd: 5,
      steps: [["rates", "Rates clearance figures requested"], ["levy", "Levy figures requested (sectional title or estate)"]],
      ask: { en: "confirm whether the rates clearance figures (and levy figures) have been applied for", af: "bevestig of die uitklaringsyfers (en heffingsyfers) al aangevra is" } },
    { k: "6", t: "Transfer and bond documents signed", w: 7, feed: "att", party: "transfer", from: "1", wd: 10, checks: [2],
      steps: [["appt", "Signing appointments booked"], ["ssign", "Seller signed"], ["bsign", "Buyer signed"]],
      ask: { en: "confirm whether the signing appointments have been booked and whether the buyer and seller have signed the transfer documents", af: "bevestig of die afsprake vir ondertekening gemaak is en of die koper en verkoper die oordragdokumente al geteken het" } },
    { k: "7", t: "Transfer costs paid", w: 5, feed: "att", party: "transfer", from: "6", wd: 5, client: "buyer",
      steps: [["stmt", "Statement of account sent to the buyer"], ["paid", "Transfer costs paid"]],
      ask: { en: "confirm whether the buyer has paid the transfer costs", af: "bevestig of die koper die oordragkoste betaal het" } },
    { k: "8", t: "Bond costs paid", w: 3, bond: 1, feed: "bond", party: "bondatt", from: "4", wd: 5, client: "buyer",
      steps: [["stmt", "Bond attorney's statement sent to the buyer"], ["paid", "Bond costs paid"]],
      ask: { en: "confirm whether the buyer has paid the bond registration costs", af: "bevestig of die koper die verbandregistrasiekoste betaal het" } },
    { k: "9", t: "Municipal and levy certificates received", w: 8, feed: "att", party: "transfer", from: "5", wd: 20, client: "seller",
      steps: [["figs", "Figures received"], ["fpaid", "Seller paid the figures"], ["rcc", "Rates clearance certificate received"], ["lcc", "Levy clearance certificate received"]],
      ask: { en: "give us an update on the rates clearance (and levy) figures: have they been received and paid, and when do you expect the certificate", af: "ons 'n opdatering gee oor die uitklaringsyfers (en heffingsyfers): is dit ontvang en betaal, en wanneer verwag julle die sertifikaat" } },
    { k: "10", t: "Transfer duty receipt received", w: 4, feed: "att", party: "transfer", from: "7", wd: 5,
      steps: [["decl", "Declared to SARS"], ["rcpt", "Transfer duty receipt received"]],
      ask: { en: "confirm whether the transfer duty receipt has been received from SARS", af: "bevestig of die hereregtekwitansie van SARS ontvang is" } },
    { k: "11", t: "Compliance certificates", w: 5, feed: "att", party: "agent", from: "1", wd: 15, client: "seller",
      steps: [["who", "Who arranges it agreed"], ["book", "Inspection booked"], ["coc", "Electrical COC issued"], ["other", "Other certificates (fence, gas, solar) where needed"]],
      ask: { en: "confirm whether the electrical compliance certificate has been booked or issued", af: "bevestig of die elektriese sertifikaat van nakoming al bespreek of uitgereik is" } },
    { k: "12", t: "Lodge", w: 10, feed: "att", party: "transfer", from: "ready", wd: 2,
      steps: [["proceed", "Bank's proceed to lodge"], ["lodged", "Lodged at the Deeds Office"]],
      ask: { en: "confirm when the matter will be lodged at the Deeds Office", af: "bevestig wanneer die saak by die Aktekantoor ingedien sal word" } },
    { k: "13", t: "Prep", w: 5, feed: "att", party: "transfer", from: "12", wd: 4, deeds: 1,
      steps: [["prep", "On prep"]],
      ask: { en: "confirm what level the matter is on in the Deeds Office, and whether there have been any notes or rejections so far", af: "bevestig op watter vlak die saak in die Aktekantoor is, en of daar al enige notas of afkeurings was" } },
    { k: "14", t: "Register", w: 5, feed: "att", party: "transfer", from: "12", wd: 5, deeds: 1,
      steps: [["reg", "Registered"], ["keys", "Keys handed over"], ["inv", "Commission invoice"]],
      ask: { en: "confirm whether the matter has been registered, or what is still outstanding", af: "bevestig of die saak geregistreer is, of wat nog uitstaande is" } }
  ];
  const DEEDS = {
    2: { en: "confirm that the matter was lodged in full, with the bond and the cancellation linked, and whether there have been any issues so far", af: "bevestig dat die saak volledig ingedien is, met die verband en kansellasie gekoppel, en of daar al enige probleme was" },
    5: { en: "confirm what level the matter is on in the Deeds Office, whether there have been any notes or rejections from the examiners, and the expected registration date", af: "bevestig op watter vlak die saak in die Aktekantoor is, of daar enige notas of afkeurings van die eksaminators was, en die verwagte registrasiedatum" },
    8: { en: "let us know why the matter has not registered yet and what is still outstanding", af: "laat weet hoekom die saak nog nie geregistreer het nie en wat nog uitstaande is" } };
  const BY = Object.fromEntries(M.map(m => [m.k, m]));
  const PARTY = { orig: "Bond originator", bondatt: "Bond attorneys", transfer: "Transferring attorneys", cancel: "Cancellation attorneys", buyer: "Buyer", seller: "Seller", agent: "Agent", bank: "Bank", office: "Office" };
  const isCash = d => /^cash$/i.test(d.fin || "");
  const applies = (m, d) => !(m.bond && isCash(d));
  // working days (Monday to Friday; South African public holidays left out)
  const HOL = new Set(["2026-01-01", "2026-03-21", "2026-04-03", "2026-04-06", "2026-04-27", "2026-05-01", "2026-06-16", "2026-08-10", "2026-09-24", "2026-12-16", "2026-12-25", "2026-12-26",
    "2027-01-01", "2027-03-22", "2027-03-26", "2027-03-29", "2027-04-27", "2027-05-01", "2027-06-16", "2027-08-09", "2027-09-24", "2027-12-16", "2027-12-25", "2027-12-27"]);
  const ymd = t => new Date(t).toISOString().slice(0, 10);
  const work = t => { const x = new Date(t), w = x.getUTCDay(); return w && w !== 6 && !HOL.has(ymd(x)); };
  const addWd = (t, n) => { const x = new Date(ymd(t) + "T12:00:00Z"); let i = 0; while (i < n) { x.setUTCDate(x.getUTCDate() + 1); if (work(x)) i++; } return ymd(x); };
  const wdBetween = (a, b) => { let x = new Date(ymd(a) + "T12:00:00Z"), e = new Date(ymd(b) + "T12:00:00Z"), n = 0, s = x <= e ? 1 : -1; while (ymd(x) !== ymd(e)) { x.setUTCDate(x.getUTCDate() + s); if (work(x)) n += s; } return n; };
  // working hours (Mon-Fri 08:00-17:00 SAST) between two moments: the 48-hour rule counts these
  const workHours = (a, b) => { let t = new Date(a).getTime(), e = new Date(b).getTime(), h = 0; while (t < e) { const s = new Date(t + 2 * 3600e3), hr = s.getUTCHours(); if (work(s) && hr >= 8 && hr < 17) h += Math.min(1, (e - t) / 3600e3); t += 3600e3; } return h; };

  // a later milestone means the earlier ones are done: lodged means everything before lodging is in;
  // guarantees mean the bond was approved and the bond attorneys instructed; registered means lodged and prepped
  const ORDER = M.map(m => m.k), pos = k => ORDER.indexOf(k);
  function implied(done, ms) {
    const o = { ...done }, set = (k, at) => { if (!o[k] && ms.some(m => m.k === k)) o[k] = at; };
    if (o["14"]) { set("13", o["14"]); set("12", o["14"]); }
    if (o["12"]) for (const m of ms) if (pos(m.k) < pos("12")) set(m.k, o["12"]);
    if (o["4"]) { set("2b", o["4"]); set("2", o["4"]); }
    if (o["2b"]) set("2", o["2b"]);
    return o;
  }
  // d: { date (OTP date), fin, done: {"1": "2026-11-02", ...}, sub: {"2.val": date, ...}, conds: { payDue, bondDue }, asks: [...], cancelled, reg }
  function plan(d, today) {
    today = ymd(today || Date.now());
    const ms = M.filter(m => applies(m, d)), done = implied(d.done || {}, ms);
    const at = k => k === "deal" ? d.date : k === "ready" ? (ms.filter(m => +m.k >= 3 && +m.k <= 11).every(m => done[m.k]) ? ms.filter(m => +m.k >= 3 && +m.k <= 11).map(m => done[m.k]).sort().pop() : null) : done[k] || null;
    const W = ms.reduce((s, m) => s + (isCash(d) && m.cashW ? m.cashW : m.w), 0);
    const progress = Math.round(ms.reduce((s, m) => s + (done[m.k] ? (isCash(d) && m.cashW ? m.cashW : m.w) : 0), 0) / W * 100);
    const open = [];
    for (const m of ms) {
      if (done[m.k]) continue;
      if (m.k === "13" && done["14"]) continue;
      const start = at(m.from); if (!start) continue;
      let due = m.due && (d.conds || {})[m.due] ? (d.conds || {})[m.due] : addWd(start, m.wd);
      const late = due < today ? wdBetween(due, today) : 0;
      open.push({ k: m.k, t: m.t, party: m.party, start, due, late, feed: m.feed });
    }
    const lodged = done["12"], registered = !!done["14"];
    const pending = !registered && (isCash(d) ? !done["3"] : !done["2"]);
    const stage = d.cancelled ? "Cancelled" : registered ? "Registered" : lodged ? "In the Deeds Office" : pending ? "Pending" : "In transfer";
    open.sort((a, b) => a.due.localeCompare(b.due));
    const next = open[0] || null;
    return { done, progress, open, next, stage, pending, lodgedDays: lodged && !registered ? wdBetween(lodged, today) : null };
  }
  // what to ask today: a first follow-up when a step passes its due date (or a checkpoint inside it),
  // then every 3 working days; after 2 unanswered asks on a step it goes to the call list instead
  function chase(d, today) {
    today = ymd(today || Date.now());
    const p = plan(d, today), out = [], asks = d.asks || [];
    if (d.cancelled || p.stage === "Registered") return { p, out };
    for (const o of p.open) {
      const m = BY[o.k], mine = asks.filter(a => a.k === o.k), last = mine[mine.length - 1];
      const unanswered = mine.filter(a => !a.reply && !a.draft).length;
      let why = null;
      if (o.k === "13") continue; // the Deeds Office follow-ups hang on "Register"
      let ask = null, call = false;
      if (m.deeds) { // days 2 and 5 after lodging; day 8 only if not registered yet, and then also a phone call
        const dd = wdBetween(p.done["12"], today), hit = [2, 5, 8].filter(c => dd >= c).pop();
        if (hit && !mine.some(a => wdBetween(p.done["12"], a.at) >= hit)) { why = `day ${hit} after lodging`; ask = DEEDS[hit]; call = hit === 8; }
      } else if (o.late > 0) why = `${o.late} working day${o.late > 1 ? "s" : ""} late`;
      else if (m.checks) { const dd = wdBetween(o.start, today), hit = m.checks.filter(c => dd >= c).pop(); if (hit && !mine.some(a => wdBetween(o.start, a.at) >= hit)) why = `day ${hit} check`; }
      if (!why) continue;
      if (last && wdBetween(last.at, today) < (m.deeds ? 2 : 3)) continue; // the last question (hers or a draft) is still fresh
      out.push({ k: o.k, t: o.t, party: o.party, why, ask: ask || m.ask, call: call || unanswered >= 2, n: mine.length + 1 });
    }
    return { p, out };
  }
  return { M, BY, PARTY, implied, isCash, applies, addWd, wdBetween, workHours, ymd, plan, chase };
})();
/* DEAL-RULES:END */

/* ---------- deals register: agents' "My deals", the email scan, follow-up drafts and the daily call list ----------
   Settings: DEALS_KEY (secret) – the key Zapier sends with the scan and daily calls
             SALES_EMAIL = rouxne.leroux@century21.co.za (whose mailbox is scanned)
             ALEX_EMAIL  = alex.conradie@century21.co.za (copied on every follow-up and agent email; gets the call list)
             AI binding (optional, Cloudflare Workers AI) – writes the one-liners; without it simple rules do. */
const DEAL_STATE = "Property Register/5 Owners (restricted)/deals-mail.json";
const ORIG_D = "ooba mortgagemax sahomeloans approveyousa betterbond bondssimplified bondgallery multinet".split(" ");
const BANK_D = "standardbank fnb capitecbank absa nedbank investec".split(" ");
const FREE_D = "gmail yahoo icloud outlook hotmail mweb webmail telkomsa vodamail live ymail me".split(" ");
const AGENCY_D = "harcourts pamgolding remax seeff rawson chaseveritt jawitz leapfrog engelvoelkers sothebysrealty realnet tylerandco".split(" ");
const SKIP_D = /(property24|privateproperty|entegral|moon|prop-data|lightstone|mailchimp|newsletter|noreply\.ooba|microsoft|linkedin|facebook|google|zapier|sharepoint|docusign\.net|xero|sage)/;
function dParty(addr) {
  const dom = String(addr || "").toLowerCase().split("@")[1] || "", b = dom.split(".")[0];
  if (!dom || /century21\.co\.za$|rpmsgroup\.co\.za$/.test(dom)) return "office";
  if (dom === "lexistracker.co.za") return "transfer";
  if (SKIP_D.test(dom) || AGENCY_D.includes(b)) return null;
  if (ORIG_D.includes(b)) return "orig";
  if (BANK_D.includes(b)) return "bank";
  if (FREE_D.includes(b)) return "client";
  return "att";
}
const dX = it => { try { return JSON.parse(it.f.DealData || "{}"); } catch (e) { return {}; } };
async function dealItems(env) {
  const out = []; let u = `/sites/${await site(env)}/lists/${await listId(env, "Deals")}/items?$expand=fields&$top=999`;
  while (u) { const j = await g(env, u); for (const it of j.value) out.push({ id: +it.id, f: it.fields }); u = j["@odata.nextLink"] || null; }
  return out;
}
async function stateGet(env) { try { return await regJson(env, DEAL_STATE); } catch (e) { return { seen: [], unmatched: [] }; } }
async function statePut(env, st) {
  st.seen = (st.seen || []).slice(-4000); st.unmatched = (st.unmatched || []).slice(-150);
  await fetch(`https://graph.microsoft.com/v1.0/drives/${await salesDrive(env)}/root:/${DEAL_STATE.split("/").map(encodeURIComponent).join("/")}:/content`, { method: "PUT", headers: { Authorization: "Bearer " + await token(env), "Content-Type": "application/json" }, body: JSON.stringify(st) });
}
const keyOk = (env, req) => { const k = req.headers.get("X-Key") || ""; if (!env.DEALS_KEY || k.length < 20 || !eq(k, env.DEALS_KEY)) throw bad("Not allowed.", 403); };

// ---- "My deals": an agent's own deals, by their sign-in; only the one-liners, never the emails themselves
async function dealsMine(env, req) {
  const tok = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, ""); if (tok.length < 100) throw bad("Please sign in to the app again.", 401);
  const meR = await fetch(`https://${env.SITE_HOST}${env.SITE_PATH}/_api/web/currentuser?$select=Title,Email`, { headers: { Authorization: "Bearer " + tok, Accept: "application/json;odata=nometadata" } });
  if (!meR.ok) throw bad("Please sign in to the app again.", 401);
  const email = String((await meR.json()).Email || "").toLowerCase(); if (!email) throw bad("Your account has no email address.", 403);
  const today = DR.ymd(Date.now()), rows = [];
  for (const it of await dealItems(env)) {
    const f = it.f, ag = String(f.AgentEmail || "").toLowerCase().split(/[;,\s]+/).filter(Boolean); if (!ag.includes(email)) continue;
    const x = dX(it), p = DR.plan(dealIn(f, x), today);
    if (p.stage === "Registered" && f.RegDate && DR.wdBetween(f.RegDate, today) > 30) continue;
    rows.push({ id: it.id, title: f.Title, buyer: f.Buyer || "", seller: f.Seller || "", fin: f.Finance || "", stage: x.cancelled ? "Cancelled" : p.stage, progress: p.progress,
      next: p.next ? { t: p.next.t, due: p.next.due, late: p.next.late } : null, done: x.done || {}, open: p.open.map(o => o.k),
      bond: (x.feed || []).filter(l => l.c === "bond").slice(-1)[0] || null, att: (x.feed || []).filter(l => l.c === "att").slice(-1)[0] || null,
      feed: (x.feed || []).filter(l => l.c === "bond" || l.c === "att" || l.c === "note").slice(-60).map(l => ({ at: l.at, c: l.c, t: l.t })) });
  }
  rows.sort((a, b) => (a.stage === "Registered") - (b.stage === "Registered") || String(a.title).localeCompare(String(b.title)));
  return { email, deals: rows };
}
const dealIn = (f, x) => ({ date: String(f.DealDate || "").slice(0, 10) || DR.ymd(Date.now()), fin: f.Finance, done: x.done || {}, conds: x.conds || {}, asks: x.asks || [], cancelled: !!x.cancelled });

// ---- the scan: Zapier posts the newest messages from Rouxne's Inbox and Sent Items (Graph JSON as it comes)
function mailList(b) {
  const pick = v => { if (!v) return []; if (typeof v === "string") { try { v = JSON.parse(v); } catch (e) { return []; } } if (Array.isArray(v)) return v.flatMap(pick); if (v.value) return v.value; if (v.body && (v.body.value || typeof v.body === "string")) return pick(v.body); if (v.id && v.subject !== undefined) return [v]; return []; };
  return [...pick(b.inbox).map(m => ({ ...m, _inbox: true })), ...pick(b.sent).map(m => ({ ...m, _sent: true })), ...pick(b.messages)].sort((a, b) => String(a.sentDateTime || a.receivedDateTime).localeCompare(String(b.sentDateTime || b.receivedDateTime)));
}
const adr = r => String(((r || {}).emailAddress || {}).address || "").toLowerCase();
const nameOf = r => String(((r || {}).emailAddress || {}).name || "").trim();
const strip = s => String(s || "").replace(/\r/g, "").replace(/<[^>]+>/g, " ").replace(/&nbsp;/g, " ");
// the newest part of an email (above the quoted thread), without the greeting
function topText(body) {
  let t = strip(body); const cut = t.search(/\n\s*(From:|Van:|-----Original Message|On .{5,80} wrote:|Sent from my|________________)/i); if (cut > 0) t = t.slice(0, cut);
  return t.replace(/\n{3,}/g, "\n\n").trim().slice(0, 2500);
}
const redact = s => String(s || "").replace(/\b\d{6,}\b/g, "…").replace(/\b(acc(ount)?|rekening)\s*(no|number|nr)?\.?:?\s*[\d\s-]{6,}/gi, "account …");
const AF = /\b(goeie (dag|more|middag)|baie dankie|asseblief|ek vertrou|groete|vriendelike groete|dankie)\b/i;
// what a confirming email ticks: [milestone, regex]; only from the attorneys, originators and banks, never from a question
const TICK = [
  ["2", /\b(bond (was |has been )?(granted|approved)|final grant|grant (has been )?(received|issued)|approved by (absa|fnb|nedbank|standard bank|capitec|sa home ?loans|investec)|verband (is )?goedgekeur|finale toekenning)/i],
  ["2b", /(bond (registration )?attorneys?( are| is| have been| has been)? (appointed|instructed|allocated)|has been (allocated|instructed) to .{0,40}(inc|attorneys|prokureurs)|verbandprokureurs (is )?aangestel)/i],
  ["3", /(deposit (has been |was )?(received|paid)|purchase price (has been |was )?(received|paid)|deposito (is )?(ontvang|betaal)|koopsom (is )?(ontvang|betaal))/i],
  ["4", /(guarantees? (have been |has been |were )?(received|issued)|received (the )?guarantees|waarborge? (is )?(ontvang|uitgereik))/i],
  ["5", /((rates|clearance|levy) figures (have been |were )?(requested|applied for)|applied for (the )?(rates )?clearance figures|uitklaringsyfers (is )?aangevra)/i],
  ["6", /((transfer|oordrag) ?(documents|dokumente) (have been |were |is )?(signed|geteken)|(buyer|purchaser|seller|both parties|parties) (has |have )?signed)/i],
  ["7", /(transfer costs (have been |has been )?(paid|received)|oordragkoste (is )?(betaal|ontvang))/i],
  ["8", /(bond (registration )?costs (have been |has been )?(paid|received)|verbandkoste (is )?(betaal|ontvang))/i],
  ["9", /((rates )?clearance certificate (has been |was )?(received|issued)|uitklaringsertifikaat (is )?ontvang)/i],
  ["10", /(transfer duty receipt (has been |was )?(received|issued)|hereregte ?kwitansie (is )?ontvang|exemption certificate received)/i],
  ["11", /(electrical (compliance )?certificate|\bcoc\b|elektriese sertifikaat).{0,40}(received|issued|attached|ontvang|uitgereik)/i],
  ["12", /((was|been|duly|successfully)\s+lodged|lodged (at|in|on|today)|ingedien op|\bis ingedien\b)/i],
  ["13", /\b(on prep|op prep|is on preparation)\b/i],
  ["14", /((successfully|was|been|duly)\s+registered|registered (at|in|on|today)|\bis geregistreer\b)/i]];
const FUTURE = /\b(once|will|would|shall|expect(ed)?|undertake|revert|until|before|as soon as|sodra|wanneer|sal|verwag|onderneem|hopefully|should be|to be (lodged|registered))\b/i;
// news that a person should confirm before the register changes: a bond declined, a sale cancelled
const DECL = /((bond|loan|home ?loan|application|aansoek|verband)\b.{0,60}\b(declined|not approved|unsuccessful|afgekeur|nie goedgekeur)|\b(declined|afgekeur)\b.{0,40}\b(bond|loan|application|aansoek|verband))/i;
const CANC = /(cancellation notice|breach notice|notice of breach|kansellasie ?kennisgewing|\b(sale|deal|transaction|agreement|ooreenkoms|koopkontrak|transfer|oordrag)\s+(has been |is |was |have been )?(cancelled|collapsed|terminated|gekanselleer)|\bcollapsed?\b)/i;
function confirmsFor(m, x, party, out) {
  const T = m.subj + "\n" + m.text.slice(0, 1500), add = (kind, k) => { x.confirm = x.confirm || [];
    if (x.confirm.some(c => c.kind === kind && c.k === k && !c.done)) return; x.confirm.push({ id: m.id, at: m.at, kind, k: k || "", subj: m.subj.slice(0, 160), from: out ? "Rouxne" : party }); };
  if (!out && DECL.test(T)) add("declined");
  if (CANC.test(T.replace(/\b(bond )?cancell?ation (attorneys?|figures?|prokureurs?)\b/gi, ""))) add("cancel");
  if (!out && party === "client") for (const k of ticks(m.text)) if (["2", "3", "12", "13", "14"].includes(k)) add("step", k);
}
function ticks(text) {
  const out = new Set();
  for (const s of text.split(/(?<=[.!?])\s+|\n+/)) { if (/\?\s*$/.test(s) || /\b(kindly confirm|please confirm|can you confirm|could you|bevestig asseblief|kan jy)\b/i.test(s)) continue;
    // only what has happened counts: "we will revert once registered", "lodgement is expected Monday" are not news yet
    if (FUTURE.test(s)) continue;
    for (const [k, rx] of TICK) if (rx.test(s) && !(k === "12" && /\b(aansoek|application)\b/i.test(s))) out.add(k); }
  return [...out];
}
const ASKRX = /(\?|kindly (advise|confirm|provide|send|update|give)|could you|can you|please (advise|confirm|send|update|provide)|any (update|feedback|news)|terugvoer|opdatering|kan jy|sal jy|laat weet|bevestig asseblief)/i;
// a real "our bank details have changed" message, not the standard warning in attorneys' signatures
// ("we will never change our banking details by email, confirm by telephone")
const BANKCHG = /(change|changed|new|updated|nuwe|verander)\s.{0,20}(bank(ing)? details|account details|bankbesonderhede|rekeningbesonderhede)/i;
const BANKWARN = /\b(never|not|won't|will not|do not|don't|nie|nooit|confirm|verif|telephon|telefon|phone|fraud|scam|cyber|beware|warning|disclaim|vigilant|liable|waarsku|bedrog)/i;
const BANKWARN_LINE = /(bank(ing)? details|bankbesonderhede|rekeningbesonderhede).{0,60}(never|not|confirm|verif|telephon|phone|fraud)|(never|not|confirm|verif).{0,60}(bank(ing)? details|bankbesonderhede)/i;
const bankChange = text => String(text || "").split(/(?<=[.!?])\s+|\n+/).some(z => BANKCHG.test(z) && !BANKWARN.test(z));
const PHONE = /(?:\+27|\b0)\s?\(?\d{2}\)?[\s-]?\d{3}[\s-]?\d{4}\b/;
async function oneLiner(env, text, subj, party, tk) {
  const fallback = () => { const T = { "2": "Bond granted", "2b": "Bond attorneys instructed", "3": "Deposit received", "4": "Guarantees received", "5": "Clearance figures applied for", "6": "Transfer documents signed", "7": "Transfer costs paid", "8": "Bond costs paid", "9": "Rates clearance certificate received", "10": "Transfer duty receipt received", "11": "Compliance certificate received", "12": "Lodged at the Deeds Office", "13": "On prep in the Deeds Office", "14": "Registered" };
    if (tk.length) return tk.map(k => T[k]).join("; ");
    const s = text.replace(/^(\s*(good (day|morning|afternoon|evening)|goeie (dag|more|middag)|hi|hello|dear|beste)[^\n]*\n)/i, "").replace(/^\s*(i (trust|hope) [^.\n]*[.\n]|ek (vertrou|hoop) [^.\n]*[.\n])/i, "").replace(/\s+/g, " ").trim();
    return (s.split(/(?<=[.!?])\s/)[0] || subj || "").slice(0, 140); };
  if (!env.AI) return redact(fallback());
  try {
    const r = await env.AI.run("@cf/meta/llama-3.3-70b-instruct-fp8-fast", { max_tokens: 80, messages: [
      { role: "system", content: "You summarise one email about a South African property transfer or bond for the estate agent. Ignore signatures, disclaimers and the standard warnings about banking details or fraud: they are never feedback. Reply with ONE line in plain English, at most 18 words, saying what happened or what is outstanding (e.g. 'Nedbank grant received; bond attorneys Grobler Levin & Soonius' or 'Waiting for the seller to pay the rates clearance figures'). No greeting, no names of the writer, no amounts of money other than a grant amount, never bank account or ID numbers. If the email says nothing about progress, reply exactly: NONE" },
      { role: "user", content: `From: ${party}\nSubject: ${subj}\n\n${text.slice(0, 2000)}` }] });
    const t = String(r.response || "").trim().split("\n")[0].replace(/^["']|["']$/g, "");
    if (!t || /^NONE\b/i.test(t)) return tk.length ? redact(fallback()) : null;
    return redact(t.slice(0, 160));
  } catch (e) { console.error("ai", e.message); return redact(fallback()); }
}
// which deal: the thread it belongs to, else the erf/unit number and street or estate name in the subject
const STOPW = new Set("STREET STR AVENUE AVE ROAD DRIVE EXT EXTENSION FARM UNIT ESTATE PARK THE AND PTN PORTION ERF VILLAGE NATURE RIDGE SECTION OFFER PURCHASE TRANSFER MATTER BOND FROM WITH".split(" "));
function dealKeys(f, x) {
  const A = String(f.Title || "").toUpperCase(), nums = A.match(/\b\d{1,6}[A-Z]?\b/g) || [], words = (A.match(/[A-Z]{4,}/g) || []).filter(w => !STOPW.has(w));
  return { nums: [...new Set([...nums, ...(x.erf ? [String(x.erf)] : [])])], words: words.slice(0, 2) };
}
function matchDeal(m, deals) {
  const c = deals.find(d => (d.x.conv || []).includes(m.conv)); if (c) return c;
  const S = (m.subj + " " + m.text.slice(0, 300)).toUpperCase(); let best = null, bs = 0;
  // the same property is often sold again (or the same buyer signs a new OTP after the first one fell through):
  // the buyer's or seller's name counts extra, an open deal beats a registered one, and the newest sale wins a tie
  for (const d of deals) { const k = d.k; if (!k.words.length || !k.nums.length) continue;
    const nOk = k.nums.some(n => new RegExp("\\b" + n + "\\b").test(S)), wOk = k.words.filter(w => S.includes(w)).length;
    const names = String((d.f.Buyer || "") + " " + (d.f.Seller || "")).toUpperCase().match(/[A-Z]{4,}/g) || [], pOk = names.some(w => !STOPW.has(w) && new RegExp("\\b" + w + "\\b").test(S));
    const sc = (nOk ? 2 : 0) + wOk + (pOk ? 2 : 0) + (d.f.Stage === "Registered" ? 0 : 1) + (Date.parse(d.f.DealDate || 0) || 0) / 1e14;
    if (nOk && wOk && sc > bs) { best = d; bs = sc; } }
  return best;
}
// Zapier's run without a shared key: Zapier writes the batch of emails into the restricted vault folder with Alex's
// SharePoint connection, then calls this; the service reads the batch from the vault (so only someone who can write
// there can feed it), processes each batch once, and writes the drafts and filing it wants back into the vault.
// The reply carries only counts, never deal data.
const SCAN_IN = "Property Register/5 Owners (restricted)/deals-scan-in.json", SCAN_OUT = "Property Register/5 Owners (restricted)/deals-scan-out.json";
async function vaultPut(env, path, obj) {
  const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${await salesDrive(env)}/root:/${path.split("/").map(encodeURIComponent).join("/")}:/content`, { method: "PUT", headers: { Authorization: "Bearer " + await token(env), "Content-Type": "application/json" }, body: JSON.stringify(obj) });
  if (!r.ok) throw bad("Could not write to the vault (" + r.status + ").", 502);
}
// The reply carries the drafts and filing only when the caller shows the one-time code that Zapier wrote into the
// batch in the vault: only whoever could write there can know it.
async function dealsScanVault(env, req) {
  let b; try { b = await regJson(env, SCAN_IN); } catch (e) { throw bad("No batch in the vault.", 404); }
  let ask = {}; try { ask = await req.json(); } catch (e) {}
  const show = typeof b.nonce === "string" && b.nonce.length >= 20 && typeof ask.nonce === "string" && eq(ask.nonce, b.nonce);
  const st = await stateGet(env), id = String(b.batch || "");
  if (!id || st.lastBatch === id) return { ok: true, batch: id, again: true };
  if (!b.dryRun) { st.lastBatch = id; await statePut(env, st); }
  const r = await dealsScan(env, null, b, !!b.dryRun);
  await vaultPut(env, SCAN_OUT, { batch: id, at: new Date().toISOString(), actions: r.actions, files: r.files, archive: r.archive });
  const counts = { ok: true, batch: id, scanned: r.scanned, new: r.new, matched: r.matched, unmatched: r.unmatched, drafts: r.actions.length, files: r.files.length, archive: r.archive.length };
  return show ? { ...counts, result: JSON.stringify({ batch: id, actions: r.actions, files: r.files, archive: r.archive }) } : counts;
}
async function dealsDailyOnce(env) {
  const st = await stateGet(env), today = DR.ymd(Date.now() + 2 * 3600e3);
  if (st.lastDaily === today) return { ok: true, again: true };
  st.lastDaily = today; await statePut(env, st);
  return dealsDaily(env, null);
}
async function dealsScan(env, req, given, dry) {
  if (req) keyOk(env, req);
  const body = given || await req.json(), msgs = mailList(body), me = String(env.SALES_EMAIL || "").toLowerCase(), now = new Date().toISOString();
  const st = await stateGet(env), seen = new Set(st.seen || []);
  const deals = (await dealItems(env)).map(it => ({ ...it, x: dX(it), ch: false })).filter(d => !d.x.cancelled && !d.x.history); // history from Fusion is never matched or chased
  deals.forEach(d => d.k = dealKeys(d.f, d.x));
  const files = [], archive = [];
  for (const r of msgs) if (r && r._inbox && seen.has(r.id) && !r.isDraft) { // seen before but still in the Inbox: file it now
    const d = matchDeal({ conv: r.conversationId, subj: String(r.subject || ""), text: topText((r.uniqueBody || {}).content || r.bodyPreview || "") }, deals);
    if (d) files.push({ mid: r.id, folder: dealFolder(d.f.Title) }); }
  const fresh = msgs.filter(m => m && m.id && !seen.has(m.id)).sort((a, b) => String(a.sentDateTime || a.receivedDateTime).localeCompare(String(b.sentDateTime || b.receivedDateTime)));
  let nm = 0, nu = 0;
  for (const r of fresh) {
    st.seen.push(r.id);
    const from = adr(r.from), out = !!r._sent || from === me || from.startsWith("/o="), // her own address shows as an Exchange name in Sent Items
      to = [...(r.toRecipients || []), ...(r.ccRecipients || [])].map(adr).filter(Boolean);
    if (r.isDraft) continue;
    const ext = (out ? to : [from]).filter(a => a && a !== me), parties = ext.map(a => [a, dParty(a)]).filter(([, p]) => p && p !== "office");
    const m = { id: r.id, conv: r.conversationId, subj: String(r.subject || ""), at: r.sentDateTime || r.receivedDateTime || now, text: topText((r.uniqueBody || {}).content || (r.body || {}).content || r.bodyPreview || ""), out };
    if (!parties.length) continue; // portals, newsletters, the office only
    const d = matchDeal(m, deals);
    if (!d) { if (/offer to purchase|\botp\b|transfer|oordrag|bond|verband|erf|unit|section|deeds|lodg|guarantee|waarborg|clearance|uitklaring/i.test(m.subj)) { st.unmatched.push({ id: m.id, conv: m.conv, at: m.at, subj: m.subj.slice(0, 200), who: ext.join(", ").slice(0, 200), out }); nu++; } continue; }
    nm++; const x = d.x; d.ch = true;
    if (r._inbox) files.push({ mid: m.id, folder: dealFolder(d.f.Title) }); // Rouxne's Inbox becomes her to-do list: the deal's emails go to Inbox > Deals > <property>
    x.conv = [...new Set([...(x.conv || []), m.conv])].slice(-20);
    const main = parties[0][1] === "client" && parties.find(p => p[1] !== "client") || parties[0], party = main[1];
    // remember who is who on this deal, the last message with each, and phone numbers from signatures
    x.who = x.who || {}; x.last = x.last || {}; x.phone = x.phone || {};
    for (const [a, p] of parties) { x.who[a] = x.who[a] || p; }
    for (const [a] of parties) x.last[a] = { mid: m.id, at: m.at, subj: m.subj.slice(0, 200), lang: AF.test(m.text) ? "af" : "en", name: out ? nameOf((r.toRecipients || []).find(t => adr(t) === a)) : nameOf(r.from) };
    if (!out) { const ph = (strip((r.uniqueBody || r.body || {}).content || "").match(PHONE) || [])[0]; if (ph) x.phone[from] = ph.replace(/\s+/g, " "); }
    confirmsFor(m, x, party, out);
    if (out) {
      // Rouxne's own email: a question starts the 48-hour clock; a draft we made that she has now sent counts as sent
      if (ASKRX.test(m.text)) { const k = guessStep(m.text, x, d.f); x.asks = x.asks || [];
        const dr = x.asks.find(a => a.draft && a.k === k && !a.sent); if (dr) { dr.draft = false; dr.sent = m.at; dr.mid = m.id; dr.to = ext; } else x.asks.push({ k, at: m.at, mid: m.id, to: ext, party }); }
      (x.feed = x.feed || []).push({ at: m.at, c: "mine", t: redact(m.text.replace(/\s+/g, " ").slice(0, 140)), mid: m.id });
    } else {
      for (const a of x.asks || []) if (!a.reply && !a.draft && (a.to || []).some(t => t === from || t.split("@")[1] === from.split("@")[1]) && m.at > a.at) a.reply = m.at;
      const tk = ["att", "orig", "bank"].includes(party) ? ticks(m.text) : [];
      x.done = x.done || {}; for (const k of tk) if (!x.done[k] || (x.imported && x.done[k] > m.at.slice(0, 10))) { /* an earlier date from the email beats the day the sheet was loaded */ x.done[k] = m.at.slice(0, 10); (x.log = x.log || []).push({ at: now, by: "Email scan", what: `${DR.BY[k].t}: done (from ${from})` }); }
      if (tk.includes("2") && !x.done["1"]) x.done["1"] = String(d.f.DealDate || m.at).slice(0, 10);
      const line = await oneLiner(env, m.text, m.subj, party, tk);
      const c = party === "orig" || party === "bank" || x.who[from] === "bondatt" || (x.contacts || {}).bondatt === from ? "bond" : party === "client" ? "client" : "att";
      if (line) (x.feed = x.feed || []).push({ at: m.at, c, t: line, mid: m.id, from });
      if (bankChange(m.text)) { (x.flags = x.flags || []).push({ v: 2, at: m.at, t: `Banking details change in an email from ${from}: phone to check before anyone pays` }); }
    }
    x.feed = (x.feed || []).sort((a, b) => (a.from === "Transfer Progress sheet" ? "0" : String(a.at)).localeCompare(b.from === "Transfer Progress sheet" ? "0" : String(b.at))).slice(-200); // in date order; the sheet's old note first
    x.asks = (x.asks || []).sort((a, b) => String(a.at).localeCompare(String(b.at))).slice(-80);
  }
  // follow-ups and the call list for every open deal
  const actions = [], today = DR.ymd(Date.now()), alex = String(env.ALEX_EMAIL || "").toLowerCase();
  // a catch-up run (older mail, oldest first) updates the deals but drafts nothing: the hourly scan does that
  const work = !body.backfill && DR.ymd(Date.now()) === today && (() => { const s = new Date(Date.now() + 2 * 3600e3); return s.getUTCDay() % 6 && s.getUTCHours() >= 7 && s.getUTCHours() < 17; })();
  for (const d of deals) {
    const x = d.x, f = d.f, ch = DR.chase(dealIn(f, x), today), agents = String(f.AgentEmail || "").toLowerCase().split(/[;,\s]+/).filter(Boolean);
    const calls = [], held = !x.checked; // until an admin confirms the deal's stage in the app (Deals > Check stages): no drafts, no call list
    // the 48-hour rule: a question to the attorneys, originator or bank with no answer after 48 working hours
    for (const a of held ? [] : x.asks || []) if (!a.reply && !a.draft && !(ch.p.done || {})[a.k]) { const h = DR.workHours(a.at, now); if (h >= 18) { // 48 hours counted in working time: 2 working days of 9 hours
      const who = (a.to || []).find(t => ["att", "orig", "bank", "bondatt", "transfer", "cancel"].includes(x.who && x.who[t])) || null, cl = (a.to || []).find(t => (x.who || {})[t] === "client");
      if (who) calls.push({ who, phone: (x.phone || {})[who] || "", what: DR.BY[a.k] ? DR.BY[a.k].t : "", since: a.at, n: (x.asks || []).filter(b => b.k === a.k && !b.reply && !b.draft).length });
      else if (cl && !a.agentAsked && work) { a.agentAsked = now; actions.push(agentMail(f, x, a, cl, agents, alex)); } } }
    const groups = new Map();
    for (const o of held ? [] : ch.out) {
      if (o.call) { const c = contactFor(x, o.party); calls.push({ who: c || DR.PARTY[o.party], phone: c ? (x.phone || {})[c] || "" : "", what: `${o.t} (${o.why})`, since: today, n: o.n - 1 }); continue; }
      const to = o.party === "agent" ? agents[0] : contactFor(x, o.party);
      if (!to) { calls.push({ who: DR.PARTY[o.party], phone: "", what: `${o.t}: no email address on the deal for the ${DR.PARTY[o.party].toLowerCase()}`, since: today, n: 0 }); continue; }
      groups.set(to, [...(groups.get(to) || []), o]);
    }
    for (const [to, os] of groups) {
      if (!work || actions.length >= 25) break;
      actions.push(draftFor(f, x, to, os, agents, alex)); d.ch = true;
      for (const o of os) { (x.asks = x.asks || []).push({ k: o.k, at: now, draft: true, party: o.party, to: [to] }); (x.log = x.log || []).push({ at: now, by: "Email scan", what: `Follow-up drafted for Rouxne to ${to}: ${o.t} (${o.why})` }); }
    }
    const p = ch.p, callTxt = calls.length ? calls.map(c => `${c.who}${c.phone ? " (" + c.phone + ")" : ""}: ${c.what}`).join("\n").slice(0, 2000) : "";
    const fields = { Stage: p.stage, Progress: p.progress, NextStep: p.next ? p.next.t : "", NextDue: p.next ? p.next.due + "T12:00:00Z" : null, CallList: callTxt,
      BondLine: ((x.feed || []).filter(l => l.c === "bond").pop() || {}).t || "", AttLine: ((x.feed || []).filter(l => l.c === "att").pop() || {}).t || "" };
    if (p.stage === "Registered" && f.DealStatus !== "Registered") { fields.DealStatus = "Registered"; fields.RegDate = (x.done["14"] || today) + "T12:00:00Z"; }
    if (p.stage === "Registered" && !x.archived) { archive.push({ folder: dealFolder(f.Title), to: "Registered" }); x.archived = today; d.ch = true; }
    x.calls = calls;
    const changed = d.ch || Object.entries(fields).some(([k, v]) => String(f[k] ?? "").slice(0, 10) !== String(v ?? "").slice(0, 10) && !(k === "Progress" && +f[k] === +v));
    if (changed && !dry) { fields.DealData = JSON.stringify(x); await setFields(env, "Deals", d.id, fields); }
  }
  if (!dry) await statePut(env, st);
  // cancelled deals: their folder goes to Deals > Cancelled
  if (!dry) for (const it of (await dealItems(env))) { const x = dX(it); if (x.cancelled && !x.archived && !x.history) { archive.push({ folder: dealFolder(it.f.Title), to: "Cancelled" }); x.archived = today; await setFields(env, "Deals", it.id, { DealData: JSON.stringify(x) }); } }
  return { scanned: msgs.length, new: fresh.length, matched: nm, unmatched: nu, drafts: actions.length, actions, files, archive };
}
// the Outlook folder name for a deal: the property, without characters Outlook folders don't take
const dealFolder = t => String(t || "Deal").replace(/[\\/:*?"<>|#%]/g, " ").replace(/\s+/g, " ").trim().slice(0, 80);
function guessStep(text, x, f) {
  const T = text.toLowerCase(), done = x.done || {};
  const by = [["14", /regist|prep|level|vlak|deeds office|aktekantoor/], ["12", /lodg|indien/], ["10", /transfer duty|hereregte/], ["11", /coc|compliance|sertifikaat van nakoming/], ["9", /clearance cert|uitklaringsert|levy cert/], ["5", /figures|syfers/], ["7", /transfer costs|oordragkoste/], ["8", /bond costs|verbandkoste/], ["6", /sign|teken/], ["4", /guarantee|waarborg/], ["2b", /bond attorney|verbandprokureur/], ["3", /deposit|deposito|purchase price|koopsom/], ["2", /grant|valuation|waardasie|bond|verband|approval|goedkeuring/]];
  for (const [k, rx] of by) if (rx.test(T) && !done[k]) return k;
  const p = DR.plan(dealIn(f, x), Date.now()); return p.next ? p.next.k : "1";
}
// whom to write to for a step: the address last used with that party on this deal
function contactFor(x, party) {
  const want = { orig: ["orig", "bank"], bondatt: ["bondatt", "att"], transfer: ["transfer", "att"], cancel: ["cancel", "att"], agent: [], buyer: ["client"], seller: ["client"] }[party] || ["att"];
  const set = x.contacts || {}; if (set[party]) return set[party];
  const cand = Object.entries(x.last || {}).filter(([a]) => want.includes((x.who || {})[a])).sort((a, b) => String(b[1].at).localeCompare(String(a[1].at)));
  return cand.length ? cand[0][0] : null;
}
// one deal for the agent's weekly update (Alex 18 Dec: say what has been done, what is outstanding and any delays; every quote of feedback carries its date)
const dMon = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const dShort = v => { const t = String(v || "").slice(0, 10); return t ? `${+t.slice(8, 10)} ${dMon[+t.slice(5, 7) - 1]}` : ""; };
function dealStory(d, today, bar) {
  const p = DR.plan(dealIn(d.f, d.x), today), ms = DR.M.filter(m => DR.applies(m, dealIn(d.f, d.x)));
  const done = ms.filter(m => p.done[m.k]).sort((a, b) => String(p.done[a.k]).localeCompare(String(p.done[b.k]))).map(m => `${m.t} (${dShort(p.done[m.k])})`);
  const open = p.open.map(o => `${o.t} – ${DR.PARTY[o.party] ? DR.PARTY[o.party].toLowerCase() : ""}, due ${dShort(o.due)}`);
  const later = ms.filter(m => !p.done[m.k] && !p.open.some(o => o.k === m.k) && m.k !== "13").map(m => m.t);
  const late = p.open.filter(o => o.late > 0).map(o => `${o.t}: ${o.late} working day${o.late > 1 ? "s" : ""} late, waiting on the ${(DR.PARTY[o.party] || "").toLowerCase()}`);
  const fb = c => (d.x.feed || []).filter(l => l.c === c && l.from !== "Transfer Progress sheet" && !BANKWARN_LINE.test(l.t)).pop();
  const quote = (lab, l) => l ? `<div style="margin:2px 0"><b>${lab}, ${h(dShort(l.at))}:</b> “${h(l.t)}”</div>` : "";
  const row = (lab, v) => `<div style="margin:2px 0"><b>${lab}:</b> ${v}</div>`;
  return `<div style="margin:16px 0;font:14px Arial"><div style="font:bold 15px Arial;text-transform:uppercase;border-bottom:2px solid #beaf87;padding-bottom:2px">${h(d.f.Title)}</div>
    <div style="margin:4px 0">${h(p.stage)} · ${p.progress}%</div>${bar(p.progress)}
    ${row("Done", done.length ? h(done.join(" · ")) : "nothing confirmed yet")}
    ${row("Outstanding now", open.length ? h(open.join(" · ")) : "nothing waiting")}${later.length ? `<div style="margin:2px 0;color:#777"><small>Still to come: ${h(later.join(", "))}</small></div>` : ""}
    ${row("Delays", late.length ? `<span style="color:#b00020">${h(late.join("; "))}</span>` : "none – on track")}
    ${quote("Latest from the attorneys", fb("att"))}${quote("Latest on the bond", fb("bond"))}</div>`;
}
const first = n => String(n || "").trim().split(/[\s,]+/)[0] || "";
function draftFor(f, x, to, os, agents, alex) {
  const L = (x.last || {})[to] || {}, lang = os.some(o => o.party === "agent") ? "en" : L.lang || "en", nm = os.some(o => o.party === "agent") ? first(f.AgentName) : first(L.name) || "";
  const prop = f.Title || "the property", asks = os.map(o => (o.ask || DR.BY[o.k].ask)[lang]);
  const one = asks.length === 1, list = asks.map(a => "- " + a.charAt(0).toUpperCase() + a.slice(1)).join("\n");
  const text = lang === "af"
    ? `Goeie dag${nm ? " " + nm : ""},\n\nEk vertrou dit gaan goed.\n\n${one ? `Rakende ${prop}: kan jy asseblief ${asks[0]}?` : `Kan jy asseblief die volgende vir ${prop} bevestig:\n${list}`}\n\nBaie dankie.\n\nVriendelike groete,\nRouxne`
    : `Good day${nm ? " " + nm : ""},\n\nI trust you are well.\n\n${one ? `Regarding ${prop}, could you please ${asks[0]}?` : `Could you please give us an update on the following for ${prop}:\n${list}`}\n\nThank you.\n\nKind regards,\nRouxne`;
  const cc = [...agents, alex].filter((a, i, l) => a && a !== to && l.indexOf(a) === i).map(a => ({ emailAddress: { address: a } }));
  const meta = { deal: f.Title, step: os.map(o => DR.BY[o.k].t).join("; "), why: os.map(o => o.why).join("; "), to };
  if (L.mid) return { ...meta, method: "POST", path: `/me/messages/${L.mid}/createReply`, body: { message: { toRecipients: [{ emailAddress: { address: to } }], ccRecipients: cc }, comment: text.replace(/\n/g, "<br>") } };
  return { ...meta, method: "POST", path: "/me/messages", body: { subject: L.subj ? (/^re:/i.test(L.subj) ? L.subj : "RE: " + L.subj) : `${prop}: ${os.map(o => DR.BY[o.k].t).join(", ")}`, toRecipients: [{ emailAddress: { address: to } }], ccRecipients: cc, body: { contentType: "Text", content: text } } };
}
function agentMail(f, x, a, client, agents, alex) {
  const to = agents[0]; if (!to) return null;
  const step = DR.BY[a.k] ? DR.BY[a.k].t.toLowerCase() : "the transfer";
  const text = `Hi ${first(f.AgentName) || ""},\n\nI haven't had feedback from your client (${client}) on ${step} for ${f.Title}. I asked on ${new Date(a.at).toLocaleDateString("en-ZA", { day: "numeric", month: "long" })}. Can you also assist, please?\n\nThank you.\n\nKind regards,\nRouxne`;
  return { deal: f.Title, step: "Client not responding", why: "48 hours", to, method: "POST", path: "/me/messages",
    body: { subject: `${f.Title}: no feedback from your client`, toRecipients: [{ emailAddress: { address: to } }], ccRecipients: [...agents.slice(1), alex].filter((e, i, l) => e && e !== to && l.indexOf(e) === i).map(e => ({ emailAddress: { address: e } })), body: { contentType: "Text", content: text } } };
}
// ---- every weekday morning: the call list to Alex (and Rouxne); Fridays the weekly updates; Tuesdays Alex's summary
async function dealsDaily(env, req) {
  if (req) keyOk(env, req);
  const deals = (await dealItems(env)).map(it => ({ ...it, x: dX(it) })), today = DR.ymd(Date.now()), dow = new Date(Date.now() + 2 * 3600e3).getUTCDay();
  const open = deals.filter(d => !d.x.cancelled && !d.x.history && d.f.Stage !== "Registered");
  const calls = open.flatMap(d => (d.x.calls || []).map(c => ({ ...c, deal: d.f.Title, agent: d.f.AgentName || "" }))), flags = open.flatMap(d => (d.x.flags || []).filter(fl => !fl.ok && fl.v === 2 /* older flags came from attorneys' standard banking warnings */).map(fl => ({ deal: d.f.Title, t: fl.t })));
  // one block per property: the property name, then the feedback / calls under it
  const byDeal = {}; for (const c of calls) (byDeal[c.deal] = byDeal[c.deal] || { agent: c.agent, calls: [], flags: [] }).calls.push(c);
  const latest = {}; for (const d of open) { const l = (d.x.feed || []).filter(z => z.c !== "mine" && z.from !== "Transfer Progress sheet" && !BANKWARN_LINE.test(z.t)).pop(); if (l) latest[d.f.Title] = l; }
  for (const fl of flags) (byDeal[fl.deal] = byDeal[fl.deal] || { agent: "", calls: [], flags: [] }).flags.push(fl);
  const block = ([deal, g]) => `<div style="margin:0 0 16px;font:14px Arial"><div style="font:bold 15px Arial;text-transform:uppercase;border-bottom:2px solid #beaf87;padding-bottom:2px">${h(deal)}</div>${g.agent ? `<div style="color:#777;font-size:12px;margin:2px 0 4px">Agent: ${h(g.agent)}</div>` : ""}${latest[deal] ? `<div style="margin:4px 0"><b>Latest feedback</b> (${h(String(latest[deal].at).slice(0, 10))}): ${h(latest[deal].t)}</div>` : ""}${g.flags.map(fl => `<div style="color:#b00020;margin:4px 0"><b>Check by phone first:</b> ${h(fl.t)}</div>`).join("")}${g.calls.map(c => `<div style="margin:4px 0">• <b>${h(c.who)}</b>${c.phone ? ` (<a href="tel:${h(c.phone.replace(/\s/g, ""))}">${h(c.phone)}</a>)` : ""}: ${h(c.what)}${c.n > 1 ? ` <span style="color:#777">– ${c.n} emails without an answer</span>` : ""}</div>`).join("")}</div>`;
  const sent = [];
  if (calls.length || flags.length) {
    const html = `<p>Good morning Alex,</p><p>${calls.length} follow-up${calls.length === 1 ? "" : "s"} that need a phone call: no answer to Rouxne's emails within 48 working hours, or two emails already unanswered.</p>
      ${Object.entries(byDeal).sort((a, b) => a[0].localeCompare(b[0])).map(block).join("")}<p><small>From the deals register in the office app.</small></p>`;
    await addItem(env, "Outbox", { Title: `Deals: ${calls.length} to phone today`, Kind: "Deals call list", To: env.ALEX_EMAIL, Cc: env.SALES_EMAIL, ReplyTo: env.SALES_EMAIL, Body: html }); sent.push("call list");
  }
  if (dow === 1) { // Monday: what happened last week, then every open deal
    const wk = DR.ymd(Date.now() - 7 * 864e5), live = deals.filter(d => !d.x.history), D = d => d.x.done || {};
    const inWk = v => v && String(v).slice(0, 10) >= wk;
    const li = rs => rs.length ? `<ul style="font:14px Arial;margin:4px 0 12px">${rs.map(([d, t]) => `<li><b>${h(d.f.Title)}</b>${d.f.AgentName ? ` <small>(${h(d.f.AgentName)})</small>` : ""}${t ? ` · ${h(t)}` : ""}</li>`).join("")}</ul>` : `<p style="font:13px Arial;color:#777;margin:4px 0 12px">None.</p>`;
    const sec = (t, rs) => `<h3 style="font:bold 15px Arial;margin:14px 0 2px">${t} (${rs.length})</h3>${li(rs)}`;
    const lastNews = d => (d.x.feed || []).filter(l => l.c !== "mine" && l.from !== "Transfer Progress sheet").map(l => String(l.at)).sort().pop() || "";
    const quiet = open.filter(d => (lastNews(d) || "0") < DR.ymd(Date.now() - 10 * 864e5)).map(d => [d, lastNews(d) ? "last news " + lastNews(d).slice(0, 10) : "no news yet"]);
    const conf = live.filter(d => (d.x.confirm || []).some(c => !c.done));
    const html = `<p>Good morning Alex,</p><p>What happened on the deals from ${h(wk)} to ${h(today)}:</p>
      ${sec("New deals", live.filter(d => inWk(d.f.DealDate) && !d.x.cancelled).map(d => [d, d.f.Buyer || ""]))}
      ${sec("Bonds approved", live.filter(d => inWk(D(d)["2"])).map(d => [d, d.f.Bank || ""]))}
      ${sec("Bonds declined", live.filter(d => (d.x.confirm || []).some(c => c.kind === "declined" && inWk(c.at))).map(d => [d, (d.x.confirm.find(c => c.kind === "declined" && inWk(c.at)) || {}).done ? "confirmed" : "Rouxne to confirm"]))}
      ${sec("Lodged", live.filter(d => inWk(D(d)["12"])).map(d => [d, D(d)["12"]]))}
      ${sec("On prep", live.filter(d => inWk(D(d)["13"]) && !D(d)["14"]).map(d => [d, D(d)["13"]]))}
      ${sec("Registered", live.filter(d => inWk(D(d)["14"])).map(d => [d, D(d)["14"]]))}
      ${sec("Cancelled", live.filter(d => d.x.cancelled && inWk(d.x.cancelled.at)).map(d => [d, d.x.cancelled.why || ""]))}
      ${sec("Waiting for Rouxne to confirm in the app", conf.map(d => [d, d.x.confirm.filter(c => !c.done).map(c => c.kind === "declined" ? "bond declined?" : c.kind === "cancel" ? "cancelled?" : (DR.BY[c.k] || {}).t + "?").join(", ")]))}
      ${sec("No news for 10 days or more: phone", quiet)}
      <p style="font:13px Arial">${open.length} deals open: ${open.filter(d => d.f.Stage === "Pending").length} pending, ${open.filter(d => d.f.Stage === "In transfer").length} in transfer, ${open.filter(d => d.f.Stage === "In the Deeds Office").length} in the Deeds Office. The full list is in the office app under Admin, Deals.</p>`;
    await addItem(env, "Outbox", { Title: `Deals this week: ${live.filter(d => inWk(D(d)["14"])).length} registered, ${live.filter(d => inWk(D(d)["12"])).length} lodged, ${live.filter(d => inWk(d.f.DealDate)).length} new`, Kind: "Deals weekly summary", To: env.ALEX_EMAIL, ReplyTo: env.SALES_EMAIL, Body: html }); sent.push("Monday summary");
  }
  if (false) { // (was the Tuesday summary; replaced by the Monday one above)
    const by = s => open.filter(d => d.f.Stage === s);
    const tbl = rs => `<table style="border-collapse:collapse;font:13px Arial">${rs.map(d => `<tr><td style="padding:4px 8px;border-bottom:1px solid #eee"><b>${h(d.f.Title)}</b><br><small>${h(d.f.AgentName || "")}</small></td><td style="padding:4px 8px;border-bottom:1px solid #eee">${+d.f.Progress || 0}%</td><td style="padding:4px 8px;border-bottom:1px solid #eee">${h(d.f.NextStep || "")}${d.f.NextDue ? " · due " + h(String(d.f.NextDue).slice(0, 10)) : ""}</td></tr>`).join("")}</table>`;
    const html = `<p>Good morning Alex,</p><p>${open.length} deals open: ${by("Pending").length} pending, ${by("In transfer").length} in transfer, ${by("In the Deeds Office").length} in the Deeds Office.</p>${["Pending", "In transfer", "In the Deeds Office"].map(s => by(s).length ? `<h3 style="font:bold 15px Arial">${s}</h3>${tbl(by(s))}` : "").join("")}`;
    await addItem(env, "Outbox", { Title: `Deals summary: ${open.length} open`, Kind: "Deals summary", To: env.ALEX_EMAIL, ReplyTo: env.SALES_EMAIL, Body: html }); sent.push("Tuesday summary");
  }
  if (dow === 5) { // Friday: each agent's update (first fortnight: all to Rouxne and Alex to check the wording)
    const live = String(env.DEAL_UPDATES || "") === "live", byAgent = new Map();
    for (const d of open) for (const a of String(d.f.AgentEmail || "").toLowerCase().split(/[;,\s]+/).filter(Boolean)) byAgent.set(a, [...(byAgent.get(a) || []), d]);
    for (const [a, rs] of byAgent) {
      const bar = n => `<div style="background:#eee;border-radius:4px;height:10px;width:220px"><div style="background:#beaf87;height:10px;border-radius:4px;width:${Math.max(3, n)}%"></div></div>`;
      const html = `<p>Hi ${h(first(rs[0].f.AgentName))},</p><p>Where your deals stand this week:</p>${rs.map(d => dealStory(d, today, bar)).join("")}<p>Open "My deals" in the office app for the full history.</p>`;
      await addItem(env, "Outbox", { Title: `${live ? "" : "[Check before it goes live] "}Your deals this week`, Kind: "Deals weekly update", To: live ? a : env.SALES_EMAIL, Cc: live ? [env.SALES_EMAIL, env.ALEX_EMAIL].join(";") : env.ALEX_EMAIL, ReplyTo: env.SALES_EMAIL, Body: (live ? "" : `<p><small>For agent ${h(a)}. Not sent to the agent yet: Alex switches the weekly updates on once the wording is right.</small></p>`) + html });
    }
    sent.push(`${byAgent.size} weekly updates`);
  }
  return { ok: true, calls: calls.length, sent };
}
const h = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
