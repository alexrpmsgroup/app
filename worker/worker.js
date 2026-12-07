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
    const cors = { "Access-Control-Allow-Origin": env.ALLOW_ORIGIN || "*", "Access-Control-Allow-Methods": "GET,POST,OPTIONS", "Access-Control-Allow-Headers": "Content-Type, Authorization", "Access-Control-Max-Age": "86400", "Timing-Allow-Origin": env.ALLOW_ORIGIN || "*", "Vary": "Origin" };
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
