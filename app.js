/* C21 Rustenburg office app – listing intake
   Data lives in the SharePoint vault (Listings, Sellers, Suburbs).
   PREVIEW mode (no clientId in config.js): everything works on screen, nothing is saved. */
(() => {
"use strict";
const C = window.CFG;
const PREVIEW = !C.clientId;
const $ = s => document.querySelector(s);
const esc = v => String(v ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const toast = (m, bad) => { const t = $("#toast"); t.textContent = m; t.className = "toast on" + (bad ? " bad" : ""); clearTimeout(toast.h); toast.h = setTimeout(() => t.className = "toast", 2600); };
const today = new Date();

/* ---------------- auth + SharePoint ---------------- */
let pca, account, me = { name: "Preview user", email: "preview@rpmsgroup.co.za" };
// "View as agent" (admins only): the app shows exactly what that agent would see; emails go to the admin instead
let realMe = null, realAdmin = false, VA = null;
try { VA = JSON.parse(localStorage.getItem("viewAs") || "null"); } catch (e) { VA = null; }
function applyViewAs() {
  if (!VA || !realAdmin) return;
  if (!realMe) realMe = me;
  me = { name: VA.name, email: String(VA.email || "").toLowerCase() }; isAdmin = false; REG.canOwn = false;
  const b = $("#banner"); if (b) { b.innerHTML = `Viewing the app as <b>${esc(me.name)}</b> (test). Anything you save is saved as ${esc(me.name.split(" ")[0])}; emails go to you, not to anyone else. <button type="button" id="vaStop" class="vastop">Stop</button>`; $("#vaStop").onclick = stopViewAs; }
}
// who may change deals (tick milestones, notes, stages, cancel): Alex and the Sales Administrator only (Alex, 14 Dec 2026)
function canEditDeals() {
  if (VA) return false; if (PREVIEW) return true;
  const ok = [...(C.dealEditors || ["alex.conradie@century21.co.za", "alex@rpmsgroup.co.za"]), C.team && C.team.sales].filter(Boolean).map(e => e.toLowerCase());
  return realAdmin && ok.includes(String((realMe || me).email || "").toLowerCase());
}
function startViewAs(a) { localStorage.setItem("viewAs", JSON.stringify({ name: a.name, email: a.email })); localStorage.removeItem("ppra"); location.reload(); }
function stopViewAs() { localStorage.removeItem("viewAs"); localStorage.removeItem("ppra"); location.reload(); }
const SCOPES = [C.spHost + "/AllSites.Write"];
async function initAuth() {
  if (PREVIEW) { $("#banner").textContent = "Preview: the app is not connected to the vault yet. Nothing you enter is saved."; return true; }
  pca = new msal.PublicClientApplication({
    auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: location.origin + location.pathname.replace(/[^/]*$/, "") },
    cache: { cacheLocation: "localStorage" }
  });
  await pca.initialize();
  const r = await pca.handleRedirectPromise().catch(e => { console.error(e); return null; });
  account = (r && r.account) || pca.getAllAccounts()[0];
  if (!account) {
    if (!navigator.onLine) { $("#app").innerHTML = `<div class="card"><h2>No signal</h2><p class="lead">The first sign-in needs internet. Open the app again once you have signal.</p></div>`; return false; }
    await pca.loginRedirect({ scopes: SCOPES }); return false;
  }
  pca.setActiveAccount(account);
  try { const u = await sp("/_api/web/currentuser?$select=Title,Email"); me = { name: u.Title, email: (u.Email || account.username || "").toLowerCase() }; localStorage.setItem("me", JSON.stringify(me)); }
  catch (e) { if (/SIGNIN/.test(e.message) && navigator.onLine) { await pca.acquireTokenRedirect({ scopes: SCOPES, account }); return false; } const c = localStorage.getItem("me"); me = c ? JSON.parse(c) : { name: account.name || account.username, email: (account.username || "").toLowerCase() }; }
  return true;
}
async function token(scopes) {
  try { return (await pca.acquireTokenSilent({ scopes: scopes || SCOPES, account })).accessToken; }
  catch (e) { if (e instanceof msal.InteractionRequiredAuthError) throw new Error("SIGNIN"); throw e; }
}
async function sp(path, opt = {}) {
  const h = { Accept: "application/json;odata=nometadata", Authorization: "Bearer " + await token(opt.scopes), ...(opt.headers || {}) };
  let body = opt.body;
  if (body && !(body instanceof ArrayBuffer) && !(body instanceof Blob)) { if (!h["Content-Type"]) h["Content-Type"] = "application/json;odata=nometadata"; body = JSON.stringify(body); }
  const r = await fetch(C.site + path, { method: opt.method || (body ? "POST" : "GET"), headers: h, body });
  if (!r.ok) { const t = await r.text(); throw new Error(r.status + " " + t.slice(0, 300)); }
  if (r.status === 204) return null;
  const tx = await r.text(); return tx ? JSON.parse(tx) : null;
}
window.__sp = (p, o) => sp(p, o);
const L = n => `/_api/web/lists/getbytitle('${n}')`;
const DB = {
  mem: { Listings: [], Sellers: [], Outbox: [], Tenants: [], Contacts: [], Buyers: [], Offers: [], AgentProfiles: [], CommercialAnalyses: [], CommercialLeases: [], Deals: [], seq: 1 },
  async create(list, f) {
    if (list === "Deals" && !canEditDeals()) throw new Error("Only Alex and the Sales Administrator can change deals.");
    if (list === "Outbox" && VA && realMe) f = { ...f, Title: `[TEST as ${VA.name}] ${f.Title || ""}`, To: realMe.email, Cc: "", ReplyTo: realMe.email,
      Body: `<p style="background:#fff3dc;padding:8px"><small>Test (view as ${esc(VA.name)}). This email would have gone to: ${esc(f.To || "")}${f.Cc ? " · cc " + esc(f.Cc) : ""}</small></p>` + (f.Body || "") };
    if (PREVIEW) { const it = { ID: this.mem.seq++, ...f }; this.mem[list].push(it); return it; }
    return sp(L(list) + "/items", { body: f });
  },
  async update(list, id, f) {
    if (list === "Deals" && !canEditDeals()) throw new Error("Only Alex and the Sales Administrator can change deals.");
    if (PREVIEW) { Object.assign(this.mem[list].find(x => x.ID === id), f); return; }
    await sp(L(list) + `/items(${id})`, { body: f, headers: { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
  },
  async query(list, q) {
    if (PREVIEW) return [];
    // SharePoint hands back at most one page: follow its "next" link so big lists (the deals register) come back whole
    let r = await sp(L(list) + "/items?" + q), out = r.value || [];
    while (r["odata.nextLink"]) { r = await sp(r["odata.nextLink"].replace(C.site, "")); out = out.concat(r.value || []); }
    return out;
  },
  async attach(list, id, file) {
    if (PREVIEW) return;
    const name = file.name.replace(/[^\w.\- ]/g, "_");
    await sp(L(list) + `/items(${id})/AttachmentFiles/add(FileName='${encodeURIComponent(name)}')`, { body: await file.arrayBuffer() });
  },
  async attachUrls(list, id) {
    if (PREVIEW || !id) return [];
    return (await sp(L(list) + `/items(${id})/AttachmentFiles`)).value.map(a => ({ name: a.FileName, url: a.ServerRelativeUrl }));
  },
  async attachments(list, id) {
    if (PREVIEW || !id) return [];
    return (await sp(L(list) + `/items(${id})/AttachmentFiles`)).value.map(a => a.FileName);
  }
};
if (PREVIEW) window.__mem = DB.mem;
let SUBURBS = ["Cashan", "Safari Gardens", "Safari Tuine", "Waterval East", "Protea Park", "Geelhoutpark", "Rustenburg Central", "Kroondal", "Mooinooi", "Derby", "Koster"];
async function loadSuburbs() {
  const c = localStorage.getItem("suburbs"); if (c) SUBURBS = JSON.parse(c);
  if (PREVIEW || !navigator.onLine) return;
  const v = await DB.query("Suburbs", "$select=Title&$top=1000");
  SUBURBS = v.map(x => x.Title).filter(Boolean).sort();
  localStorage.setItem("suburbs", JSON.stringify(SUBURBS));
}

/* ---------------- intake model ---------------- */
const TOWNS = ["Rustenburg", "Derby", "Koster", "Mooinooi", "Swartruggens", "Northam", "Thabazimbi", "Buffelspoort", "Kroondal", "Marikana", "Phokeng", "Boitekong", "Mogwase"];
const PTYPES = ["House", "Townhouse", "Apartment", "Vacant land", "Farm or smallholding", "Commercial", "Industrial"];
const STEPS = [
  { id: "prep", t: "Before the visit" },
  { id: "consent", t: "1 · Seller & consent" },
  { id: "seller", t: "2 · Seller details" },
  { id: "property", t: "3 · Property" },
  { id: "mandate", t: "4 · Mandate & price" },
  { id: "features", t: "5 · Features" },
  { id: "media", t: "6 · Photos & description" },
  { id: "disclosure", t: "7 · Disclosure" },
  { id: "fica", t: "8 · FICA" },
  { id: "sign", t: "9 · Sign mandate" },
  { id: "pack", t: "10 · MOON pack" }
];
let S; // current intake
const RSTEP = { consent: "1 · Landlord & consent", seller: "2 · Landlord details", mandate: "4 · Mandate & rent", pack: "10 · MOON pack" };
const stepT = i => (RENT() && RSTEP[STEPS[i].id]) || STEPS[i].t;
function blank() {
  return {
    step: 0, id: null, lid: null, files: [], attached: [], dirty: false, pending: false,
    L: { StreetNumber: "", StreetName: "", Complex: "", UnitNo: "", Suburb: "", Town: "Rustenburg", ErfNumber: "", PropertyType: "House", SellerName: "", SellerType: "Individual", SigningMode: "Seller with agent" },
    X: { p: { zone: "Residential", own: "Full title", deed: "", scheme: "", legal: "", viewc: "Agent", tenant: "No", tenantName: "", tenantNo: "" },
      m: { mtype: "Sole and exclusive", mdate: new Date().toISOString().slice(0, 10), pmode: "Selling price", price: "", nett: "", comm: "7.5", round5: true, ref: "", levy: "", rates: "", bank: "", atty: "", vat: "No", vatno: "", cpa: "Ordinary sale", saletype: "Standard", distressed: "None", decl: {} },
      f: { c: {}, x: {} }, hdr: "", desc: "", d: {}, dNotes: "", dCert: false, dOther: false, dBy: "", fica: {}, sigs: {},
      r: rentDefaults(),
      jur: { name: "", reg: "", sign: "", others: "" }, est: { dec: "", estno: "", master: "", exec: "", letters: "", type: "Letters of executorship", poa: false, spouse: false } },
    sellers: [seller(1)]
  };
}
function rentDefaults() { const d = new Date(); return { mtype: "Procurement", start: d.toISOString().slice(0, 10), end: addDays(d, 90).toISOString().slice(0, 10), rent: "", deposit: "", avail: "", lease: "12", payday: "1st", penaltyM: "1", mgmt: "10", adminFee: "R1 250 (natural persons) / R1 550 (companies and trusts), excl. VAT", approached: "No", water: "", elec: "", payprop: "No", paypropAmt: "", levyAgent: "", levyValue: "", ratesSettle: "No", muni: "", ratesValue: "", postal: "", notes: "", pets: "Ask the landlord", decl: {} }; }
const RENT = () => !!S && S.L.ListingType === "Rental";
const RX = () => S.X.r || (S.X.r = rentDefaults());
const ADM = () => RENT() ? "the Rental Administrator" : "the Sales Administrator";
const OWNER = (cap) => RENT() ? (cap ? "Landlord" : "landlord") : (cap ? "Seller" : "seller");
function seller(n) { return { id: null, OwnerNo: n, SellerTitle: "Mr", FirstNames: "", Surname: "", IDNumber: "", MaritalStatus: "Unmarried", Cell: "", HomePhone: "", Email: "", ResidentialAddress: "", BondAccount: "", Bank: {}, PopiaConsent: false, PopiaSignedAt: null, sig: null }; }
const STYPES = ["Street", "Avenue", "Road", "Drive", "Crescent", "Close", "Lane", "Way", "Place", "Boulevard", "Circle", "Court", "Cove", "Extension", "Highway", "Square", "Terrace", "Walk", "Loop", "Mews", "Ring", "Row", "Gardens", "Grove", "Rise", "View", "Link", "Park", "Trail"];
const street = () => { const n = (S.L.StreetName || "").trim(), t = (S.X && S.X.p && S.X.p.stype) || ""; return t && !new RegExp("\\b" + t + "$", "i").test(n) ? n + " " + t : n; };
const title = () => { const l = S.L; return [l.UnitNo && "Unit " + l.UnitNo, l.Complex, (l.StreetNumber + " " + street()).trim()].filter(Boolean).join(", "); };
function splitStreet() { const p = S.X.p, n = (S.L.StreetName || "").trim(), w = n.split(/\s+/), last = w[w.length - 1] || ""; const hit = STYPES.find(t => t.toLowerCase() === last.toLowerCase() || (t === "Street" && /^st\.?$/i.test(last)) || (t === "Avenue" && /^ave?\.?$/i.test(last)) || (t === "Road" && /^rd\.?$/i.test(last)) || (t === "Drive" && /^dr\.?$/i.test(last))); if (hit && w.length > 1) { S.L.StreetName = w.slice(0, -1).join(" "); p.stype = hit; return true; } return false; }
function streetTypeField() {
  binders.push(() => { const el = $("#stype"); if (el) el.onchange = () => { S.X.p.stype = el.value; S.dirty = true; }; });
  return `<label class="f" for="stype">Street type <span class="h">as on MOON</span><select id="stype">${["", ...STYPES].map(t => `<option ${t === (S.X.p.stype || "") ? "selected" : ""}>${t}</option>`).join("")}</select></label>`;
}
const streetChange = el => { if (splitStreet()) { el.value = S.L.StreetName; const t = $("#stype"); if (t) t.value = S.X.p.stype; } };

function idCheck(v) { v = (v || "").replace(/\s/g, ""); if (!v) return "ID number needed"; if (!/^\d{13}$/.test(v)) return "ID number must be 13 digits"; let s = 0; for (let i = 0; i < 13; i++) { let d = +v[i]; if (i % 2) { d *= 2; if (d > 9) d -= 9; } s += d; } return s % 10 ? "This ID number fails the check digit. Please re-check it." : ""; }
function idInfo(v) { v = (v || "").replace(/\s/g, ""); if (idCheck(v)) return ""; const yy = +v.slice(0, 2), cent = yy > (today.getFullYear() % 100) ? 1900 : 2000; return `Born ${v.slice(4, 6)}/${v.slice(2, 4)}/${cent + yy} · ${+v[6] >= 5 ? "male" : "female"} · ${v[10] === "0" ? "SA citizen" : "permanent resident"}`; }
const spouseNeeded = s => s.MaritalStatus === "Married in community of property";

/* ---------------- saving: phone first, vault when there is signal ---------------- */
const Local = (() => {
  let dbp;
  const db = () => dbp || (dbp = new Promise((res, rej) => { const r = indexedDB.open("c21office", 1); r.onupgradeneeded = () => r.result.createObjectStore("drafts", { keyPath: "lid" }); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }));
  const tx = async (mode, fn) => { const d = await db(); return new Promise((res, rej) => { const t = d.transaction("drafts", mode), st = t.objectStore("drafts"); const q = fn(st); t.oncomplete = () => res(q && q.result); t.onerror = () => rej(t.error); }); };
  return { put: r => tx("readwrite", st => st.put(r)), get: lid => tx("readonly", st => st.get(lid)), all: () => tx("readonly", st => st.getAll()), del: lid => tx("readwrite", st => st.delete(lid)) };
})();
const newLid = () => "L" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
function snapshot() {
  const l = S.L;
  S.fields = { Title: title(), StreetNumber: l.StreetNumber, StreetName: l.StreetName, Complex: l.Complex, UnitNo: l.UnitNo, Suburb: l.Suburb, Town: l.Town, ErfNumber: l.ErfNumber, PropertyType: l.PropertyType, SellerName: l.SellerName, SellerType: l.SellerType, SigningMode: l.SigningMode, IntakeData: JSON.stringify(S.X), AgentName: me.name, AgentEmail: me.email, ...cols(), SellerCell: owners().map(s => s.Cell).filter(Boolean).join(" / "), SellerEmail: owners().map(s => s.Email).filter(Boolean).join(" / "), ListingType: S.L.ListingType || "Sale" };
  S.sellerFields = S.sellers.slice(0, ownerCount()).map(s => ({ OwnerNo: s.OwnerNo, f: { Title: (s.FirstNames + " " + s.Surname).trim() || ("Owner " + s.OwnerNo + " (details to follow)"), OwnerNo: s.OwnerNo, SellerTitle: s.SellerTitle, FirstNames: s.FirstNames, Surname: s.Surname, IDNumber: s.IDNumber, MaritalStatus: s.MaritalStatus, Cell: s.Cell, HomePhone: s.HomePhone, Email: s.Email, ResidentialAddress: s.ResidentialAddress, ...(s.OwnerNo === 1 && s.BondAccount ? { BondAccount: s.BondAccount } : {}), ...(s.OwnerNo === 1 && s.Bank && Object.values(s.Bank).some(Boolean) ? { PrivateData: JSON.stringify({ bank: s.Bank }) } : {}), PopiaConsent: s.PopiaConsent, CapturedBy: me.name, ...(s.sig && !s.sigSaved ? { PopiaSignature: s.sig, PopiaSignedAt: s.PopiaSignedAt } : {}) } }));
}
async function saveListing() {
  const l = S.L;
  if (!l.StreetNumber || !l.StreetName || !l.Suburb) { toast("Fill in the street number, street name and suburb first", 1); return false; }
  if (!SUBURBS.includes(l.Suburb)) { toast("Pick the suburb from the list", 1); return false; }
  if (!S.lid) S.lid = newLid();
  snapshot();
  S.pending = true; S.updated = Date.now();
  try { const { pendingSig, ...keep } = S; await Local.put(keep); }
  catch (e) { console.error(e); toast("Could not save on this phone: " + e.message, 1); return false; }
  S.dirty = false;
  const ok = await sync();
  S.lastSaveOnline = ok && !S.pending;
  return true;
}
const saveSellers = async () => true;
const savedMsg = m => S.lastSaveOnline ? m : m + " on this phone. It sends when there's signal.";

let syncing = null, needSignin = false;
async function sync() {
  if (!navigator.onLine) { badge(); return false; }
  if (syncing) { await syncing; }
  syncing = (async () => {
    let allOk = true;
    if (!navigator.onLine) { badge(); return false; }
    const recs = (await Local.all()).filter(r => r.pending).sort((a, b) => a.updated - b.updated);
    for (const r of recs) {
      try { await (r.kind === "tenant" ? syncTenant(r) : syncOne(r)); } catch (e) { console.error(e); allOk = false; if (/SIGNIN/.test(e.message)) { needSignin = true; break; } }
    }
    badge();
    return allOk;
  })();
  const r = await syncing; syncing = null; return r;
}
async function syncOne(r) {
  const stamp = r.updated;
  const send = async f => { if (!r.id) { const it = await DB.create("Listings", { ...f, ListingStatus: "Draft" }); r.id = it.ID || it.Id; await Local.put(r); } else await DB.update("Listings", r.id, f); };
  try { await send(r.fields); }
  catch (e) { if (!/does not exist|SellerCell|SellerEmail|ListingType/i.test(e.message)) throw e; const { SellerCell, SellerEmail, ListingType, ...f } = r.fields; await send(f); }
  for (const sf of r.sellerFields || []) {
    const s = r.sellers.find(x => x.OwnerNo === sf.OwnerNo); if (!s) continue;
    const f = { ...sf.f, ListingId: r.id };
    if (!s.id) { const it = await DB.create("Sellers", f); s.id = it.ID || it.Id; } else await DB.update("Sellers", s.id, f);
    if (f.PopiaSignature) { s.sigSaved = true; delete sf.f.PopiaSignature; }
    await Local.put(r);
  }
  for (const ff of [...(r.ficaFiles || [])]) {
    const sl = r.sellers.find(x => x.OwnerNo === ff.owner) || r.sellers[0];
    if (!sl || !sl.id) break;
    await DB.attach("Sellers", sl.id, ff.file);
    r.ficaFiles = r.ficaFiles.filter(x => x.file.name !== ff.file.name); await Local.put(r);
    if (S && S.lid === r.lid) S.ficaFiles = (S.ficaFiles || []).filter(x => x.file.name !== ff.file.name);
  }
  const sent = [];
  for (const file of [...(r.files || [])]) { await DB.attach("Listings", r.id, file); sent.push(file.name); r.files = r.files.filter(f => f.name !== file.name); await Local.put(r); }
  r.attached = await DB.attachments("Listings", r.id);
  if (r.submit) await DB.update("Listings", r.id, { ListingStatus: "Awaiting checks" });
  if (r.submit && r.mail && !r.mailSent) { try { await DB.create("Outbox", { ...r.mail, ListingId: r.id }); } catch (e) { console.error("outbox", e); } r.mailSent = true; await Local.put(r); }
  // copy server ids back to the open intake
  if (S && S.lid === r.lid) {
    S.id = r.id; S.attached = r.attached;
    S.files = S.files.filter(f => !sent.includes(f.name));
    r.sellers.forEach(x => { const t = S.sellers.find(y => y.OwnerNo === x.OwnerNo); if (t) { t.id = x.id; t.sigSaved = x.sigSaved || t.sigSaved; } });
  }
  const latest = await Local.get(r.lid);
  if (latest && latest.updated !== stamp) return; // edited again while sending; next sync picks it up
  if (r.submit) { await Local.del(r.lid); }
  else { r.pending = false; await Local.put(r); }
  if (S && S.lid === r.lid) S.pending = false;
}
async function badge() {
  let el = $("#sync"); if (!el) { el = document.createElement("button"); el.id = "sync"; el.className = "syncb"; $(".top-in").appendChild(el); el.onclick = () => needSignin ? pca.acquireTokenRedirect({ scopes: SCOPES, account }) : sync().then(() => view === "home" && home()); }
  let n = 0; try { n = (await Local.all()).filter(r => r.pending).length; } catch (e) {}
  const off = !navigator.onLine;
  el.style.display = n || off || needSignin ? "" : "none";
  el.className = "syncb" + (needSignin ? " bad" : "");
  el.textContent = needSignin ? "Sign in again to send " + n : n ? `${n} waiting for signal${off ? "" : " · tap to send"}` : "Offline";
}
window.addEventListener("online", () => { badge(); sync().then(() => view === "home" && home()); });
window.addEventListener("offline", badge);
setInterval(() => navigator.onLine && sync(), 60000);
const ownerCount = () => +(S.X.owners || 1);

/* ---------------- views ---------------- */
let view = "home";
function F(obj, k, label, o = {}) {
  const id = "f" + Math.random().toString(36).slice(2, 8);
  const v = obj[k] ?? "";
  const input = o.opts ? `<select id="${id}">${o.opts.map(x => `<option ${x === v ? "selected" : ""}>${esc(x)}</option>`).join("")}</select>`
    : o.area ? `<textarea id="${id}">${esc(v)}</textarea>`
    : `<input id="${id}" value="${esc(v)}" ${o.type ? `type="${o.type}"` : ""} ${o.num ? 'inputmode="numeric"' : ""} ${o.ph ? `placeholder="${esc(o.ph)}"` : ""} autocomplete="off">`;
  const pre = obj._pre && obj._pre[k];
  binders.push(() => { const el = document.getElementById(id); el.addEventListener("input", () => { obj[k] = el.value; if (S) S.dirty = true; if (obj._pre) { delete obj._pre[k]; const t = el.parentElement.querySelector(".tag"); if (t) t.remove(); } o.on && o.on(el); }); el.addEventListener("change", () => { obj[k] = el.value; o.change && o.change(el); }); o.on && o.on(el); });
  return `<label class="f ${o.full ? "full" : ""}${o.req ? " req" : ""}" for="${id}">${esc(label)}${pre ? ` <span class="tag">filled in · check</span>` : ""}${o.h ? ` <span class="h">${esc(o.h)}</span>` : ""}${input}${o.after || ""}</label>`;
}
// every label.req whose field is empty gets marked; returns how many are empty and scrolls to the first
function markMissing(root) {
  let first = null, n = 0;
  (root || document).querySelectorAll("label.req").forEach(l => { const i = l.querySelector("input,select,textarea"); const empty = i && !String(i.value || "").trim(); l.classList.toggle("miss", !!empty); if (empty) { n++; first = first || l; } });
  if (first) first.scrollIntoView({ behavior: "smooth", block: "center" });
  return n;
}
let binders = [];
// Home button in the header on every screen except home itself (asks first when an unsaved form would be lost)
function homeBtn() { const b = $("#homeBtn"); if (b) b.hidden = view === "home" || typeof me === "undefined" || !me || !me.email; }
document.addEventListener("click", e => {
  if (!e.target.closest || !e.target.closest("#homeBtn")) return;
  if ((view === "offer" && OF && !OF.id) || (view === "commcalc" && CA && CA.dirty) || ["buyerForm", "tform", "leaseform", "leasesign", "commbuyer", "commleaseform"].includes(view) || (view === "commoffer" && COF && !COF.id)) { if (!confirm("Go to the home page? Anything on this form that isn't saved yet will be lost.")) return; }
  window.scrollTo(0, 0); home();
});
new MutationObserver(() => homeBtn()).observe(document.getElementById("app") || document.body, { childList: true });
function mount(html) {
  // let a focused field finish its own change event before the screen is replaced (it may redraw itself)
  const a = document.activeElement; if (a && a !== document.body && $("#app").contains(a)) a.blur();
  binders = []; $("#app").innerHTML = typeof html === "function" ? html() : html; homeBtn(); if (typeof view === "undefined" || view !== "home") backGuard();
}
function bind() { binders.forEach(f => f()); binders = []; }
// the phone/browser back button steps back inside the app (it presses the page's own "←" button) instead of leaving it
function backGuard() { try { if (!(history.state && history.state.c21)) history.pushState({ c21: 1 }, ""); } catch (e) {} }
window.addEventListener("popstate", () => {
  const b = [...document.querySelectorAll("#app button")].find(x => /^\s*←/.test(x.textContent) && !x.hidden && x.offsetParent !== null);
  if (b) { backGuard(); b.click(); } else if (view !== "home") { backGuard(); home(); }
});

let adminCounts = null;
async function loadAdminCounts() {
  if (!isAdmin || !navigator.onLine) return null;
  try {
    const rows = PREVIEW ? DB.mem.Listings.filter(x => ["Awaiting checks", "Withdrawal requested"].includes(x.ListingStatus) || x.ChangeRequested)
      : await DB.query("Listings", `$select=ID,ListingStatus${hasCR ? ",ChangeRequested" : ""}${hasLT ? ",ListingType" : ""}&$filter=ListingStatus eq 'Awaiting checks' or ListingStatus eq 'Withdrawal requested'${hasCR ? " or ChangeRequested eq 1" : ""}&$top=500`);
    const isUpd = r => r.ListingStatus === "Withdrawal requested" || (r.ChangeRequested && r.ListingStatus !== "Awaiting checks");
    let apps = 0; try { apps = PREVIEW ? DB.mem.Tenants.filter(x => x.AppStatus === "Submitted").length : (await DB.query("Tenants", "$select=ID&$filter=AppStatus eq 'Submitted'&$top=500")).length; } catch (e) {}
    const deals = await dealsWaiting();
    return adminCounts = { Sale: rows.filter(r => !isUpd(r) && typeOf(r) === "Sale").length, Rental: rows.filter(r => !isUpd(r) && typeOf(r) === "Rental").length, updates: rows.filter(isUpd).length, apps, deals };
  } catch (e) { return null; }
}
function adminTabs(cur) {
  if (!isAdmin) return "";
  const c = adminCounts || {}, n = k => c[k] ? `<span class="tn">${c[k]}</span>` : "";
  return `<nav class="tabs">${[["admin", "Admin"], ["Sale", "Sales queue"], ["Rental", "Rental queue"], ["apps", "Applications"], ["updates", "Update requests"], ["deals", "Deals"], ["overview", "Overview"], ["agents", "Agents"], ["all", "All listings"]].map(([k, l]) => `<button type="button" data-tab="${k}" class="${cur === k ? "cur" : ""}">${l}${["all", "admin", "overview", "agents"].includes(k) ? "" : n(k)}</button>`).join("")}</nav>`;
}
function bindTabs() { document.querySelectorAll("[data-tab]").forEach(b => b.onclick = () => adminGo(b.dataset.tab)); }
async function home() {
  if (window.__swUpdate) { window.__swUpdate = false; location.reload(); return; }
  view = "home"; cardBack = null; $("#hSub").textContent = "Office app"; document.querySelector(".navbar")?.remove(); homeBtn();
  const adminSum = () => { const c = adminCounts || {}, n = ["Sale", "Rental", "apps", "updates", "deals"].reduce((s, k) => s + (c[k] || 0), 0); return n ? `${n} waiting · queues, applications, deals, overview` : "Queues, applications, deals register, business overview"; };
  const draw = () => { $("#app").innerHTML = `<div class="stack">
    ${isAdmin ? `<button class="tile reg adm" id="toAdmin"><b>Admin</b><span id="adminN">${adminSum()}</span></button>` : ""}
    <div class="newrow"><button class="btn acc big" id="newSale">+ New sales listing</button><button class="btn acc big" id="newRent">+ New rental listing</button></div>
    <div id="expbox"></div>
    <div class="tiles">
      <button class="tile" id="toMine"><b>My sales listings</b><span id="mineN">Drafts and submitted</span></button>
      <button class="tile" id="toMineR"><b>My rental listings</b><span id="mineR">Drafts and submitted</span></button>
      <button class="tile" id="toBuyers"><b>My buyers</b><span>Buyers, matches and offers (OTP)</span></button>
      <button class="tile" id="toTenants"><b>My tenants</b><span>Applications and leases</span></button>
      ${C.myDeals || isAdmin || VA ? `<button class="tile" id="toDeals"><b>My deals</b><span>Your sales from the OTP to registration: bond and attorney news</span></button>` : ""}
      <button class="tile reg" id="toReg"><b>Property register</b><span>Every property in Rustenburg: search, suburbs, streets</span></button>
      ${canComm() ? `<button class="tile reg" id="toComm"><b>Commercial</b><span>Business and industrial properties, pricing and returns</span></button>` : ""}
    </div></div>`;
    bindTabs();
    $("#newSale").onclick = () => { S = blank(); S.L.ListingType = "Sale"; intake(); };
    $("#newRent").onclick = () => { S = blank(); S.L.ListingType = "Rental"; intake(); };
    const ta = $("#toAdmin"); if (ta) ta.onclick = adminHub;
    $("#toBuyers").onclick = myBuyers;
    $("#toMine").onclick = () => myListings("Sale");
    $("#toMineR").onclick = () => myListings("Rental");
    $("#toTenants").onclick = myTenants;
    const td = $("#toDeals"); if (td) td.onclick = myDeals;
    $("#toReg").onclick = () => { REG.q = ""; REG.stack = []; register(); };
    const tc = $("#toComm"); if (tc) tc.onclick = commercial;
  };
  draw();
  Local.all().then(loc => { for (const [t, id] of [["Sale", "#mineN"], ["Rental", "#mineR"]]) { const mine = loc.filter(r => r.kind !== "tenant" && typeOf(r.L) === t), n = mine.filter(r => !r.submit).length, w = mine.filter(r => r.pending).length; const e = $(id); if (e && n) e.textContent = `${n} draft${n > 1 ? "s" : ""} on this phone${w ? ` · ${w} waiting for signal` : ""}`; } }).catch(() => {});
  if (isAdmin) { await loadAdminCounts(); if (view === "home") { const t = $("#adminN"); if (t) t.textContent = adminSum(); } }
  const ex = await expiringSoon(), eb = $("#expbox");
  if (eb && view === "home" && ex.length) {
    const past = r => new Date(r.MandateExpiry) < new Date();
    const nPast = ex.filter(past).length, nSoon = ex.length - nPast;
    eb.innerHTML = `<details class="card warn"><summary style="cursor:pointer"><b style="font-size:17px">Mandates: ${[nPast && nPast + " expired", nSoon && nSoon + " expiring in 14 days"].filter(Boolean).join(" · ")}</b><span class="audit" style="display:block">${isAdmin ? "Office-wide, still marked Active. Tap to see them." : "Yours. Renew with the seller, or request withdrawal. Tap to see them."}</span></summary><div class="stack" style="margin-top:10px">${ex.map(r => `<div class="item" data-x="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Suburb || "")}${isAdmin ? " · " + esc(r.AgentName || "") : ""}</small></div><span class="pill ${past(r) ? "bad" : "wait"}">${past(r) ? "Expired " : "Expires "}${fmtD(r.MandateExpiry)}</span></div>`).join("")}</div></details>`;
    eb.querySelectorAll("[data-x]").forEach(el => el.onclick = () => { cardBack = home; listingCard(+el.dataset.x); });
  }
  expiryReminders(ex);
}
let mineType = "Sale";
async function myListings(type) {
  if (typeof type === "string") mineType = type; const T = mineType;
  view = "mine"; cardBack = myListings; $("#hSub").textContent = T === "Rental" ? "My rental listings" : "My sales listings"; document.querySelector(".navbar")?.remove();
  $("#app").innerHTML = `<div class="stack"><button class="btn wide" id="mhome">← Home</button>
    <div class="card"><h2 style="font-size:20px">Drafts</h2><p class="lead" style="margin:4px 0 12px">Started, not submitted yet.</p><div class="stack" id="drafts"><p class="audit">Loading…</p></div></div>
    <div class="card"><h2 style="font-size:20px">Submitted</h2><p class="lead" style="margin:4px 0 12px">Read-only once submitted. Tap an Active listing to request a change or withdrawal.</p><div class="stack" id="subs"><p class="audit">Loading…</p></div></div></div>`;
  $("#mhome").onclick = home;
  const loc = (await Local.all().catch(() => [])).filter(r => r.kind !== "tenant" && typeOf(r.L) === T);
  let rows = [], online = navigator.onLine;
  const LT = hasLT ? ",ListingType" : "";
  if (online) try { rows = PREVIEW ? DB.mem.Listings.filter(x => x.ListingStatus === "Draft") : await DB.query("Listings", `$select=ID,Title,Suburb,PropertyType,Modified${LT}&$filter=ListingStatus eq 'Draft' and AgentEmail eq '${me.email}'&$orderby=Modified desc&$top=50`); }
  catch (e) { console.error(e); }
  rows = rows.filter(r => typeOf(r) === T);
  const ids = new Set(loc.map(r => r.id).filter(Boolean));
  const items = [
    ...loc.filter(r => !r.submit).map(r => `<div class="item" data-lid="${r.lid}"><div><b>${esc(r.fields?.Title || "New listing")}</b><small>${esc(r.L?.Suburb || "")}</small></div><span class="pills">${typePill(r.L)}<span class="pill ${r.pending ? "wait" : ""}">${r.pending ? "On phone · waiting" : "Draft"}</span></span></div>`),
    ...loc.filter(r => r.submit).map(r => `<div class="item ro"><div><b>${esc(r.fields?.Title || "")}</b><small>${esc(r.L?.Suburb || "")}</small></div><span class="pill wait">Submit waiting for signal</span></div>`),
    ...rows.filter(r => !ids.has(r.ID)).map(r => `<div class="item" data-id="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Suburb || "")}</small></div><span class="pills">${typePill(r)}<span class="pill">Draft</span></span></div>`)];
  $("#drafts").innerHTML = (online ? "" : `<p class="audit">No signal: showing drafts saved on this phone.</p>`) + (items.join("") || `<p class="audit">No drafts. Start one from the home screen.</p>`);
  document.querySelectorAll("#drafts .item[data-id]").forEach(el => el.onclick = () => openDraft(+el.dataset.id));
  document.querySelectorAll("#drafts .item[data-lid]").forEach(el => el.onclick = () => openLocal(el.dataset.lid));
  let subs = [];
  if (online) try { subs = PREVIEW ? DB.mem.Listings.filter(x => x.ListingStatus !== "Draft") : await DB.query("Listings", `$select=ID,Title,Suburb,PropertyType,ListingStatus,MoonRef${hasCR ? ",ChangeRequested" : ""}${LT}&$filter=ListingStatus ne 'Draft' and AgentEmail eq '${me.email}'&$orderby=Modified desc&$top=100`); }
  catch (e) { console.error(e); }
  const lab = STATUS_LABEL;
  subs = subs.filter(r => typeOf(r) === T);
  $("#subs").innerHTML = subs.length ? subs.map(r => `<div class="item ${r.ListingStatus === "Awaiting checks" ? "ro" : ""}" data-c="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Suburb || "")}${r.MoonRef ? " · MOON " + esc(r.MoonRef) : ""}</small></div><span class="pills">${typePill(r)}<span class="pill ${r.ListingStatus === "Active" && !r.ChangeRequested ? "ok" : "wait"}">${r.ChangeRequested && r.ListingStatus === "Active" ? "Change requested" : esc(lab[r.ListingStatus] || r.ListingStatus)}</span></span></div>`).join("") : `<p class="audit">${online ? "Nothing submitted yet." : "Shows when you have signal."}</p>`;
  document.querySelectorAll("#subs .item:not(.ro)").forEach(el => el.onclick = () => listingCard(+el.dataset.c));
}
async function openLocal(lid) { const r = await Local.get(lid); if (!r) return toast("Draft not found on this phone", 1); S = Object.assign(blank(), r); S.step = Math.max(1, r.step || 1); intake(); }
async function openDraft(id) {
  const loc = (await Local.all().catch(() => [])).find(r => r.id === id);
  if (loc) return openLocal(loc.lid);
  if (!navigator.onLine) return toast("No signal. Only drafts saved on this phone open offline.", 1);
  toast("Opening draft…");
  try { await loadServer(id); S.lid = newLid(); S.step = 1; }
  catch (e) { console.error(e); toast("Could not open the draft", 1); return; }
  intake();
}
async function loadServer(id) {
  S = blank();
  {
    const it = PREVIEW ? DB.mem.Listings.find(x => x.ID === id) : await sp(L("Listings") + `/items(${id})?$select=ID,StreetNumber,StreetName,Complex,UnitNo,Suburb,Town,ErfNumber,PropertyType,SellerName,SellerType,SigningMode,IntakeData,AgentName,AgentEmail,ListingStatus,MoonRef,Created,Modified${hasLT ? ",ListingType" : ""}`);
    S.L.ListingType = typeOf(it);
    S.id = id; S.agentName = it.AgentName; S.agentEmail = it.AgentEmail; S.status = it.ListingStatus; S.moon = it.MoonRef; S.modified = it.Modified;
    for (const k of Object.keys(S.L)) if (it[k] != null) S.L[k] = it[k];
    if (it.IntakeData) { try { const j = JSON.parse(it.IntakeData); for (const [k, v] of Object.entries(j)) { if (v && typeof v === "object" && !Array.isArray(v) && S.X[k] && typeof S.X[k] === "object") Object.assign(S.X[k], v); else S.X[k] = v; } } catch (e) {} }
    const ss = PREVIEW ? DB.mem.Sellers.filter(x => x.ListingId === id) : await DB.query("Sellers", `$select=ID,OwnerNo,SellerTitle,FirstNames,Surname,IDNumber,MaritalStatus,Cell,HomePhone,Email,ResidentialAddress,BondAccount,PrivateData,PopiaConsent,PopiaSignedAt&$filter=ListingId eq ${id}&$orderby=OwnerNo`);
    if (ss.length) S.sellers = ss.map(x => { let pd = {}; try { pd = JSON.parse(x.PrivateData || "{}"); } catch (e) {} const { PrivateData, ...rest } = x; return { ...seller(x.OwnerNo || 1), ...rest, Bank: pd.bank || {}, id: x.ID, sigSaved: !!x.PopiaConsent }; });
    S.attached = await DB.attachments("Listings", id);
  }
}

function intake() {
  view = "intake";
  const st = STEPS[S.step];
  $("#hSub").textContent = S.lid ? title() : "New listing";
  const ms = stepMissing();
  mount(() => `<nav class="rail" id="rail">${STEPS.map((s, i) => `<button data-go="${i}" class="${i === S.step ? "cur" : ""} ${i && i < 10 && !ms.has(i) && S.lid ? "done" : ""}">${i && i < 10 && !ms.has(i) && S.lid ? "✓ " : ""}${esc(stepT(i))}</button>`).join("")}</nav>
    ${S.X.returnNote ? `<div class="note" style="margin-bottom:12px"><b>Sent back by ${esc(S.X.returnNote.by)}:</b> ${esc(S.X.returnNote.text)}</div>` : ""}
    ${S.step ? meter() : ""}
    <main class="card step">${(VIEW[st.id] || soon)()}</main>`);
  bind();
  document.querySelectorAll("[data-go]").forEach(b => b.onclick = () => go(+b.dataset.go));
  const cur = $("#rail .cur"); cur && cur.scrollIntoView({ inline: "center", block: "nearest" });
  nav();
  window.scrollTo(0, 0);
}
function nav() {
  document.querySelector(".navbar")?.remove();
  const n = document.createElement("div"); n.className = "navbar";
  const last = S.step === STEPS.length - 1;
  n.innerHTML = `<div class="in"><button class="btn" id="back">${S.step ? "Back" : "Home"}</button><button class="btn pri" id="next">${last ? "Save" : "Save & next"}</button></div>`;
  document.body.appendChild(n);
  $("#back").onclick = () => S.step ? go(S.step - 1, true) : home();
  $("#next").onclick = async () => { const ok = await (SAVE[STEPS[S.step].id] || (async () => true))(); if (ok && !last) go(S.step + 1, true); };
}
function go(i, skipSave) { S.step = i; intake(); }

const soon = () => `<h2>${esc(STEPS[S.step].t)}</h2><p class="lead">This station is next on the build list. It will follow your prototype exactly.</p>`;

/* ---- Before the visit ---- */
function suburbField() {
  const id = "sub" + Math.random().toString(36).slice(2, 6);
  binders.push(() => {
    const inp = document.getElementById(id), box = document.getElementById(id + "s");
    const show = () => { const q = inp.value.trim().toLowerCase(); const hits = q ? SUBURBS.filter(s => s.toLowerCase().includes(q)).slice(0, 8) : []; box.innerHTML = hits.map(h => `<button type="button">${esc(h)}</button>`).join(""); box.style.display = hits.length && !(hits.length === 1 && hits[0] === inp.value) ? "block" : "none"; box.querySelectorAll("button").forEach(b => b.onclick = () => { inp.value = S.L.Suburb = b.textContent; box.style.display = "none"; msg(); }); };
    const msg = () => { const m = document.getElementById(id + "m"); m.className = SUBURBS.includes(inp.value) ? "okt" : "err"; m.textContent = !inp.value ? "" : SUBURBS.includes(inp.value) ? "✓ MOON suburb" : "Pick a suburb from the list"; };
    inp.addEventListener("input", () => { S.L.Suburb = inp.value; show(); msg(); });
    msg();
  });
  return `<label class="f" for="${id}">Suburb <span class="h">start typing, then tap the suburb</span><input id="${id}" value="${esc(S.L.Suburb)}" placeholder="e.g. saf" autocomplete="off"><div class="suggest" id="${id}s" style="display:none"></div><span id="${id}m"></span></label>`;
}
const VIEW = {};
const SAVE = {};
VIEW.prep = () => {
  const l = S.L;
  binders.push(() => {
    $("#rep").addEventListener("change", e => { S.files.push(...e.target.files); renderFiles(); S.dirty = true; });
    renderFiles();
  });
  return `<h2>Before the visit</h2><p class="lead">Fill in what you know from the property report. Everything can be changed at the visit. Nothing here involves the current listings.</p>
  ${regLookup()}${regNote()}
  <div class="grid">
    ${F(l, "StreetNumber", "Street number", { ph: "e.g. 14" })}
    ${F(l, "StreetName", "Street name", { ph: "e.g. Kremetart", change: streetChange })}
    ${streetTypeField()}
    ${F(l, "Complex", "Estate or complex", { h: "if any" })}
    ${F(l, "UnitNo", "Unit number", { h: "if any" })}
    ${suburbField()}
    ${F(l, "Town", "Town", { opts: TOWNS })}
    ${F(l, "ErfNumber", "Erf number", { ph: "e.g. Erf 2219 Cashan Ext 3" })}
    ${F(l, "PropertyType", "Property type", { opts: PTYPES })}
    ${F(l, "SellerName", "Seller name", { h: "as on the property report / title deed", full: 1, ph: "e.g. Pieter & Anna Smit" })}
  </div>
  <h3 style="margin:22px 0 6px">Property report</h3>
  <label class="f">Attach the PDF from Loom <input type="file" id="rep" accept="application/pdf,image/*" multiple></label>
  <div class="files" id="files"></div>`;
};
function renderFiles() { const el = $("#files"); if (!el) return; el.innerHTML = [...(S.attached || []).map(n => `<div>✓ ${esc(n)} <span class="audit">saved</span></div>`), ...S.files.map(f => `<div>${esc(f.name)} <span class="audit">saves when you tap Save</span></div>`)].join(""); }
SAVE.prep = async () => { const ok = await saveListing(); if (ok) toast(savedMsg("Draft saved")); return ok; };

/* ---- 1 Seller & consent ---- */
const POPIA = `I consent to ${esc(C.legal)} processing my personal information, and information about my property, to market and sell the property and to comply with the Financial Intelligence Centre Act. My name and contact details are shared with the agents and office staff of CENTURY 21 Rustenburg to arrange viewings and present offers. Once an offer to purchase is signed, my identity, FICA and signed listing documents are shared with the agents involved in the sale and, as needed, with the conveyancers, banks and bond originators handling the transfer and bonds. My information is kept securely for at least five years as the law requires, and I may ask to see or correct it at any time.`;
VIEW.consent = () => {
  const l = S.L, s1 = S.sellers[0];
  binders.push(() => {
    document.querySelectorAll("[data-st]").forEach(b => b.onclick = () => { l.SellerType = b.dataset.st; intake(); });
    document.querySelectorAll("[data-mode]").forEach(b => b.onclick = () => { l.SigningMode = b.dataset.mode; intake(); });
    document.querySelectorAll("[data-x]").forEach(el => el.addEventListener("input", () => { const [a, b] = el.dataset.x.split("."); S.X[a][b] = el.type === "checkbox" ? el.checked : el.value; }));
    const pad = $("#sig1"); if (pad) sigPad(pad, s1);
  });
  const types = [["Individual", "Individual", "ID, proof of residence, marital status"], ["Deceased estate", "Deceased estate", "Executor signs, letters of executorship"], ["Company or CC", "Company or CC", "Registered name, resolution, directors"], ["Trust", "Trust", "Letters of authority, trustees"]];
  const modes = [["Seller with agent", "Yes, signing here", "Seller signs on this phone now"], ["Send link", "No, send a link", "WhatsApp, email or SMS to sign from anywhere"], ["Paper forms", "Paper forms, already signed", "Upload photos of the signed forms"]];
  const who = l.SellerType === "Deceased estate" ? "Executor signature (as executor)" : l.SellerType === "Company or CC" ? "Signature of authorised director" : l.SellerType === "Trust" ? "Signature of authorised trustee" : OWNER(1) + " signature";
  return `<h2>${RENT() ? "Who is the landlord?" : "Who is selling?"}</h2><p class="lead">The seller type decides which FICA documents and signatories the pack needs. Consent comes first, before personal details.</p>
  <div class="seg">${types.map(([k, b, t]) => `<button type="button" data-st="${k}" aria-pressed="${l.SellerType === k}"><b>${b}</b><span>${t}</span></button>`).join("")}</div>
  ${l.SellerType === "Deceased estate" ? estatePanel() : ""}${l.SellerType === "Company or CC" || l.SellerType === "Trust" ? jurPanel() : ""}
  <h3 style="margin:22px 0 8px">Is the ${OWNER()} with you?</h3>
  <div class="seg">${modes.map(([k, b, t]) => `<button type="button" data-mode="${k}" aria-pressed="${l.SigningMode === k}"><b>${b}</b><span>${t}</span></button>`).join("")}</div>
  ${l.SigningMode === "Seller with agent" ? `<h3 style="margin:22px 0 8px">POPIA consent</h3>
    <div class="legal">${RENT() ? POPIA.replace("to market and sell the property", "to market and let the property, and to manage the lease where I appoint the agency to do so").replace("to arrange viewings and present offers. Once an offer to purchase is signed, my identity, FICA and signed listing documents are shared with the agents involved in the sale and, as needed, with the conveyancers, banks and bond originators handling the transfer and bonds.", "to arrange viewings and present applications. Once a lease is signed, my identity, FICA and signed documents are shared as needed with the tenant, PayProp (the payment and deposit system the office uses) and, where needed, attorneys.") : POPIA}</div>
    <b style="display:block;margin:14px 0 6px">${esc(who)}</b>
    ${s1.sigSaved ? `<div class="note ok">POPIA consent signed${s1.PopiaSignedAt ? " " + new Date(s1.PopiaSignedAt).toLocaleString("en-ZA") : ""}.</div>` : `<div class="sigbox"><canvas id="sig1"></canvas><span class="ph">Sign here with a finger</span></div><div class="row" style="margin-top:8px"><button type="button" class="btn" id="sig1c">Clear</button><span class="audit">The SMS code check is added with the send-link option.</span></div>`}`
  : l.SigningMode === "Send link" ? `<div class="note" style="margin-top:14px">The seller will receive a link at the end to check their details and sign POPIA consent, disclosure and mandate on their own phone. Carry on with what you know. <b>Sending the link is being built next.</b></div>`
  : paperPanel()}`;
};
const PAPER = [["mand", "Signed mandate", "every page, initialled and signed"], ["disc", "Signed disclosure (Annexure A)", "both pages"], ["popia", "Signed POPIA consent", ""]];
function paperPanel() {
  const X = S.X; X.paper = X.paper || {};
  binders.push(() => {
    document.querySelectorAll("[data-pp]").forEach(inp => inp.onchange = async () => {
      const k = inp.dataset.pp, files = [...inp.files]; if (!files.length) return;
      toast("Preparing " + files.length + " page" + (files.length > 1 ? "s" : "") + "…");
      S.ficaFiles = S.ficaFiles || []; let i = 0;
      for (const f of files) {
        const name = `paper-${k}-${Date.now()}-${i++}`; let out = null;
        if (/^image\//.test(f.type)) { const sh = await shrink(f, i); if (sh) out = new File([sh], name + ".jpg", { type: "image/jpeg" }); }
        else out = new File([f], name + (f.name.match(/\.\w+$/) || [".pdf"])[0], { type: f.type || "application/pdf" });
        if (out) S.ficaFiles.push({ owner: 1, doc: "Paper " + k, file: out });
      }
      X.paper[k] = (X.paper[k] || 0) + files.length; S.dirty = true;
      toast("Added. Tap Save to file it securely."); intake();
    });
    const a = $("#prM"), b = $("#prA"); if (a) a.onclick = () => showDoc("mandate", true); if (b) b.onclick = () => showDoc("annex", true);
  });
  const pend = k => (S.ficaFiles || []).filter(f => f.doc === "Paper " + k).length;
  return `<h3 style="margin:22px 0 6px">Signed on paper</h3>
  <p class="lead" style="margin:0 0 10px">Print the forms filled in with this listing, or use the blank ones from the vault (Sales › _Templates). Once signed, photograph every page here. They are filed with the seller's private record, never with the listing.</p>
  <div class="row" style="gap:8px;flex-wrap:wrap"><button type="button" class="btn" id="prM">📄 Mandate to print</button><button type="button" class="btn" id="prA">📄 Disclosure to print</button></div>
  <p class="audit" style="margin:6px 0 12px">The printouts fill in what you have captured so far. Fill in the steps first for a complete printout.</p>
  <div class="disc">${PAPER.map(([k, l, h]) => `<div class="q"><p><b>${esc(l)}</b>${h ? ` <span class="audit">${esc(h)}</span>` : ""}</p>
    <div class="row"><label class="btn cam">📷 ${X.paper[k] ? "Add page" : "Take photo"}<input type="file" accept="image/*,application/pdf" multiple data-pp="${k}" hidden></label></div>
    ${X.paper[k] ? `<p class="okt" style="margin:8px 0 0">✓ ${X.paper[k]} page${X.paper[k] > 1 ? "s" : ""}${pend(k) ? ` · ${pend(k)} not sent yet` : " · filed"}</p>` : ""}</div>`).join("")}</div>`;
}
function jurPanel() { const co = S.L.SellerType === "Company or CC", J = S.X.jur; const f = co ? [["name", "Registered name", "as on the title deed"], ["reg", "Registration number", "e.g. 2019/123456/07"], ["sign", "Person signing", "director or member"], ["others", "Other directors / members"]] : [["name", "Trust name", "as on the title deed"], ["reg", "Master's reference", "IT number"], ["sign", "Signing trustee"], ["others", "Other trustees"]];
  return `<h3 style="margin:22px 0 8px">${co ? "Property registered in a company or CC" : "Property registered in a trust"}</h3><div class="grid">${f.map(([k, l, h]) => `<label class="f">${esc(l)}${h ? ` <span class="h">${esc(h)}</span>` : ""}<input data-x="jur.${k}" value="${esc(J[k])}"></label>`).join("")}</div>
  <div class="note" style="margin-top:12px">Documents needed: ${(co ? ["CIPC registration documents", "resolution authorising the sale and the signatory", "ID and proof of residence of the signatory and each director or member", "details of anyone owning 5% or more"] : ["letters of authority from the Master", "trust deed", "trustees' resolution authorising the sale and the signatory", "ID and proof of residence of each trustee", "beneficiary and founder details"]).join(" · ")}.</div>`; }
function estatePanel() { const E = S.X.est; return `<h3 style="margin:22px 0 8px">Deceased estate</h3><div class="grid">${[["dec", "Name of the deceased"], ["estno", "Estate number"], ["master", "Master's office", "e.g. North West, Mahikeng"], ["exec", "Executor's full name"], ["letters", "Letters of executorship date"]].map(([k, l, h]) => `<label class="f">${esc(l)}${h ? ` <span class="h">${esc(h)}</span>` : ""}<input data-x="est.${k}" value="${esc(E[k])}"></label>`).join("")}</div>
  <div class="chips" style="margin-top:12px"><label class="chip"><input type="checkbox" data-x="est.poa" ${E.poa ? "checked" : ""}>Someone signs for the executor under a power of attorney</label><label class="chip"><input type="checkbox" data-x="est.spouse" ${E.spouse ? "checked" : ""}>Deceased was married in community of property</label></div>`; }
function sigPad(cv, s) {
  const box = cv.parentElement, r = box.getBoundingClientRect(), dpr = window.devicePixelRatio || 1;
  cv.width = r.width * dpr; cv.height = r.height * dpr; const x = cv.getContext("2d"); x.scale(dpr, dpr); x.lineWidth = 2.4; x.lineCap = "round"; x.lineJoin = "round"; x.strokeStyle = "#0d1530";
  let on = false, drew = false; const p = e => { const b = cv.getBoundingClientRect(); return [e.clientX - b.left, e.clientY - b.top]; };
  cv.onpointerdown = e => { on = true; cv.setPointerCapture(e.pointerId); const [a, b] = p(e); x.beginPath(); x.moveTo(a, b); };
  cv.onpointermove = e => { if (!on) return; const [a, b] = p(e); x.lineTo(a, b); x.stroke(); drew = true; };
  cv.onpointerup = () => { if (!on) return; on = false; if (drew) { s.sig = cv.toDataURL("image/png"); s.PopiaConsent = true; s.PopiaSignedAt = new Date().toISOString(); box.querySelector(".ph").textContent = "Signed"; } };
  const c = document.getElementById(cv.id + "c"); if (c) c.onclick = () => { x.clearRect(0, 0, cv.width, cv.height); s.sig = null; s.PopiaConsent = false; drew = false; box.querySelector(".ph").textContent = "Sign here with a finger"; };
}
SAVE.consent = async () => {
  if (!S.lid) { toast("Save the draft in ‘Before the visit’ first", 1); return false; }
  const s1 = S.sellers[0];
  if (S.L.SigningMode === "Seller with agent" && !s1.sigSaved && !s1.sig) { toast("The seller needs to sign the POPIA consent first", 1); return false; }
  if (!(await saveListing())) return false;
  if (!(await saveSellers(true))) return false;
  toast(savedMsg("Consent saved")); return true;
};

/* ---- 2 Seller details ---- */
function prefillSellers() {
  const nm = (S.L.SellerName || "").trim();
  if (!nm || S.X.prefilledNames || S.sellers.some(s => s.FirstNames || s.Surname)) return;
  const parts = nm.split(/\s*(?:&|\band\b|\ben\b|\/)\s*/i).filter(Boolean);
  const last = parts[parts.length - 1].split(/\s+/), sur = last.length > 1 ? last[last.length - 1] : "";
  parts.forEach((p, i) => {
    const w = p.split(/\s+/); let first, surname;
    if (w.length > 1 && (i === parts.length - 1 || !sur)) { surname = w.pop(); first = w.join(" "); } else { first = w.join(" "); surname = sur; }
    while (S.sellers.length <= i) S.sellers.push(seller(S.sellers.length + 1));
    const s = S.sellers[i]; s.FirstNames = first; s.Surname = surname; s._pre = { FirstNames: 1, Surname: 1 };
  });
  if (parts.length > 1 && ownerCount() < parts.length) S.X.owners = String(Math.min(parts.length, 4));
  S.X.prefilledNames = true;
}
const propAddress = () => [S.L.UnitNo && "Unit " + S.L.UnitNo, S.L.Complex, (S.L.StreetNumber + " " + street()).trim(), S.L.Suburb, S.L.Town].filter(Boolean).join(", ");
VIEW.seller = () => {
  prefillSellers();
  const n = ownerCount();
  while (S.sellers.length < n) S.sellers.push(seller(S.sellers.length + 1));
  const block = (s, i) => `<h3 style="margin:${i ? 22 : 0}px 0 8px">${i ? "Registered owner " + (i + 1) : n > 1 ? "Registered owner 1" : "Seller"}</h3><div class="grid">
    ${F(s, "SellerTitle", "Title", { opts: ["Mr", "Mrs", "Ms", "Dr", "Adv", "Prof"] })}
    ${F(s, "FirstNames", "First names", { ph: "as on the ID" })}
    ${F(s, "Surname", "Surname")}
    ${F(s, "IDNumber", "SA ID number", { num: 1, ph: "13 digits", on: el => { const m = el.parentElement.querySelector(".idm"); const er = idCheck(el.value); m.className = "idm " + (el.value && er ? "err" : "okt"); m.textContent = el.value ? (er || "✓ " + idInfo(el.value)) : ""; }, after: `<span class="idm"></span>` })}
    ${F(s, "MaritalStatus", "Marital status", { opts: ["Unmarried", "Married in community of property", "Married out of community of property", "Divorced", "Widowed"], change: () => intake() })}
    ${F(s, "Cell", "Cell", { type: "tel", ph: "072 555 0148" })}
    ${F(s, "HomePhone", "Home number", { type: "tel", h: "optional" })}
    ${F(s, "Email", "Email", { type: "email" })}
    ${F(s, "ResidentialAddress", "Residential address", { full: 1, after: s.ResidentialAddress ? "" : `<button type="button" class="linkb" data-same="${i}" style="margin-top:6px;justify-self:start">Same as the property: ${esc(propAddress())}</button>` })}
  </div>${spouseNeeded(s) ? `<div class="note" style="margin-top:12px">Married in community of property: the spouse must also consent and sign the mandate. Add the spouse as a registered owner / signatory.</div>` : ""}`;
  binders.push(() => { const o = $("#owners"); o.onchange = () => { S.X.owners = o.value; intake(); }; document.querySelectorAll("[data-same]").forEach(b => b.onclick = () => { const s = S.sellers[+b.dataset.same]; s.ResidentialAddress = propAddress(); S.dirty = true; intake(); }); });
  const anyPre = S.sellers.slice(0, n).some(s => s._pre && Object.keys(s._pre).length);
  return `<h2>${OWNER(1)} details</h2><p class="lead">Captured once, then filled into the listing form, disclosure and mandate automatically.</p>
  ${anyPre ? `<div class="note" style="margin-bottom:14px">Names filled in from <b>Before the visit</b>. Check them against the ID and correct anything that's different.</div>` : ""}
  <label class="f" style="max-width:260px;margin-bottom:16px">Registered owners<select id="owners">${[1, 2, 3, 4].map(k => `<option ${k === n ? "selected" : ""}>${k}</option>`).join("")}</select></label>
  ${S.sellers.slice(0, n).map(block).join("")}
  ${n > 1 ? `<p class="audit" style="margin-top:12px">Each owner signs the consent, disclosure and mandate.</p>` : ""}`;
};
SAVE.seller = async () => {
  if (!S.lid) { toast("Save the draft in ‘Before the visit’ first", 1); return false; }
  for (const s of S.sellers.slice(0, ownerCount())) {
    if (!s.FirstNames || !s.Surname) { toast("Fill in first names and surname for each owner", 1); return false; }
    const er = idCheck(s.IDNumber); if (er) { toast((s.FirstNames || "Owner") + ": " + er, 1); return false; }
    if (!s.Cell && !s.Email) { toast("Add a cell number or email for " + s.FirstNames, 1); return false; }
  }
  if (!(await saveListing())) return false;
  if (!(await saveSellers(false))) return false;
  toast(savedMsg("Seller details saved")); return true;
};

/* ---------------- money + dates ---------------- */
const num = v => +String(v ?? "").replace(/[^\d.]/g, "") || 0;
const R = n => "R " + Math.round(n || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ");
const COMMS = ["7.5", "7", "6.5", "6"];
const BANKS = ["", "No bond", "Standard Bank", "Absa", "FNB", "Nedbank", "Investec", "SA Home Loans", "Capitec", "Eskom Finance Company", "Other"];
const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const fmtD = d => new Date(d).toLocaleDateString("en-ZA", { day: "numeric", month: "short", year: "numeric" });
const expiry = () => S.X.m.expiry ? new Date(S.X.m.expiry) : addDays(S.X.m.mdate || new Date(), 90);
function money() {
  const m = S.X.m, pc = +m.comm || 0;
  let p = num(m.price);
  if (m.pmode === "Nett to seller") { const g = num(m.nett) / (1 - pc * 1.15 / 100); p = m.round5 ? Math.round(g / 5000) * 5000 : Math.round(g); }
  const ex = p * pc / 100;
  return { p, ex, vat: ex * .15, inc: ex * 1.15, nett: p - ex * 1.15 };
}
function rmoney() {
  const r = RX(), rent = num(r.rent), mgmt = r.mtype === "Managing" ? +(r.mgmt || 10) : 0, m = rent * mgmt / 100;
  return { rent, proc: rent, procVat: rent * .15, procInc: rent * 1.15, mgmt: m, mgmtInc: m * 1.15, nett: rent - m * 1.15, deposit: num(r.deposit) };
}
function cols() {
  if (RENT()) { const r = RX(), c = rmoney(); return { MandateType: null, MandateStart: r.start ? new Date(r.start).toISOString() : null, MandateExpiry: r.end ? new Date(r.end).toISOString() : null, AskingPrice: c.rent || null, NettToSeller: c.rent ? Math.round(c.nett) : null, CommissionPct: r.mtype === "Managing" ? +(r.mgmt || 10) : null, Bedrooms: num(S.X.f.c.bed) || null, DisclosureSigned: !!signedAll("disc") }; }
  const m = S.X.m, c = money();
  return {
    MandateType: m.mtype === "Open" ? "Open" : "Sole",
    MandateStart: m.mdate ? new Date(m.mdate).toISOString() : null,
    MandateExpiry: m.mdate ? expiry().toISOString() : null,
    AskingPrice: c.p || null, NettToSeller: c.p ? Math.round(c.nett) : null, CommissionPct: +m.comm || null,
    Bedrooms: num(S.X.f.c.bed) || null,
    DisclosureSigned: !!signedAll("disc")
  };
}

/* ---------------- lists from the office forms ---------------- */
const DISC = ["I am aware of defects in the roof", "I am aware of defects in the electrical systems", "I am aware of defects in the plumbing system (including the swimming pool, if any)", "I am aware of defects in the heating and air-conditioning systems, including the air filters and humidifiers", "I am aware of defects in the septic or other sanitary disposal systems", "I am aware of defects to the property and/or in the basement or foundations of the property, including cracks, seepage and bulges. Other such defects include, but are not limited to, flooding, dampness or wet walls and unsafe concentrations of mould or defects in drain tiling or sump pumps", "I am aware of structural defects in the property", "I am aware of boundary line disputes, encroachments or encumbrances in connection with the property", "I am aware that remodelling or refurbishment has affected the structure of the property", "I am aware that any additions or improvements made to, or any erections made on, the property were made only after the required consents, permissions and permits to do so were properly obtained", "I am aware that a structure on the property has been earmarked as a historic structure or heritage site"]; // as worded in the PPRA prescribed form (regulation 36)
// MOON section 6 (Features), same order and names as MOON's own form
const COUNTS = [["bed", "Bedrooms"], ["bath", "Bathrooms"], ["kit", "Kitchens"], ["dom", "Domestic Accommodation"], ["study", "Study"], ["gar", "Garages"], ["cov", "Covered Parkings"], ["open", "Open Parkings"], ["ens", "En Suite"], ["lounge", "Lounges"], ["dining", "Dining Areas"], ["flat", "Flatlet"], ["storeys", "Storeys"], ["floor", "Floor Area (m²)"], ["land", "Land Area"]];
const FGROUPS = [
  ["General", ["Air Conditioning", "Power 3 Phase", "Office", "Scullery", "Laundry", "Tiled Flooring", "Carpeted Flooring", "Wooden Flooring", "Laminated Flooring", "Security Estate / Cluster"]],
  ["Land features", ["Borehole", "Access Gate", "Clubhouse", "Electric Fencing", "Fence", "Garden", "Golf Course", "Jetty Berth", "Paving", "Pets Allowed", "Pool", "Scenic View", "Sea View", "Security Post"]],
  ["Area / room features", ["Balcony", "Deck", "Entrance Hall", "Family / TV Room", "Garden Cottage", "Guest Toilet", "Lapa", "Pantry", "Patio", "Reception"]],
  ["Extra features", ["24 Hour Security", "Alarm", "Backup Water", "Built-in-Braai", "CCTV", "Central Heating", "Fireplace", "Furnished", "Gym", "Intercom", "Irrigation System", "Satellite", "Smoking Allowed", "Spa Bath", "Squash Court", "Walk-in Closet", "Wheel Chair Friendly", "Backup Generator", "Fire Escape", "Fire Suppression", "Freight Lift", "Passenger Lift", "Fiber Connection", "Built in Cupboards"]]];
const FEATS = FGROUPS.flatMap(g => g[1]);
// features captured before the MOON order (old names) carried over
const OLDF = { "Electric fence": "Electric Fencing", "Generator": "Backup Generator", "Irrigation": "Irrigation System", "Wheelchair friendly": "Wheel Chair Friendly", "Built-in braai": "Built-in-Braai", "24-hour security": "24 Hour Security", "Walk-in closet": "Walk-in Closet", "Spa bath": "Spa Bath", "Central heating": "Central Heating", "Guest toilet": "Guest Toilet", "Scenic view": "Scenic View", "Access gate": "Access Gate", "Pets allowed": "Pets Allowed", "Garden cottage": "Garden Cottage", "Entrance hall": "Entrance Hall", "Family / TV room": "Family / TV Room", "Built-in cupboards": "Built in Cupboards", "Backup water": "Backup Water", "Security post": "Security Post" };
function featRows() {
  const f = moonFeatures();
  return [...COUNTS.map(([k, n]) => [n, (f.c[k] || "0") + (k === "land" && f.c[k] ? " " + (f.c.landUnit || "m²") : "")]), ["Roof Type", f.c.roof || ""], ...FGROUPS.map(([g, list]) => [g, list.filter(k => f.x[k]).join(", ") || "None"]), ["Custom features", (f.custom || []).join(", ") || "None"]];
}
function moonFeatures() {
  const f = S.X.f; f.custom = f.custom || []; if (f.moon) return f;
  for (const [o, n] of Object.entries(OLDF)) if (f.x[o]) { f.x[n] = true; delete f.x[o]; }
  if (f.x["Domestic quarters"]) { f.c.dom = f.c.dom || "1"; delete f.x["Domestic quarters"]; }
  if (f.x["Study"] === true) { f.c.study = f.c.study || "1"; delete f.x["Study"]; }
  if (num(f.c.aircon) > 0) f.x["Air Conditioning"] = true; delete f.c.aircon;
  for (const o of ["Solar", "Turnover switch", "Storage"]) if (f.x[o]) { if (!f.custom.includes(o)) f.custom.push(o); delete f.x[o]; }
  f.moon = 1; return f;
}
const DECL = ["For Sale board allowed", "Show house risk explained and accepted", "Aware of FICA documents needed", "Will obtain electrical, electric fence and gas certificates", "Will notify the bank of the intention to sell", "Price covers all amounts owing on the property", "Will provide approved building plans on request"];
function ficaList() {
  const t = S.L.SellerType, E = S.X.est;
  if (t === "Company or CC") return ["CIPC registration documents", "Resolution authorising the sale", "Signatory's ID and proof of residence", "Directors' IDs and proof of residence", "Beneficial owners (5% or more)"];
  if (t === "Trust") return ["Letters of authority", "Trust deed", "Trustees' resolution authorising the sale", "Trustees' IDs and proof of residence", "Beneficiaries and founder details"];
  if (t === "Deceased estate") return ["Letters of executorship (certified)", "Executor's ID", "Executor's proof of residence", ...(E.poa ? ["Special power of attorney and agent's ID"] : []), ...(E.spouse ? ["Surviving spouse's ID and consent"] : [])];
  const married = S.sellers.slice(0, ownerCount()).some(s => /^Married/.test(s.MaritalStatus));
  return ["Certified ID copy", "Proof of residence (≤ 3 months)", ...(married ? ["Marriage certificate / ANC"] : []), "Income tax number", ...(RENT() && RX().mtype === "Managing" ? ["Bank confirmation letter"] : [])];
}

/* ---------------- readiness ---------------- */
const owners = () => S.sellers.slice(0, ownerCount());
const signedAll = what => S.L.SigningMode === "Paper forms" ? false : owners().every((s, i) => S.X.sigs[what + (i + 1)]) && (what !== "mand" || S.X.sigs.agent);
const paperIn = k => S.L.SigningMode === "Paper forms" && !!(S.X.paper && S.X.paper[k]);
function checklist() {
  const l = S.L, X = S.X, here = l.SigningMode === "Seller with agent", rem = l.SigningMode === "Send link", s1 = S.sellers[0];
  const photos = (S.attached || []).filter(n => /^photo-/.test(n)).length + S.files.filter(f => /^photo-/.test(f.name)).length;
  return [
    [1, here ? "POPIA consent signed" : rem ? "Seller to sign POPIA consent via link" : "Signed POPIA form uploaded", here ? !!(s1.sigSaved || s1.sig) : paperIn("popia")],
    [2, "Seller names", owners().every(s => s.FirstNames && s.Surname)],
    [2, "Valid seller ID numbers", owners().every(s => !idCheck(s.IDNumber))],
    [2, "Seller contact", owners().every(s => s.Cell || s.Email)],
    [3, "Property address", !!(l.StreetNumber && l.StreetName && l.Suburb)],
    [3, "Erf or unit description", !!l.ErfNumber],
    [3, "Title deed number", !!X.p.deed],
    ...(RENT() ? [[4, "Monthly rent", rmoney().rent > 0], [4, "Mandate period", !!(RX().start && RX().end)], [4, "Occupation date", !!RX().avail], [4, "Water and electricity arrangement", !!(RX().water && RX().elec)]] : [[4, "Price", money().p > 0], [4, "Mandate start date", !!X.m.mdate]]),
    [5, "Bedrooms and bathrooms", !!(X.f.c.bed && X.f.c.bath)],
    [6, "Property photos", photos > 0],
    [6, "Marketing header and description", !!(X.hdr && X.desc)],
    ...(l.SigningMode === "Paper forms" && paperIn("disc") ? [] : [[7, "Disclosure answered in full", DISC.every((d, i) => X.d[i])], [7, "Owner certification on disclosure", !!X.dCert]]),
    [7, here ? "Disclosure signed" : rem ? "Seller to sign disclosure via link" : "Signed disclosure uploaded", here ? signedAll("disc") : paperIn("disc")],
    [8, "FICA documents received", ficaList().every(k => X.fica[k] === "in" || X.fica[k] === "na")],
    [9, here ? (RENT() ? "Landlord signature on the mandate" : "Seller initials and signature on the mandate") : rem ? "Seller to sign mandate via link" : "Signed mandate uploaded", here ? owners().every((s, i) => X.sigs["mand" + (i + 1)] && (RENT() || X.sigs["ini" + (i + 1)])) : paperIn("mand")],
    ...(l.SigningMode === "Paper forms" ? [] : [[9, RENT() ? "Agent signature on the mandate" : "Agent initials and signature on the mandate", !!(X.sigs.agent && (RENT() || X.sigs.iniagent))]]),
    ...(here ? [[9, "Signed mandate PDF filed", !!(X.signedDocs && X.signedDocs.mandate)]] : [])
  ];
}
function meter() {
  const c = checklist(), ok = c.filter(x => x[2]).length, pct = Math.round(100 * ok / c.length), miss = c.filter(x => !x[2]);
  return `<details class="meter-card"><summary><b>MOON pack ready</b><span class="pct">${pct}%</span><span class="bar"><i style="width:${pct}%"></i></span><span class="audit">${miss.length ? miss.length + " still needed · tap to see" : "Everything is in"}</span></summary>
    <ul class="miss">${miss.map(x => `<li><button type="button" data-go="${x[0]}">${esc(x[1])}</button></li>`).join("") || `<li class="ok">Ready for the Sales Administrator</li>`}</ul></details>`;
}
const stepMissing = () => new Set(checklist().filter(x => !x[2]).map(x => x[0]));

/* ---------------- signature pads for stations 7 and 9 ---------------- */
function pad(key, who, small) {
  const id = "sp" + key;
  const done = S.X.sigs[key];
  binders.push(() => {
    const cv = document.getElementById(id); if (!cv) return;
    const box = cv.parentElement, r = box.getBoundingClientRect(), dpr = window.devicePixelRatio || 1;
    cv.width = r.width * dpr; cv.height = r.height * dpr; const x = cv.getContext("2d"); x.scale(dpr, dpr); x.lineWidth = 2.4; x.lineCap = "round"; x.lineJoin = "round"; x.strokeStyle = "#0d1530";
    let on = false, drew = false; const p = e => { const b = cv.getBoundingClientRect(); return [e.clientX - b.left, e.clientY - b.top]; };
    cv.onpointerdown = e => { on = true; cv.setPointerCapture(e.pointerId); const [a, b] = p(e); x.beginPath(); x.moveTo(a, b); };
    cv.onpointermove = e => { if (!on) return; const [a, b] = p(e); x.lineTo(a, b); x.stroke(); drew = true; };
    cv.onpointerup = () => { if (!on) return; on = false; if (drew) { S.pendingSig = S.pendingSig || {}; S.pendingSig[key] = { url: cv.toDataURL("image/png"), at: new Date().toISOString(), who }; box.querySelector(".ph").textContent = "Signed · saves when you tap Save"; } };
    document.getElementById(id + "c").onclick = () => { x.clearRect(0, 0, cv.width, cv.height); if (S.pendingSig) delete S.pendingSig[key]; box.querySelector(".ph").textContent = "Sign here with a finger"; };
  });
  return `<div style="margin-top:14px"><b style="display:block;margin-bottom:6px">${esc(who)}</b>${done ? `<div class="note ok">Signed ${new Date(done.at).toLocaleString("en-ZA")}.</div>` : `<div class="sigbox${small ? " ini" : ""}"><canvas id="${id}"></canvas><span class="ph">${small ? "Initials here" : "Sign here with a finger"}</span></div><div class="row" style="margin-top:8px"><button type="button" class="btn" id="${id}c">Clear</button></div>`}</div>`;
}
function dataUrlFile(url, name) { const b = atob(url.split(",")[1]), a = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return new File([a], name, { type: "image/png" }); }
function queueSigs() {
  for (const [k, v] of Object.entries(S.pendingSig || {})) {
    const name = `sig-${k}-${Date.now()}.png`;
    S.files.push(dataUrlFile(v.url, name));
    S.X.sigs[k] = { at: v.at, file: name, who: v.who };
    S.sigImg = S.sigImg || {}; S.sigImg[k] = v.url;
  }
  S.pendingSig = {};
}
const ownerName = (s, i) => (s.FirstNames + " " + s.Surname).trim() || "Owner " + (i + 1);
const modeNote = what => S.L.SigningMode === "Send link" ? `<div class="note" style="margin-top:14px">The seller signs the ${what} from the link sent at the end. <b>Sending the link is being built next.</b></div>` : `<div class="note" style="margin-top:14px">The ${what} is signed on paper. Photograph the signed pages at <b>step 1 · Seller & consent</b>${paperIn(what === "mandate" ? "mand" : "disc") ? " (done ✓)" : ""}.</div>`;
const notReady = () => !S.lid ? (toast("Save the draft in ‘Before the visit’ first", 1), true) : false;
const saveStep = msg => async () => { if (notReady()) return false; queueSigs(); const ok = await saveListing(); if (ok) toast(savedMsg(msg)); return ok; };

/* ---- 3 Property ---- */
VIEW.property = () => {
  const l = S.L, p = S.X.p;
  if (!p.legal && l.ErfNumber && !p._legalDone) { p.legal = `Erf ${l.ErfNumber.replace(/^erf\s*/i, "")}, ${l.Suburb}${l.Town ? ", " + l.Town : ""}`; p._pre = { legal: 1 }; p._legalDone = true; }
  return `<h2>The property</h2><p class="lead">Your listing form's property section, in MOON's order. Check the legal description against the title deed or the property report.</p>
  ${regLookup()}${regNote()}
  <div class="grid">
    ${F(l, "StreetNumber", "Street number")}${F(l, "StreetName", "Street name", { change: streetChange })}
    ${streetTypeField()}<span></span>
    ${F(l, "Complex", "Estate or complex", { h: "if any" })}${F(l, "UnitNo", "Unit number", { h: "if any" })}
    ${suburbField()}${F(l, "Town", "Town", { opts: TOWNS })}
    ${F(p, "zone", "Zone", { opts: ["Residential", "Commercial", "Farm / agricultural"] })}
    ${F(l, "PropertyType", "Property type", { opts: PTYPES, change: () => intake() })}
    ${F(p, "own", "Ownership", { opts: ["Full title", "Sectional title", "Fractional"], change: () => intake() })}
    ${F(l, "ErfNumber", "Erf number")}${F(p, "deed", "Title deed number", { ph: "e.g. T41022/2015" })}
    ${p.own === "Sectional title" ? F(p, "scheme", "Scheme name") : ""}
    ${F(p, "legal", "Legal description", { full: 1, area: 1 })}
    ${F(p, "viewc", "Contact for viewings", { opts: ["Agent", "Seller"] })}
    ${F(p, "tenant", "Occupied by a tenant?", { opts: ["No", "Yes"], change: () => intake() })}
    ${p.tenant === "Yes" ? F(p, "tenantName", "Tenant name") + F(p, "tenantNo", "Tenant number", { type: "tel" }) : ""}
  </div>${isCommS() ? commBlock() : ""}`;
};
SAVE.property = async () => { if (isCommS() && RENT()) { const c = CX(), r = RX(); if (!num(r.rent) && cRent(c)) r.rent = String(cRent(c)); } return saveStep("Property saved")(); };

/* ---- 4 Mandate & price ---- */
const FEES = Object.assign({ keyDeposit: 1500, xpello: 250, inspIn: 250, inspOut: 250, inspMid: 250 }, C.rentFees || {});
const UTIL = ["", "Included in the rent", "Prepaid meter", "Billed as per the municipal account"];
const XPELLO = "Every lease concluded for the Premises is registered with Xpello SA (Pty) Ltd, a breach management and eviction solution, at R250.00 per month. This is compulsory. The monthly fee is charged to the tenant in terms of the lease and collected with the rent; it is not payable by the Landlord. Xpello services cannot be registered while the tenant is in default. Where Xpello acts, the Landlord will sign the power of attorney Xpello needs to manage the breach and eviction process on the Landlord's behalf.";
const RDECL = ["To Let board allowed", "Aware of FICA documents needed", "Property will be clean and in good order at occupation", "Keys, remotes and access cards available for the tenant", "Electrical COC / gas certificate available if needed", "Municipal account is up to date", "Building insurance is in place"];
function rentMandateView() {
  const r = RX(), c = rmoney(), man = r.mtype === "Managing", b = (S.sellers[0].Bank = S.sellers[0].Bank || {});
  const upd = () => { const c = rmoney(); [["r0", R(c.rent)], ["r1", R(c.proc)], ["r2", R(c.procInc)], ["r3", R(c.mgmt)], ["r4", R(c.nett)]].forEach(([i, v]) => { const e = document.getElementById(i); if (e) e.textContent = v; }); };
  binders.push(() => document.querySelectorAll("[data-rdecl]").forEach(el => el.onchange = () => { r.decl[el.dataset.rdecl] = el.checked; }));
  if (!r.deposit && r.rent) r.deposit = r.rent;
  return `<h2>Mandate and rent</h2><p class="lead">Office terms fill in: procurement fee one month's rent, management 10% of the rent, both plus VAT. Change them only if agreed with the principal.</p>
  <div class="seg">${[["Procurement", "Procurement (once-off)", "Find and place a tenant · fee: one month's rent"], ["Managing", "Managing", "Place the tenant and manage the lease · 10% of rent monthly"]].map(([k, a, h]) => `<button type="button" data-rmt="${k}" aria-pressed="${r.mtype === k}"><b>${a}</b><span>${h}</span></button>`).join("")}</div>
  <div class="grid" style="margin-top:14px">
    ${F(r, "rent", "Monthly rent (R)", { num: 1, ph: "e.g. 8500", on: upd, change: () => { if (!r.deposit || r.deposit === r._dep) { r.deposit = r._dep = r.rent; intake(); } } })}
    ${F(r, "deposit", "Deposit (R)", { num: 1, h: "usually one month's rent or more" })}
    ${F(r, "avail", "Available for occupation from", { type: "date" })}
    ${F(r, "lease", "Lease period (months)", { opts: ["6", "12", "24", "36", "Month to month"] })}
    ${F(r, "start", "Mandate from", { type: "date" })}${F(r, "end", "Mandate to", { type: "date" })}
    ${F(r, "payday", "Payment date (each month)", { opts: ["1st", "7th", "15th"] })}
    ${F(r, "penaltyM", "Penalty if the tenant cancels the lease early", { opts: ["1", "1.5", "2"], h: "months' rent, depends on where in the lease term" })}
    ${man ? F(r, "mgmt", "Management commission %", { opts: ["10", "9", "8", "12"], h: "of monthly rent, plus VAT", change: upd }) : ""}
    ${F(r, "adminFee", "Tenant's administration fee", { full: 1 })}
    ${F(r, "pets", "Pets", { opts: ["Ask the landlord", "Allowed", "Not allowed"] })}
    ${F(r, "approached", "Did we approach the landlord first?", { opts: ["No", "Yes"], h: "CPA: 5-day cooling-off if Yes" })}
    ${F(r, "water", "Water", { opts: UTIL })}${F(r, "elec", "Electricity", { opts: UTIL })}
    ${F(S.X.m, "vat", "Landlord is a VAT vendor", { opts: ["No", "Yes"], change: () => intake() })}${S.X.m.vat === "Yes" ? F(S.X.m, "vatno", "VAT number") : ""}
    ${F(r, "postal", "Landlord's postal address", { full: 1, h: "leave blank if the same as physical" })}
  </div>
  ${man ? `<h3 style="margin:18px 0 8px">Managing: levies, rates and payout</h3><div class="grid">
    ${F(r, "levyAgent", "Managing agent (levies)", { h: "if sectional title / estate" })}${F(r, "levyValue", "Levy per month (R)", { num: 1 })}
    ${F(r, "ratesSettle", "We pay the rates for the owner?", { opts: ["No", "Yes"] })}${F(r, "muni", "Municipal account number")}${F(r, "ratesValue", "Rates per month (R)", { num: 1 })}
    ${F(r, "payprop", "Keep landlord funds in PayProp?", { opts: ["No", "Yes"], change: () => intake() })}${r.payprop === "Yes" ? F(r, "paypropAmt", "Amount to keep (R)", { num: 1 }) : ""}
  </div>
  <h3 style="margin:18px 0 8px">Landlord's bank account <span class="audit">private · admins and you only</span></h3><div class="grid">
    ${F(b, "holder", "Account holder")}${F(b, "bank", "Bank", { opts: ["", "Absa", "Capitec", "FNB", "Nedbank", "Standard Bank", "Investec", "African Bank", "TymeBank", "Discovery Bank", "Other"] })}
    ${F(b, "branch", "Branch")}${F(b, "code", "Branch code", { num: 1 })}${F(b, "acc", "Account number", { num: 1 })}
  </div>` : ""}
  ${F(r, "notes", "Notes on the mandate", { full: 1, area: 1, h: "special arrangements, printed in 1.14 of the procurement mandate" })}
  <div class="calc"><div><small>Monthly rent</small><b id="r0">${R(c.rent)}</b></div><div><small>Procurement fee excl. VAT</small><b id="r1">${R(c.proc)}</b></div><div><small>Incl. VAT</small><b id="r2">${R(c.procInc)}</b></div>${man ? `<div><small>Management excl. VAT</small><b id="r3">${R(c.mgmt)}</b></div><div><small>Landlord gets monthly</small><b id="r4">${R(c.nett)}</b></div>` : ""}</div>
  <p class="audit">${man ? "Landlord gets = rent − management commission − VAT on it, before levies, rates and inspection fees." : "The procurement fee is due within 30 days of placing the tenant."}</p>
  <h3 style="margin:18px 0 8px">Landlord confirms</h3><div class="chips">${RDECL.map(k => `<label class="chip"><input type="checkbox" data-rdecl="${esc(k)}" ${r.decl[k] ? "checked" : ""}>${esc(k)}</label>`).join("")}</div>`;
}
VIEW.mandate = () => {
  if (RENT()) { binders.push(() => document.querySelectorAll("[data-rmt]").forEach(b => b.onclick = () => { RX().mtype = b.dataset.rmt; S.dirty = true; intake(); })); return rentMandateView(); }
  const m = S.X.m, c = money();
  const upd = () => { const c = money(); [["c0", R(c.p)], ["c1", R(c.ex)], ["c2", R(c.vat)], ["c3", R(c.nett)], ["c4", fmtD(expiry())]].forEach(([i, v]) => { const e = document.getElementById(i); if (e) e.textContent = v; }); };
  binders.push(() => {
    document.querySelectorAll("[data-decl]").forEach(el => el.onchange = () => { m.decl[el.dataset.decl] = el.checked; });
    const r5 = $("#r5"); if (r5) r5.onchange = () => { m.round5 = r5.checked; upd(); };
  });
  return `<h2>Mandate and price</h2><p class="lead">Office terms fill in: commission plus VAT, 90 days. Change them only if agreed with the principal.</p>
  <div class="grid">
    ${F(m, "mtype", "Mandate", { opts: ["Sole and exclusive", "Open"] })}
    ${F(m, "mdate", "Mandate start", { type: "date", on: upd })}
    ${F(m, "pmode", "Price given as", { opts: ["Selling price", "Nett to seller"], change: () => intake() })}
    ${m.pmode === "Nett to seller" ? F(m, "nett", "Nett to seller (R)", { num: 1, ph: "e.g. 1500000", on: upd, after: `<label class="chip" style="margin-top:6px;font-weight:400"><input type="checkbox" id="r5" ${m.round5 ? "checked" : ""}>Round the selling price to the nearest R5 000</label>` }) : F(m, "price", "Selling price (R)", { num: 1, ph: "e.g. 1650000", on: upd })}
    ${F(m, "comm", "Commission %", { opts: COMMS, h: "plus VAT", change: upd })}
    ${F(m, "ref", "Seller referral: who referred this seller?", { h: "agent or office, if any" })}${m.ref ? F(m, "refPct", "Their referral share (% of the total commission)", { num: 1, ph: "10", h: "office rule: 10% in the office, 20% another office" }) : ""}
    ${F(m, "levy", "Levies per month (R)", { num: 1 })}${F(m, "rates", "Rates and taxes per month (R)", { num: 1 })}
    ${F(m, "bank", "Bond bank", { opts: BANKS, change: () => intake() })}${m.bank && m.bank !== "No bond" ? F(S.sellers[0], "BondAccount", "Bond account number", { num: 1, h: "for the cancellation figures · private" }) : ""}
    ${F(m, "atty", "Transferring attorney", { h: "appointed by the seller" })}
    ${F(m, "vat", "Seller is a VAT vendor", { opts: ["No", "Yes"], change: () => intake() })}${m.vat === "Yes" ? F(m, "vatno", "VAT number") : ""}
    ${F(m, "cpa", "Consumer Protection Act", { opts: ["Ordinary sale", "Seller sells property as a business (CPA applies)"] })}
    ${F(m, "saletype", "Sale type", { opts: ["Standard", "Auction", "Private treaty", "Deceased estate"] })}
    ${F(m, "distressed", "Distressed sale", { opts: ["None", "Short sale", "Sequestration", "Liquidation"] })}
  </div>
  <div class="calc"><div><small>Selling price</small><b id="c0">${R(c.p)}</b></div><div><small>Commission excl. VAT</small><b id="c1">${R(c.ex)}</b></div><div><small>VAT 15%</small><b id="c2">${R(c.vat)}</b></div><div><small>Nett to seller</small><b id="c3">${R(c.nett)}</b></div><div><small>Mandate expires</small><b id="c4">${fmtD(expiry())}</b></div></div>
  <p class="audit">Nett to seller = selling price − commission − VAT on the commission. The seller may cancel on 20 business days' written notice.</p>
  <h3 style="margin:18px 0 8px">Seller confirms</h3><div class="chips">${DECL.map(k => `<label class="chip"><input type="checkbox" data-decl="${esc(k)}" ${m.decl[k] ? "checked" : ""}>${esc(k)}</label>`).join("")}</div>`;
};
SAVE.mandate = async () => { if (RENT()) { if (!rmoney().rent) { toast("Fill in the monthly rent", 1); return false; } return saveStep("Mandate and rent saved")(); } if (!money().p) { toast("Fill in the price", 1); return false; } return saveStep("Mandate and price saved")(); };

/* ---- 5 Features ---- */
VIEW.features = () => {
  const f = moonFeatures(); if (!f.c.landUnit) f.c.landUnit = "m²";
  binders.push(() => {
    document.querySelectorAll("[data-feat]").forEach(el => el.onchange = () => { f.x[el.dataset.feat] = el.checked; });
    const add = () => { const i = $("#cfeat"), v = i.value.trim(); if (!v) return; if (!f.custom.some(x => x.toLowerCase() === v.toLowerCase())) f.custom.push(v); S.dirty = true; intake(); setTimeout(() => { const n = $("#cfeat"); n && n.focus(); }, 50); };
    $("#cfadd").onclick = add; $("#cfeat").onkeydown = e => { if (e.key === "Enter") { e.preventDefault(); add(); } };
    document.querySelectorAll("[data-cfx]").forEach(b => b.onclick = () => { f.custom.splice(+b.dataset.cfx, 1); S.dirty = true; intake(); });
  });
  return `<h2>Features</h2><p class="lead">Exactly as MOON section 6: same order and names, so the Sales and Rental Administrators tick straight across.</p>
  <div class="grid two">${COUNTS.map(([k, l]) => F(f.c, k, l, { num: 1 })).join("")}${F(f.c, "landUnit", "Land Area Unit", { opts: ["m²", "ha"] })}${F(f.c, "roof", "Roof Type", { ph: "e.g. Tile, IBR, Thatch" })}</div>
  ${FGROUPS.map(([g, list]) => `<h3 style="margin:18px 0 8px">${esc(g)}</h3><div class="chips">${list.map(k => `<label class="chip"><input type="checkbox" data-feat="${esc(k)}" ${f.x[k] ? "checked" : ""}>${esc(k)}</label>`).join("")}</div>`).join("")}
  <h3 style="margin:18px 0 8px">Custom features</h3>
  <div class="row"><input id="cfeat" placeholder="e.g. Wine cellar" autocomplete="off" style="flex:1"><button type="button" class="btn acc" id="cfadd">+ Add</button></div>
  <div class="chips" style="margin-top:10px">${f.custom.map((c, i) => `<span class="chip on">${esc(c)} <button type="button" class="linkb" data-cfx="${i}" aria-label="Remove ${esc(c)}">✕</button></span>`).join("") || `<span class="audit">None added.</span>`}</div>`;
};
SAVE.features = saveStep("Features saved");

/* ---- 6 Photos & description ---- */
function shrink(file, i) {
  return new Promise(res => {
    const img = new Image(); img.onload = () => {
      const k = Math.min(1, 1920 / Math.max(img.width, img.height)), c = document.createElement("canvas");
      c.width = Math.round(img.width * k); c.height = Math.round(img.height * k); c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
      c.toBlob(b => res(new File([b], `photo-${Date.now()}-${String(i).padStart(2, "0")}.jpg`, { type: "image/jpeg" })), "image/jpeg", .85);
      URL.revokeObjectURL(img.src);
    }; img.onerror = () => res(null); img.src = URL.createObjectURL(file);
  });
}
const srcCache = new Map();
const isPhoto = n => /^photo-/.test(n);
function photoOrder(names) { const o = (S.X.photoOrder || []).filter(n => names.includes(n)); return [...o, ...names.filter(n => !o.includes(n)).sort()]; }
let thumbNames = [];
async function thumbs(edit) {
  const box = $("#thumbs"); if (!box) return;
  const pend = S.files.filter(f => isPhoto(f.name));
  pend.forEach(f => { if (!srcCache.has(f.name)) srcCache.set(f.name, URL.createObjectURL(f)); });
  let saved = (S.attached || []).filter(isPhoto);
  if (!PREVIEW && S.id && navigator.onLine) {
    const a = (await DB.attachUrls("Listings", S.id).catch(() => [])).filter(x => isPhoto(x.name));
    saved = a.map(x => x.name);
    const t = await token();
    await Promise.all(a.filter(x => !srcCache.has(x.name)).map(async x => { try { const r = await fetch(C.site + `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(x.url.replace(/'/g, "''"))}')/$value`, { headers: { Authorization: "Bearer " + t } }); srcCache.set(x.name, URL.createObjectURL(await r.blob())); } catch (e) {} }));
  }
  thumbNames = photoOrder([...new Set([...saved, ...pend.map(f => f.name)])]);
  drawThumbs(edit);
}
function drawThumbs(edit) {
  const box = $("#thumbs"); if (!box) return;
  const names = thumbNames, isPend = n => S.files.some(f => f.name === n);
  box.innerHTML = names.length ? names.map((n, i) => `<figure><img src="${srcCache.get(n) || ""}" alt="Photo ${i + 1}"><span class="pn">${i + 1}</span>${i === 0 ? "<figcaption>Cover</figcaption>" : isPend(n) ? "<figcaption>not saved yet</figcaption>" : ""}${edit ? `<div class="pctl"><button type="button" data-mv="${i}" data-d="-1" ${i ? "" : "disabled"} aria-label="Move photo ${i + 1} earlier">◀</button><button type="button" data-cover="${i}" ${i ? "" : "disabled"} aria-label="Make photo ${i + 1} the cover">1st</button><button type="button" data-mv="${i}" data-d="1" ${i < names.length - 1 ? "" : "disabled"} aria-label="Move photo ${i + 1} later">▶</button><button type="button" data-del="${i}" aria-label="Remove photo ${i + 1}">✕</button></div>` : ""}</figure>`).join("") : `<p class="audit">No photos yet.</p>`;
  if (!edit) return;
  const setOrder = arr => { thumbNames = arr; S.X.photoOrder = arr.slice(); S.dirty = true; drawThumbs(true); };
  box.querySelectorAll("[data-mv]").forEach(b => b.onclick = () => { const i = +b.dataset.mv, j = i + +b.dataset.d, a = thumbNames.slice(); [a[i], a[j]] = [a[j], a[i]]; setOrder(a); });
  box.querySelectorAll("[data-cover]").forEach(b => b.onclick = () => { const i = +b.dataset.cover, a = thumbNames.slice(); a.unshift(a.splice(i, 1)[0]); setOrder(a); });
  box.querySelectorAll("[data-del]").forEach(b => b.onclick = async () => {
    const n = thumbNames[+b.dataset.del]; if (!confirm(`Remove photo ${+b.dataset.del + 1}?`)) return;
    if (S.files.some(f => f.name === n)) S.files = S.files.filter(f => f.name !== n);
    else { if (!navigator.onLine) return toast("Removing a saved photo needs signal", 1); try { if (!PREVIEW) await sp(L("Listings") + `/items(${S.id})/AttachmentFiles/getByFileName('${encodeURIComponent(n.replace(/'/g, "''"))}')/recycleObject`, { method: "POST" }); S.attached = (S.attached || []).filter(x => x !== n); } catch (e) { return toast("Could not remove it: " + e.message.slice(0, 80), 1); } }
    setOrder(thumbNames.filter(x => x !== n)); toast("Photo removed");
  });
}
VIEW.media = () => {
  binders.push(() => {
    $("#ph").addEventListener("change", async e => {
      toast("Preparing photos…");
      const fs = [...e.target.files]; let n = S.files.length;
      for (const f of fs) { const s = await shrink(f, n++); if (s) S.files.push(s); }
      S.dirty = true; thumbs(true); toast(fs.length + " photo" + (fs.length > 1 ? "s" : "") + " added. Tap Save to upload.");
    });
    thumbs(true);
  });
  return `<h2>Photos and description</h2><p class="lead">MOON sections 7 and 11. Take the photos at the listing. The first photo is the portal cover image.</p>
  <label class="f">Photos <span class="h">take new ones or choose from the gallery</span><input id="ph" type="file" accept="image/*" multiple></label>
  <p class="audit" style="margin:10px 0 6px">Put the photos in the order they must appear on the web: ◀ ▶ moves a photo, <b>1st</b> makes it the cover, ✕ removes it. Tap Save to keep the order.</p>
  <div class="thumbs" id="thumbs"><p class="audit">Loading…</p></div>
  <div class="grid" style="margin-top:16px">${F(S.X, "hdr", "Marketing header", { full: 1, ph: "e.g. Family home with pool, walking distance to schools" })}${F(S.X, "desc", "Property description", { full: 1, area: 1 })}</div>`;
};
SAVE.media = async () => { if (notReady()) return false; const n = S.files.filter(f => /^photo-/.test(f.name)).length; if (n) toast(`Saving ${n} photo${n > 1 ? "s" : ""}…`); const ok = await saveListing(); if (ok) toast(savedMsg("Photos and description saved")); return ok; };

/* ---- 7 Disclosure ---- */
const LAND_KEEP = [7]; // questions that still apply to vacant land: boundary disputes, encroachments, encumbrances
VIEW.disclosure = () => {
  const X = S.X, here = S.L.SigningMode === "Seller with agent";
  if (X.dLand === undefined && S.L.PropertyType === "Vacant land") X.dLand = true;
  const land = !!X.dLand;
  if (land) DISC.forEach((d, i) => { if (!LAND_KEEP.includes(i)) X.d[i] = "na"; });
  binders.push(() => {
    document.querySelectorAll("[data-d]").forEach(el => el.onchange = () => { X.d[el.dataset.d] = el.value; });
    document.querySelectorAll("[data-dx]").forEach(el => el.onchange = () => {
      X[el.dataset.dx] = el.checked;
      if (el.dataset.dx === "dLand" && !el.checked) DISC.forEach((d, i) => { if (!LAND_KEEP.includes(i) && X.d[i] === "na") delete X.d[i]; });
      if (el.dataset.dx === "dOther" || el.dataset.dx === "dLand") intake();
    });
  });
  return `<h2>Mandatory disclosure (Annexure A)</h2><p class="lead">The PPRA immovable property condition report (section 67, regulation 36). The seller answers each statement; it is given to every buyer before an offer.</p>
  <label class="chip land" style="margin-bottom:12px"><input type="checkbox" data-dx="dLand" ${land ? "checked" : ""}><b>Vacant land</b>&nbsp;· questions about buildings are marked N/A</label>
  <div class="disc">${DISC.map((d, i) => { const off = land && !LAND_KEEP.includes(i); return `<div class="q ${off ? "off" : ""}"><p>${esc(d)}</p><div class="yn">${[["yes", "Yes"], ["no", "No"], ["na", "N/A"]].map(([v, l]) => `<label><input type="radio" name="d${i}" data-d="${i}" value="${v}" ${X.d[i] === v ? "checked" : ""} ${off ? "disabled" : ""}>${l}</label>`).join("")}</div></div>`; }).join("")}</div>
  <div class="grid" style="margin-top:14px">${F(X, "dNotes", "Additional information: explain every Yes", { full: 1, area: 1 })}</div>
  <div class="chips" style="margin-top:12px"><label class="chip"><input type="checkbox" data-dx="dCert" ${X.dCert ? "checked" : ""}>Owner certifies this is true and correct to the best of their knowledge</label><label class="chip"><input type="checkbox" data-dx="dOther" ${X.dOther ? "checked" : ""}>Information supplied by someone other than the owner</label></div>
  ${X.dOther ? `<div class="grid" style="margin-top:10px">${F(X, "dBy", "Name of the person supplying it", { h: "must be authorised by the owner" })}</div>` : ""}
  ${here ? owners().map((s, i) => pad("disc" + (i + 1), ownerName(s, i) + " signs the disclosure")).join("") : modeNote("disclosure")}`;
};
SAVE.disclosure = async () => {
  if (notReady()) return false; queueSigs();
  if (canAnnex() && S.X.signedDocs && S.X.signedDocs.mandate && !S.X.signedDocs.annex) { try { await fileDoc("annex"); } catch (e) { console.error(e); } }
  const ok = await saveListing(); if (ok) toast(savedMsg("Disclosure saved")); return ok;
};

/* ---- 8 FICA ---- */
VIEW.fica = () => {
  const X = S.X, list = ficaList(), n = ownerCount();
  list.forEach(k => { if (!X.fica[k]) X.fica[k] = "wait"; });
  X.ficaPages = X.ficaPages || {}; X.ficaSeen = X.ficaSeen || {};
  S.ficaOwner = Math.min(S.ficaOwner || 1, n);
  const key = k => k + "|" + S.ficaOwner;
  binders.push(() => {
    document.querySelectorAll("[data-fica]").forEach(el => el.onchange = () => { X.fica[el.dataset.fica] = el.value; });
    document.querySelectorAll("[data-seen]").forEach(el => el.onchange = () => { X.ficaSeen[key(el.dataset.seen)] = el.checked; });
    const fo = $("#fowner"); if (fo) fo.onchange = () => { S.ficaOwner = +fo.value; intake(); };
    document.querySelectorAll("[data-fphoto]").forEach(inp => inp.onchange = async () => {
      const doc = inp.dataset.fphoto, files = [...inp.files]; if (!files.length) return;
      toast("Preparing " + files.length + " page" + (files.length > 1 ? "s" : "") + "…");
      S.ficaFiles = S.ficaFiles || [];
      let i = 0;
      for (const f of files) {
        const slug = doc.replace(/[^\w]+/g, "-").slice(0, 30).toLowerCase();
        const name = `fica-${slug}-${Date.now()}-${i++}`;
        let out = null;
        if (/^image\//.test(f.type)) { const sh = await shrink(f, i); if (sh) out = new File([sh], name + ".jpg", { type: "image/jpeg" }); }
        else out = new File([f], name + (f.name.match(/\.\w+$/) || [".pdf"])[0], { type: f.type });
        if (out) S.ficaFiles.push({ owner: S.ficaOwner, doc, file: out });
      }
      X.ficaPages[key(doc)] = (X.ficaPages[key(doc)] || 0) + files.length;
      X.fica[doc] = "in"; X.ficaSeen[key(doc)] = true; S.dirty = true;
      toast("Added. Tap Save to file it securely."); intake();
    });
  });
  const pend = d => (S.ficaFiles || []).filter(f => f.doc === d && f.owner === S.ficaOwner).length;
  return `<h2>FICA</h2><p class="lead">Take a photo of each original document while you're with the seller. Photos are filed with the seller's private record, never with the listing.</p>
  ${n > 1 ? `<label class="f" style="max-width:320px;margin-bottom:12px">Documents for<select id="fowner">${owners().map((s, i) => `<option value="${i + 1}" ${i + 1 === S.ficaOwner ? "selected" : ""}>${esc(ownerName(s, i))}</option>`).join("")}</select></label>` : ""}
  <div class="disc">${list.map(k => { const pages = X.ficaPages[key(k)] || 0, p = pend(k); return `<div class="q"><p><b>${esc(k)}</b></p>
    <div class="row">
      <label class="btn cam">📷 ${pages ? "Add page" : "Take photo"}<input type="file" accept="image/*,application/pdf" multiple data-fphoto="${esc(k)}" hidden></label>
      <select data-fica="${esc(k)}" aria-label="${esc(k)} status" style="flex:1;min-width:140px">${[["in", "Received"], ["wait", "Outstanding"], ["na", "Not applicable"]].map(([a, b]) => `<option value="${a}" ${X.fica[k] === a ? "selected" : ""}>${b}</option>`).join("")}</select>
    </div>
    ${pages ? `<p class="okt" style="margin:8px 0 0">✓ ${pages} page${pages > 1 ? "s" : ""}${p ? ` · ${p} not sent yet` : " · filed"}</p>` : ""}
    <label class="chip" style="margin-top:8px;font-size:14px"><input type="checkbox" data-seen="${esc(k)}" ${X.ficaSeen[key(k)] ? "checked" : ""}>I saw the original document</label>
  </div>`; }).join("")}</div>
  <div class="note" style="margin-top:14px">Make sure every page is sharp and the whole document is in the photo. The secure upload link for the seller's own phone, and reminders for anything outstanding, come next.</div>`;
};
SAVE.fica = saveStep("FICA status saved");

/* ---- 9 Sign mandate ---- */
VIEW.sign = () => {
  if (RENT()) return rentSignView();
  const c = money(), m = S.X.m, here = S.L.SigningMode === "Seller with agent", sole = m.mtype !== "Open", X = S.X;
  if (!X.signPlace) X.signPlace = S.L.Town || "Rustenburg";
  if (!X.agentCell) X.agentCell = localStorage.getItem("agentCell") || "";
  const rows = [["Seller", owners().map(ownerName).join(", ")], ["Property", `${title()}, ${S.L.Suburb}${S.L.ErfNumber ? " (" + S.L.ErfNumber + ")" : ""}`], ["Mandate", `${m.mtype}, ${fmtD(m.mdate)}${sole ? " to " + fmtD(expiry()) : ""}`], ["Selling price", R(c.p)], ["Commission", `${m.comm}% + VAT = ${R(c.inc)} incl. VAT`], ["Nett to seller", R(c.nett)], ["Agent", S.agentName || me.name]];
  const sd = X.signedDocs || {};
  binders.push(() => {
    $("#showM").onclick = () => showDoc("mandate", true);
    const a = $("#dlM"); if (a) a.onclick = () => showDoc("mandate");
    const b = $("#dlA"); if (b) b.onclick = () => showDoc("annex");
  });
  return `<h2>Sign the mandate</h2><p class="lead">Show the seller the full ${sole ? "sole and exclusive" : "open"} mandate, filled in with this listing. Then the seller and you initial and sign below.</p>
  <table class="kv"><tbody>${rows.map(([a, b]) => `<tr><th>${esc(a)}</th><td>${esc(b)}</td></tr>`).join("")}</tbody></table>
  <div class="grid" style="margin-top:14px">${F(X, "agentCell", "Your cell number", { type: "tel", h: "printed on the mandate", on: el => localStorage.setItem("agentCell", el.value) })}${F(X, "signPlace", "Signed at", { h: "town or place" })}</div>
  <button type="button" class="btn wide" id="showM" style="margin-top:14px">📄 Show the mandate to the seller</button>
  ${sd.mandate ? `<div class="note ok" style="margin-top:12px"><b>Signed mandate filed</b> ${new Date(sd.mandate.at).toLocaleString("en-ZA")}. <button type="button" class="linkb" id="dlM">Open it</button>${sd.annex ? ` · <button type="button" class="linkb" id="dlA">Open the signed disclosure</button>` : ""}</div>` : ""}
  ${here ? owners().map((s, i) => pad("ini" + (i + 1), ownerName(s, i) + ": initials" + (sole ? " (page 1)" : ""), true) + pad("mand" + (i + 1), ownerName(s, i) + " (seller): signature")).join("") : modeNote("mandate")}
  ${S.L.SigningMode !== "Paper forms" ? pad("iniagent", me.name + ": initials", true) + pad("agent", me.name + " (agent): signature") : ""}
  ${here && !sd.mandate ? `<p class="audit" style="margin-top:12px">When everyone has signed, tap Save. The app puts the initials and signatures on the mandate, adds a signing record, and files the signed PDF with the seller's private record.</p>` : ""}`;
};
function rentSignView() {
  const r = RX(), c = rmoney(), here = S.L.SigningMode === "Seller with agent", X = S.X, man = r.mtype === "Managing", sd = X.signedDocs || {};
  if (!X.agentCell) X.agentCell = localStorage.getItem("agentCell") || "";
  const rows = [["Landlord", owners().map(ownerName).join(", ")], ["Property", `${title()}, ${S.L.Suburb}`], ["Mandate", `${man ? "Managing" : "Procurement"}, ${fmtD(r.start)} to ${fmtD(r.end)}`], ["Monthly rent", R(c.rent)], [man ? "Management" : "Procurement fee", man ? `${r.mgmt}% + VAT = ${R(c.mgmtInc)} a month` : `${R(c.proc)} + VAT = ${R(c.procInc)}`], ...(man ? [["Landlord gets monthly", R(c.nett)]] : []), ["Agent", S.agentName || me.name]];
  binders.push(() => { $("#showM").onclick = () => showDoc("mandate", true); const a = $("#dlM"); if (a) a.onclick = () => showDoc("mandate"); const b = $("#dlA"); if (b) b.onclick = () => showDoc("annex"); });
  return `<h2>Sign the mandate</h2><p class="lead">Show the landlord the full PayProp ${man ? "managing" : "procurement"} mandate, filled in with this listing. Then the landlord and you sign below.</p>
  <table class="kv"><tbody>${rows.map(([a, b]) => `<tr><th>${esc(a)}</th><td>${esc(b)}</td></tr>`).join("")}</tbody></table>
  <button type="button" class="btn wide" id="showM" style="margin-top:14px">📄 Show the mandate to the landlord</button>
  ${sd.mandate ? `<div class="note ok" style="margin-top:12px"><b>Signed mandate filed</b> ${new Date(sd.mandate.at).toLocaleString("en-ZA")}. <button type="button" class="linkb" id="dlM">Open it</button>${sd.annex ? ` · <button type="button" class="linkb" id="dlA">Open the signed disclosure</button>` : ""}</div>` : ""}
  ${here ? owners().map((s, i) => pad("mand" + (i + 1), ownerName(s, i) + " (landlord): signature")).join("") : modeNote("mandate")}
  ${S.L.SigningMode !== "Paper forms" ? pad("agent", me.name + " (agent): signature") : ""}
  ${here && !sd.mandate ? `<p class="audit" style="margin-top:12px">When everyone has signed, tap Save. The app fills in the mandate, adds the signatures, the signing dates and a signing record, and files the signed PDF with the landlord's private record.</p>` : ""}`;
}
const allMandSigs = () => owners().every((s, i) => S.X.sigs["mand" + (i + 1)] && (RENT() || S.X.sigs["ini" + (i + 1)])) && S.X.sigs.agent && (RENT() || S.X.sigs.iniagent);
SAVE.sign = async () => {
  if (notReady()) return false;
  queueSigs();
  if (S.L.SigningMode === "Seller with agent") {
    try {
      if (allMandSigs() && !(S.X.signedDocs && S.X.signedDocs.mandate)) { toast("Putting the signatures on the mandate…"); await fileDoc("mandate"); }
      if (canAnnex() && !(S.X.signedDocs && S.X.signedDocs.annex)) await fileDoc("annex");
    } catch (e) { console.error(e); toast("Could not create the signed PDF: " + e.message.slice(0, 90), 1); }
  }
  const ok = await saveListing();
  if (ok) toast(savedMsg(S.X.signedDocs && S.X.signedDocs.mandate ? "Signed mandate filed" : "Signatures saved"));
  return ok;
};

/* ---------------- signed PDFs: mandate and disclosure (Annexure A) ---------------- */
const canAnnex = () => S.L.SigningMode === "Seller with agent" && signedAll("disc") && DISC.every((d, i) => S.X.d[i]) && S.X.sigs.agent;
const longDate = d => new Date(d).toLocaleDateString("en-ZA", { day: "numeric", month: "long", year: "numeric" });
const hhmm = d => { const x = new Date(d); return String(x.getHours()).padStart(2, "0") + "h" + String(x.getMinutes()).padStart(2, "0"); };
const stamp = d => new Date(d).toLocaleString("en-ZA", { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit", second: "2-digit" });
const propLine = () => { const l = S.L, p = S.X.p; return [[title(), l.Suburb, l.Town].filter(Boolean).join(", "), p.legal || l.ErfNumber, p.deed].filter(Boolean).join(" · "); };
function docVals(kind) {
  const l = S.L, m = S.X.m, c = money(), t = l.SellerType, o = owners();
  if (kind === "annex") {
    const who = t === "Individual" ? o.map(s => `${ownerName(s, 0)}${s.IDNumber ? " (" + s.IDNumber + ")" : ""}`).join(", ") : t === "Deceased estate" ? `Estate late ${S.X.est.dec}, represented by ${S.X.est.exec} (executor)` : `${S.X.jur.name}, represented by ${S.X.jur.sign || ownerName(o[0], 0)}`;
    const p = S.X.p;
    return { deeds: [p.legal || S.L.ErfNumber, p.deed && "Title deed " + p.deed].filter(Boolean).join(" · "), property: [title(), S.L.Suburb, S.L.Town].filter(Boolean).join(", "), sellers: who, notes: S.X.dNotes || "", dby: S.X.dOther ? S.X.dBy : "" };
  }
  const v = { agent_name: S.agentName || me.name, agent_cell: S.X.agentCell || "", property: propLine(), price: R(c.p), comm_pct: m.comm + "% + VAT", comm_ex: R(c.ex), comm_vat: R(c.vat), comm_inc: R(c.inc), nett: R(c.nett) };
  if (kind === "sole") Object.assign(v, { start: fmtD(m.mdate), expiry: fmtD(expiry()), atty: m.atty || "", cpa: /CPA applies/.test(m.cpa) ? "Yes" : "No" });
  if (t === "Individual") o.slice(0, 2).forEach((s, i) => { const n = i + 1; Object.assign(v, { [`s${n}_name`]: `${s.SellerTitle} ${s.FirstNames} ${s.Surname}`.trim(), [`s${n}_id`]: s.IDNumber, [`s${n}_cell`]: s.Cell, [`s${n}_email`]: s.Email }); });
  else if (t === "Deceased estate") { const E = S.X.est; Object.assign(v, { co_name: "Estate late " + E.dec, co_reg: E.estno ? "Estate no. " + E.estno : "", co_signatory: E.exec, co_capacity: "Executor", co_resolution: E.letters ? "Letters: " + E.letters : "", co_cell: (o[0] || {}).Cell || "" }); }
  else { const J = S.X.jur; Object.assign(v, { co_name: J.name, co_reg: J.reg, co_vat: m.vat === "Yes" ? m.vatno : "", co_signatory: J.sign || ownerName(o[0], 0), co_capacity: t === "Trust" ? "Trustee" : "Director / Member", co_cell: (o[0] || {}).Cell || "" }); }
  return v;
}
async function attBlob(list, id, name) {
  if (PREVIEW || !id || !navigator.onLine) return null;
  const a = (await DB.attachUrls(list, id)).find(x => x.name === name); if (!a) return null;
  const r = await fetch(C.site + `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(a.url.replace(/'/g, "''"))}')/$value`, { headers: { Authorization: "Bearer " + await token() } });
  return r.ok ? r.blob() : null;
}
async function sigPng(k) {
  const g = S.X.sigs[k]; let blob = null;
  const url = (S.sigImg || {})[k];
  if (url) blob = dataUrlFile(url, k + ".png");
  if (!blob && g) blob = S.files.find(f => f.name === g.file) || await attBlob("Listings", S.id, g.file).catch(() => null);
  if (!blob) return null;
  const img = await createImageBitmap(blob), c = document.createElement("canvas"); c.width = img.width; c.height = img.height;
  const x = c.getContext("2d"); x.drawImage(img, 0, 0);
  const d = x.getImageData(0, 0, c.width, c.height).data; let x0 = c.width, y0 = c.height, x1 = -1, y1 = -1;
  for (let y = 0; y < c.height; y += 2) for (let i = 0; i < c.width; i += 2) if (d[(y * c.width + i) * 4 + 3] > 20) { if (i < x0) x0 = i; if (i > x1) x1 = i; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 < 0) return null;
  const p = 6; x0 = Math.max(0, x0 - p); y0 = Math.max(0, y0 - p); x1 = Math.min(c.width - 1, x1 + p); y1 = Math.min(c.height - 1, y1 + p);
  const o = document.createElement("canvas"); o.width = x1 - x0 + 1; o.height = y1 - y0 + 1; o.getContext("2d").drawImage(c, x0, y0, o.width, o.height, 0, 0, o.width, o.height);
  const b = await new Promise(r => o.toBlob(r, "image/png")); return new Uint8Array(await b.arrayBuffer());
}
const tenPenalty = () => { const r = RX(), pm = +(r.penaltyM || 1); return `${pm === 1 ? "One month's" : pm === 2 ? "Two months'" : "One and a half months'"} rent (${R(rmoney().rent * pm)}), depending on where in the lease term`; };
const ordinal = n => n + (["th", "st", "nd", "rd"][(n % 100 - 20) % 10] || ["th", "st", "nd", "rd"][n % 100] || "th");
function rentVals() {
  const r = RX(), o = owners(), t = S.L.SellerType, c = rmoney(), b = (S.sellers[0] || {}).Bank || {}, s1 = o[0] || {};
  const name = t === "Individual" ? o.map(s => `${s.FirstNames} ${s.Surname}`.trim()).join(" & ") : t === "Deceased estate" ? "Estate late " + S.X.est.dec : S.X.jur.name;
  const id = t === "Individual" ? o.map(s => s.IDNumber).filter(Boolean).join(" / ") : t === "Deceased estate" ? S.X.est.estno : S.X.jur.reg;
  const pm = +(r.penaltyM || 1);
  return { landlord: name, landlord_id: id, premises: [title(), S.L.Suburb, S.L.Town].filter(Boolean).join(", "), start: fmtD(r.start), end: fmtD(r.end), paydate: r.payday + " of each month",
    penalty: r.mtype === "Managing" ? "The management commission (excl. VAT) for the remaining period of the mandate" : (r.mandPenalty || "50% of the procurement fee – see Additional provisions"), proc_comm: `One month's rent: ${R(c.proc)}`, sales_comm: "7.5%", mgmt_comm: `${r.mgmt || 10}% of monthly rent`, admin_fee: r.adminFee,
    phys: s1.ResidentialAddress, postal: r.postal || s1.ResidentialAddress, contact: s1.Cell, contact2: s1.Cell, email: s1.Email, pp_contact: "014 592 1629", pp_email: C.team.office,
    levy_agent: r.levyAgent, levy_value: r.levyValue ? R(num(r.levyValue)) : "", muni: r.muni, rates_value: r.ratesValue ? R(num(r.ratesValue)) : "",
    bank_holder: b.holder, bank_name: b.bank, bank_branch: b.branch, bank_code: b.code, bank_acc: b.acc, payprop_amt: r.payprop === "Yes" && r.paypropAmt ? String(num(r.paypropAmt)).replace(/\B(?=(\d{3})+(?!\d))/g, " ") : "", notes: r.notes };
}
async function buildRental(unsigned) {
  const r = RX(), kind = r.mtype === "Managing" ? "rman" : "rproc", sg = S.X.sigs, o = owners();
  const base = await (await fetch(`mandate-${kind}.pdf`)).arrayBuffer();
  const yn = (k, v) => k + (v === "Yes" ? "_yes" : "_no");
  const marks = [...DISC.slice(0, 10).map((d, i) => S.X.d[i] ? `q${i}_${S.X.d[i]}` : null).filter(Boolean), yn("appr", r.approached), "xpello_yes", ...(kind === "rman" ? [yn("payprop", r.payprop), yn("rates", r.ratesSettle)] : [])];
  const c = rmoney(), extra = { rows: [["Available for occupation from", r.avail ? longDate(r.avail) : "To be confirmed"], ["Monthly rent", R(c.rent)], ["Deposit", R(c.deposit)], ["Lease period", r.lease + (/^\d+$/.test(r.lease) ? " months" : "")], ["Tenant cancels early", tenPenalty()], ["Water", r.water || "To be confirmed"], ["Electricity", r.elec || "To be confirmed"], ["Pets", r.pets]],
    clauses: [["Inspection fees (these replace the inspection fee table in the Schedule)", `An ingoing inspection and an outgoing inspection are done for every lease at R${FEES.inspIn}.00 each, payable by the tenant. A mid-term (interim) inspection costs R${FEES.inspMid}.00, payable by the Landlord${RX().mtype === "Managing" ? " and deducted from the rent collected" : ""}.`], ["Xpello (compulsory, billed to the tenant)", XPELLO], ...(RX().mtype === "Managing" ? [] : [["Early termination (procurement mandate)", "If the Landlord, or anyone on the Landlord's behalf, concludes a new or renewed lease privately with a tenant introduced by the Property Practitioner, or ends this mandate early in order to do so, the Landlord pays the Property Practitioner 50% of the procurement fee (excl. VAT). This is in addition to any procurement fee already earned."]]), ["Water and electricity", "Water and electricity are dealt with as recorded above. Where usage is billed as per the municipal account, the tenant pays the Landlord (or the Property Practitioner on the Landlord's behalf) the amount billed for the Premises each month, as set out in the lease. Prepaid meters are bought by the tenant."]] };
  if (unsigned) return window.Mandate.fillRental(window.PDFLib, base, kind, rentVals(), marks, {}, { extra });
  const imgs = { sig_landlord: sg.mand1 ? await sigPng("mand1") : null, sig_agent: sg.agent ? await sigPng("agent") : null };
  const dt = d => { const x = new Date(d); return { day: ordinal(x.getDate()), month: x.toLocaleDateString("en-ZA", { month: "long" }), year: String(x.getFullYear()).slice(2) }; };
  const lines = [["Document", kind === "rman" ? "Managing mandate (PayProp)" : "CPA procurement mandate (PayProp)"], ["Property", rentVals().premises], ["Listing", S.id ? "Vault listing no. " + S.id : "Saved on the agent's phone"],
    ...o.map((s, i) => { const k = sg["mand" + (i + 1)]; return [ownerName(s, i) + " (landlord)", k ? `Signed ${stamp(k.at)} on the agent's phone, with the agent present.${i ? " Signature image filed with the listing." : ""}${s.Cell ? " Cell " + s.Cell + "." : ""}` : "Not signed"]; }),
    [(S.agentName || me.name) + " (agent)", `Signed ${stamp(sg.agent.at)}. Signed in as ${me.email}.`], ["Witnesses", "Not signed in the app; electronic signatures (ECTA)."], ["PDF created", stamp(Date.now()) + " by the CENTURY 21 Rustenburg office app"]];
  return window.Mandate.fillRental(window.PDFLib, base, kind, rentVals(), marks, imgs, { dates: { landlord: sg.mand1 ? dt(sg.mand1.at) : null, agent: dt(sg.agent.at) }, lines, extra });
}
async function buildDoc(which, unsigned) {
  if (!window.PDFLib || !window.Mandate) throw new Error("the PDF tools did not load. Open the app once with signal");
  if (which === "mandate" && RENT()) return buildRental(unsigned);
  const kind = which === "annex" ? "annex" : S.X.m.mtype === "Open" ? "open" : "sole";
  const base = await (await fetch(kind === "annex" ? "annexure-a.pdf" : `mandate-${kind}.pdf`)).arrayBuffer();
  const vals = docVals(kind), o = owners(), sg = S.X.sigs, imgs = {};
  const marks = kind === "annex" ? [...DISC.map((d, i) => S.X.d[i] ? `q${i}_${S.X.d[i]}` : null).filter(Boolean), ...(S.X.dLand ? ["land"] : []), ...(S.X.dOther ? ["other"] : [])] : [];
  if (unsigned) return window.Mandate.fill(window.PDFLib, base, kind, vals, {}, null, marks);
  const map = kind === "annex" ? { sig_s1: "disc1", sig_s2: "disc2", sig_agent: "agent", ini_owner: "ini1" } : { sig_s1: "mand1", sig_s2: "mand2", sig_agent: "agent", ini_s1: "ini1", ini_s2: "ini2", ini_agent: "iniagent" };
  for (const [a, b] of Object.entries(map)) if (sg[b]) imgs[a] = await sigPng(b);
  const last = kind === "annex" ? (sg.disc1 || sg.agent).at : sg.agent.at;
  const key = kind === "annex" ? "disc" : "mand";
  const lines = [["Document", kind === "annex" ? "Property Condition Report (Annexure A)" : kind === "sole" ? "Sole and Exclusive Mandate to Sell Property" : "Open Mandate to Sell Property"],
    ["Property", propLine()], ["Listing", S.id ? "Vault listing no. " + S.id : "Saved on the agent's phone"],
    ...o.map((s, i) => { const k = sg[key + (i + 1)], ini = sg["ini" + (i + 1)]; return [ownerName(s, i) + " (seller)", k ? `${kind === "annex" ? "Signed" : "Initialled" + (ini ? " " + stamp(ini.at) : "") + " and signed"} ${stamp(k.at)} on the agent's phone, with the agent present.${i > 1 ? " Signature image filed with the listing." : ""}${s.Cell ? " Cell " + s.Cell + "." : ""}` : "Not signed"]; }),
    [(S.agentName || me.name) + " (agent)", `${kind === "annex" ? "Received the report and signed" : "Initialled and signed"} ${stamp(sg.agent.at)}. Signed in as ${me.email}.`],
    ["Signed at", `${S.X.signPlace || S.L.Town}`], ["PDF created", stamp(Date.now()) + " by the CENTURY 21 Rustenburg office app"]];
  return window.Mandate.fill(window.PDFLib, base, kind, vals, imgs, { place: S.X.signPlace || S.L.Town || "Rustenburg", date: longDate(last), time: hhmm(last), lines, prefix: kind === "annex" ? "OWNER " : "" }, marks);
}
const docBlobs = {};
async function fileDoc(which) {
  const bytes = await buildDoc(which);
  const d = new Date(), tag = d.toISOString().slice(0, 10);
  const name = `signed-${which === "annex" ? "disclosure" : "mandate"}-${tag}-${d.getTime().toString(36)}.pdf`;
  const file = new File([bytes], name, { type: "application/pdf" });
  S.ficaFiles = S.ficaFiles || []; S.ficaFiles.push({ owner: 1, doc: which === "annex" ? "Signed disclosure" : "Signed mandate", file });
  S.X.signedDocs = { ...(S.X.signedDocs || {}), [which]: { name, at: d.toISOString() } };
  docBlobs[which] = file; S.dirty = true;
}
async function showDoc(which, unsigned) {
  try {
    let blob = !unsigned && docBlobs[which];
    const sd = (S.X.signedDocs || {})[which];
    if (!unsigned && !blob && sd) { blob = (S.ficaFiles || []).map(f => f.file).find(f => f.name === sd.name) || await attBlob("Sellers", (S.sellers[0] || {}).id, sd.name); }
    if (!blob) { if (!unsigned) return toast("Open it again when you have signal", 1); toast("Preparing the mandate…"); blob = new Blob([await buildDoc(which, true)], { type: "application/pdf" }); }
    const u = URL.createObjectURL(blob instanceof Blob && blob.type ? blob : new Blob([blob], { type: "application/pdf" }));
    const w = window.open(u, "_blank");
    if (!w) { const a = document.createElement("a"); a.href = u; a.download = (sd && sd.name) || "mandate.pdf"; document.body.appendChild(a); a.click(); a.remove(); }
    setTimeout(() => URL.revokeObjectURL(u), 120000);
  } catch (e) { console.error(e); toast("Could not open the PDF: " + e.message.slice(0, 90), 1); }
}

/* ---- 10 MOON pack ---- */
function rentPack() {
  const l = S.L, p = S.X.p, r = RX(), f = S.X.f, c = rmoney(), t = l.SellerType, man = r.mtype === "Managing", b = (S.sellers[0] || {}).Bank || {};
  const ex = [...FEATS.filter(k => f.x[k]), ...(f.custom || [])].join(", ") || "None";
  const ll = t === "Individual" ? owners().flatMap((s, i) => [["Landlord " + (i + 1), `${s.SellerTitle} ${s.FirstNames} ${s.Surname}`], ["ID number", s.IDNumber]]) : [["Landlord", t === "Deceased estate" ? "Estate late " + S.X.est.dec : S.X.jur.name], ["Registration no.", t === "Deceased estate" ? S.X.est.estno : S.X.jur.reg], ["Represented by", t === "Deceased estate" ? S.X.est.exec : S.X.jur.sign]];
  const ficaOut = ficaList().filter(k => S.X.fica[k] !== "in" && S.X.fica[k] !== "na");
  return [
    ["1 · Listing entities", [["Office", "Rustenburg"], ["Agent", S.agentName || me.name]]],
    ["2 · Property details", [["Address", [l.UnitNo && "Unit " + l.UnitNo, l.Complex, l.StreetNumber + " " + street(), l.Suburb, l.Town].filter(Boolean).join(", ")], ["Street name / type", `${l.StreetName} / ${p.stype || "not set"}`], ["Zone", p.zone], ["Type", l.PropertyType], ["Ownership", p.own], ["Erf", l.ErfNumber], ["Scheme", p.scheme || "n/a"], ["Viewings via", p.viewc], ["Current tenant", p.tenant === "Yes" ? p.tenantName + " " + p.tenantNo : "No"]]],
    ["3 · Landlord", [...ll, ["Phone", owners().map(s => s.Cell).filter(Boolean).join(", ")], ["Email", owners().map(s => s.Email).filter(Boolean).join(", ")], ["VAT vendor", S.X.m.vat === "Yes" ? "Yes, " + S.X.m.vatno : "No"]]],
    ["4 · Lease information", [["Mandate type", man ? "Managing" : "Procurement (once-off)"], ["Mandate period", `${fmtD(r.start)} to ${fmtD(r.end)}`], ["Occupation from", r.avail ? fmtD(r.avail) : "to confirm"], ["Lease period", r.lease + (/^\d+$/.test(r.lease) ? " months" : "")], ["Pets", r.pets], ["Tenant cancels early", tenPenalty()], ["Water", r.water || "to confirm"], ["Electricity", r.elec || "to confirm"], ["Xpello", "Yes · R250/month billed to the tenant"]]],
    ["5 · Price", [["Monthly rent", R(c.rent)], ["Deposit", R(c.deposit)], ["Procurement fee", `${R(c.proc)} excl. VAT`], ...(man ? [["Management", `${r.mgmt}% = ${R(c.mgmt)} excl. VAT`], ["Landlord gets monthly", R(c.nett)], ["Payment date", r.payday], ["Levy", r.levyValue ? R(num(r.levyValue)) + " · " + (r.levyAgent || "") : "n/a"], ["Rates", r.ratesValue ? R(num(r.ratesValue)) + (r.ratesSettle === "Yes" ? " · we pay" : "") : "n/a"], ["Municipal account", r.muni || "n/a"], ["Bank account (private)", [b.holder, b.bank, b.code, b.acc].filter(Boolean).join(" · ") || "not captured"]] : []), ["Tenant admin fee", r.adminFee]]],
    ["6 · Features", featRows()],
    ["7 · Photos", [["Count", String((S.attached || []).filter(n => /^photo-/.test(n)).length)]]],
    ["11 · Description", [["Header", S.X.hdr], ["Description", S.X.desc]]],
    ["13 · Documents", [["Mandate", S.X.signedDocs && S.X.signedDocs.mandate ? "Signed PDF filed with the landlord record" : l.SigningMode === "Paper forms" ? (paperIn("mand") ? "Signed on paper, photos filed" : "Signed on paper, photos not uploaded yet") : "Not signed"], ["Disclosure", S.X.signedDocs && S.X.signedDocs.annex ? "Signed PDF filed" : DISC.every((d, i) => S.X.d[i]) ? "Complete" : "Incomplete"], ["FICA", ficaOut.length ? "Outstanding: " + ficaOut.join(", ") : "Complete"]]]
  ].concat(isCommS() ? [commPackRows()] : []);
}
function pack() {
  if (RENT()) return rentPack();
  const l = S.L, p = S.X.p, m = S.X.m, f = S.X.f, c = money(), t = l.SellerType;
  const ex = [...FEATS.filter(k => f.x[k]), ...(f.custom || [])].join(", ") || "None";
  const sel = t === "Company or CC" || t === "Trust" ? [["Seller", S.X.jur.name], [t === "Trust" ? "Master's reference" : "Registration no.", S.X.jur.reg], ["Represented by", S.X.jur.sign]]
    : t === "Deceased estate" ? [["Seller", "Estate late " + S.X.est.dec + ", no. " + S.X.est.estno], ["Represented by", S.X.est.exec + ", executor"], ["Authority", S.X.est.type + ", " + S.X.est.letters + ", Master " + S.X.est.master]]
    : owners().flatMap((s, i) => [["Owner " + (i + 1), `${s.SellerTitle} ${s.FirstNames} ${s.Surname}`], ["ID number", s.IDNumber], ["Marital status", s.MaritalStatus]]);
  const ficaOut = ficaList().filter(k => S.X.fica[k] !== "in" && S.X.fica[k] !== "na");
  return [
    ["1 · Listing entities", [["Office", "Rustenburg"], ["Agent", S.agentName || me.name]]],
    ["2 · Property details", [["Address", [l.UnitNo && "Unit " + l.UnitNo, l.Complex, l.StreetNumber + " " + street(), l.Suburb, l.Town].filter(Boolean).join(", ")], ["Street name / type", `${l.StreetName} / ${p.stype || "not set"}`], ["Zone", p.zone], ["Type", l.PropertyType], ["Ownership", p.own], ["Erf", l.ErfNumber], ["Legal description", p.legal], ["Title deed", p.deed], ["Scheme", p.scheme || "n/a"], ["Viewings via", p.viewc], ["Tenant", p.tenant === "Yes" ? p.tenantName + " " + p.tenantNo : "No"]]],
    ["3 · Seller", [...sel, ["Phone", owners().map(s => s.Cell).filter(Boolean).join(", ")], ["Email", owners().map(s => s.Email).filter(Boolean).join(", ")]]],
    ["4 · Manage listing", [["Mandate type", m.mtype], ["Seller referral", m.ref ? m.ref + (m.refPct ? ` (${m.refPct}%)` : "") : "None"], ["Transferring attorney", m.atty || "to confirm"], ["Signed", fmtD(m.mdate)], ["Expiry", fmtD(expiry())], ["Distressed", m.distressed], ["Commission %", m.comm], ["Commission value", R(c.ex) + " excl. VAT"]]],
    ["5 · Price", [["Selling price", R(c.p)], ["Nett to seller", R(c.nett)], ["VAT vendor", m.vat === "Yes" ? "Yes, " + m.vatno : "No"], ["Bond bank", m.bank || "not set"], ["Bond account no.", (S.sellers[0] || {}).BondAccount || (m.bank && m.bank !== "No bond" ? "not captured" : "n/a")], ["Sale type", m.saletype], ["Levy", R(num(m.levy))], ["Rates", R(num(m.rates))]]],
    ["6 · Features", featRows()],
    ["7 · Photos", [["Count", String((S.attached || []).filter(n => /^photo-/.test(n)).length)]]],
    ["11 · Description", [["Header", S.X.hdr], ["Description", S.X.desc]]],
    ["13 · Documents", [["Mandate", S.X.signedDocs && S.X.signedDocs.mandate ? "Signed PDF filed with the seller record" : l.SigningMode === "Paper forms" ? (paperIn("mand") ? "Signed on paper, photos filed with the seller record" : "Signed on paper, photos not uploaded yet") : signedAll("mand") ? "Signed in the app" : "Not signed"], ["Disclosure PDF", S.X.signedDocs && S.X.signedDocs.annex ? "Signed PDF filed with the seller record" : l.SigningMode === "Paper forms" ? (paperIn("disc") ? "Signed on paper, photos filed" : "Paper, not uploaded yet") : "Not yet"], ["Disclosure", DISC.every((d, i) => S.X.d[i]) ? "Complete" : l.SigningMode === "Paper forms" && paperIn("disc") ? "On paper (see photos)" : "Incomplete"], ["FICA", ficaOut.length ? "Outstanding: " + ficaOut.join(", ") : "Complete"]]]
  ].concat(isCommS() ? [commPackRows()] : []);
}
VIEW.pack = () => {
  const secs = pack(), miss = checklist().filter(x => !x[2]);
  binders.push(() => {
    document.querySelectorAll("[data-cp]").forEach(b => b.onclick = () => { const s = secs[+b.dataset.cp]; navigator.clipboard.writeText(s[0] + "\n" + s[1].map(r => r.join(": ")).join("\n")).then(() => toast("Copied " + s[0]), () => toast("Copy blocked", 1)); });
    $("#submit").onclick = submit;
  });
  return `<h2>MOON pack for ${ADM()}</h2><p class="lead">Laid out in MOON's own section order, so capturing is copy-across.</p>
  ${secs.map((s, i) => `<h3 class="sec">${esc(s[0])}<button type="button" class="btn cp" data-cp="${i}">Copy</button></h3><table class="kv"><tbody>${s[1].map(([a, b]) => `<tr><th>${esc(a)}</th><td>${esc(b ?? "")}</td></tr>`).join("")}</tbody></table>`).join("")}
  <div class="note" style="margin-top:18px">${miss.length ? `<b>Still outstanding (${miss.length}):</b> ${miss.map(x => esc(x[1])).join(" · ")}. You can submit now and these are flagged for ${ADM()}.` : "<b>Everything is in.</b>"}</div>
  <button type="button" class="btn acc wide" id="submit" style="margin-top:14px">Submit listing to ${ADM()}</button>
  <p class="audit">After submitting, the listing locks for you and goes to ${ADM()}'s ${RENT() ? "rental" : "sales"} queue, and ${ADM()} gets an email.</p>`;
};
SAVE.pack = saveStep("Saved");
async function submit() {
  if (notReady()) return;
  if (!confirmBox()) return;
  queueSigs();
  S.submit = true; delete S.X.returnNote;
  try { S.mail = submitMail(); if (isCommS() && S.mail) { S.mail.Title = "COMMERCIAL – " + S.mail.Title; S.mail.Body = `<p style="font-family:Arial,sans-serif;font-size:14px"><b>COMMERCIAL listing</b> (" + esc(CX().ctype) + ")</p>` + S.mail.Body; } } catch (e) { console.error(e); }
  if (!(await saveListing())) { S.submit = false; return; }
  toast(S.lastSaveOnline ? "Submitted to " + ADM() : "Submit saved on this phone. It goes to " + ADM() + " when there's signal.");
  home();
}
/* ---------------- emails: the app writes to the vault Outbox; Zapier sends from Alex's C21 address ---------------- */
const mailRow = (a, b) => `<tr><td style="padding:4px 12px 4px 0;color:#727273;vertical-align:top">${esc(a)}</td><td style="padding:4px 0">${esc(b || "")}</td></tr>`;
const mailWrap = (head, rows, foot, client) => `<div style="font-family:Arial,sans-serif;font-size:14px;color:#252526"><p>${head}</p><table style="border-collapse:collapse;font-size:14px">${rows.map(r => mailRow(...r)).join("")}</table>${foot || ""}${client ? `<p style="margin-top:18px">Kind regards<br><b>Rental Administrator</b><br>CENTURY 21 Rustenburg<br>261 Beyers Naude Drive, Rustenburg · 014 592 1629</p></div>` : `<p style="margin-top:18px"><a href="https://app.rpmsgroup.co.za/" style="background:#BEAF87;color:#252526;padding:10px 16px;text-decoration:none;font-weight:bold">Open the office app</a></p><p style="color:#727273;font-size:12px">Sent by the CENTURY 21 Rustenburg office app. Reply to this email to reach the agent and the office.</p></div>`}`;
function submitMail() {
  if (RENT()) {
    const r = RX(), c = rmoney(), ag = S.agentName || me.name, miss = checklist().filter(x => !x[2]), addr = [title(), S.L.Suburb].filter(Boolean).join(", ");
    return { Title: `New rental listing to capture: ${addr} (${ag})`, Kind: "Listing submitted", To: C.team.rentals, Cc: [C.team.office, me.email].filter(Boolean).join(";"), ReplyTo: [me.email, C.team.rentals].join(";"),
      Body: mailWrap(`Good day,<br><br>${esc(ag)} submitted a new rental listing for capturing on MOON. It is in the <b>Rental queue</b> in the app.`,
        [["Property", addr + (S.L.Town ? ", " + S.L.Town : "")], ["Landlord", S.L.SellerType === "Individual" ? owners().map(ownerName).join(", ") : S.L.SellerType], ["Mandate", `${r.mtype === "Managing" ? "Managing" : "Procurement"}, ${fmtD(r.start)} to ${fmtD(r.end)}`], ["Monthly rent", R(c.rent)], ["Deposit", R(c.deposit)], ["Occupation from", r.avail ? fmtD(r.avail) : "to confirm"], ["Water / electricity", `${r.water || "to confirm"} / ${r.elec || "to confirm"}`], ["Signed mandate", S.X.signedDocs && S.X.signedDocs.mandate ? "Signed in the app, filed with the landlord record" : S.L.SigningMode], ["Agent", ag + " · " + me.email]],
        miss.length ? `<p><b>Flagged as outstanding (${miss.length}):</b> ${miss.map(x => esc(x[1])).join(" · ")}</p>` : `<p><b>Everything is in.</b></p>`) };
  }
  const c = money(), m = S.X.m, ag = S.agentName || me.name, miss = checklist().filter(x => !x[2]);
  const addr = [title(), S.L.Suburb].filter(Boolean).join(", ");
  return {
    Title: `New sales listing to capture: ${addr} (${ag})`, Kind: "Listing submitted",
    To: C.team.listings, Cc: [C.team.office, me.email].filter(Boolean).join(";"), ReplyTo: [me.email, C.team.listings].join(";"),
    Body: mailWrap(`Good day,<br><br>${esc(ag)} submitted a new sales listing for capturing on MOON. It is in the <b>Sales queue</b> in the app.`,
      [["Property", addr + (S.L.Town ? ", " + S.L.Town : "")], ["Seller", S.L.SellerType === "Individual" ? owners().map(ownerName).join(", ") : S.L.SellerType], ["Mandate", `${m.mtype}, ${fmtD(m.mdate)}${m.mtype === "Open" ? "" : " to " + fmtD(expiry())}`], ["Selling price", R(c.p)], ["Commission", m.comm + "% + VAT"], ["Signed mandate", S.X.signedDocs && S.X.signedDocs.mandate ? "Signed in the app, filed with the seller record" : S.L.SigningMode], ["Agent", ag + " · " + me.email]],
      miss.length ? `<p><b>Flagged as outstanding (${miss.length}):</b> ${miss.map(x => esc(x[1])).join(" · ")}</p>` : `<p><b>Everything is in.</b></p>`)
  };
}
async function expiryReminders(rows) {
  // admins' app sends each reminder once; the Outbox is the record of what was sent
  if (C.pilot) return; // trial: no reminder emails yet
  if (!isAdmin || PREVIEW || !rows.length || localStorage.getItem("expChk") === new Date().toISOString().slice(0, 10)) return;
  try {
    const since = addDays(new Date(), -30).toISOString();
    const done = new Set((await DB.query("Outbox", `$select=ListingId,Title&$filter=Kind eq 'Expiry reminder' and Created ge datetime'${since}'&$top=1000`)).map(x => x.ListingId + "|" + (/expired/i.test(x.Title) ? "x" : "s")));
    for (const r of rows) {
      const past = new Date(r.MandateExpiry) < new Date(), k = r.ID + "|" + (past ? "x" : "s");
      if (done.has(k) || !r.AgentEmail) continue;
      const d = fmtD(r.MandateExpiry);
      await DB.create("Outbox", { Title: past ? `Mandate expired: ${r.Title}` : `Mandate expires ${d}: ${r.Title}`, Kind: "Expiry reminder", ListingId: r.ID,
        To: r.AgentEmail, Cc: [C.team.listings, C.team.office].join(";"), ReplyTo: C.team.listings,
        Body: mailWrap(`Hi ${esc((r.AgentName || "").split(" ")[0])},<br><br>${past ? `The mandate on <b>${esc(r.Title)}</b> expired on ${d} and the listing is still Active.` : `The mandate on <b>${esc(r.Title)}</b> expires on <b>${d}</b>.`} Please get it renewed with the seller, or ask the Sales Administrator to withdraw the listing. In the app, open <b>My listings</b>, tap the listing and use <b>Request a change → Extend the mandate</b> or <b>Request withdrawal</b>.`,
          [["Property", r.Title + (r.Suburb ? ", " + r.Suburb : "")], ["MOON reference", r.MoonRef || ""], ["Mandate expiry", d]]) });
    }
    localStorage.setItem("expChk", new Date().toISOString().slice(0, 10));
  } catch (e) { console.error("expiry", e); }
}
async function expiringSoon() {
  if (PREVIEW || !navigator.onLine) return [];
  const lim = addDays(new Date(), 14).toISOString();
  try { return await DB.query("Listings", `$select=ID,Title,Suburb,AgentName,AgentEmail,MandateExpiry,MoonRef&$filter=ListingStatus eq 'Active' and ID ge ${C.firstAppId || 4754} and MandateExpiry le datetime'${lim}'${isAdmin ? "" : ` and AgentEmail eq '${me.email}'`}&$orderby=MandateExpiry&$top=200`); }
  catch (e) { console.error(e); return []; }
}
function confirmBox() { return window.confirm(`Submit this listing to ${ADM()}? You won't be able to change it after this.`); }

/* ---------------- Catherine: capture queue ---------------- */
let isAdmin = false;
async function checkAdmin() {
  if (PREVIEW) { window.__setAdmin = v => { isAdmin = v; }; isAdmin = realAdmin = true; applyViewAs(); return isAdmin; }
  try {
    const u = await sp("/_api/web/currentuser?$select=IsSiteAdmin,Groups/Title&$expand=Groups");
    isAdmin = u.IsSiteAdmin || (u.Groups || []).some(g => /admin|owner/i.test(g.Title)) || (C.admins || []).includes((realMe || me).email);
    localStorage.setItem("isAdmin", isAdmin ? "1" : "");
  } catch (e) { isAdmin = !!localStorage.getItem("isAdmin"); }
  realAdmin = isAdmin;
  if (VA) { if (realAdmin) applyViewAs(); else { VA = null; localStorage.removeItem("viewAs"); if (realMe) { me = realMe; realMe = null; } } }
  return isAdmin;
}
async function queueCount() {
  if (!isAdmin || !navigator.onLine) return 0;
  try { return PREVIEW ? DB.mem.Listings.filter(x => x.ListingStatus === "Awaiting checks" || x.ListingStatus === "Withdrawal requested" || x.ChangeRequested).length : (await DB.query("Listings", `$select=ID&$filter=ListingStatus eq 'Awaiting checks' or ListingStatus eq 'Withdrawal requested'${hasCR ? " or ChangeRequested eq 1" : ""}&$top=500`)).length; } catch (e) { return 0; }
}
let lastQ = "Sale";
async function queue(kind) {
  kind = typeof kind === "string" ? kind : lastQ; lastQ = kind;
  const upd = kind === "updates", T = { Sale: "Sales queue", Rental: "Rental queue", updates: "Update requests" }[kind];
  view = "queue"; cardBack = () => queue(kind); $("#hSub").textContent = T; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${adminTabs(kind)}<button class="btn wide" id="qhome">← Home</button>
    <div class="card"><h2 style="font-size:22px">${T}</h2><p class="lead" style="margin:4px 0 12px">${upd ? "Price changes, mandate extensions and withdrawals from agents. Update MOON, then apply here." : `New ${kind === "Sale" ? "sales" : "rental"} listings from agents, oldest first. Capture each on MOON, then enter the MOON reference to make it Active.`}</p><div class="stack" id="q"><p class="audit">Loading…</p></div></div></div>`);
  bindTabs(); $("#qhome").onclick = home;
  let rows = [];
  try { rows = PREVIEW ? DB.mem.Listings.filter(x => x.ListingStatus === "Awaiting checks" || x.ListingStatus === "Withdrawal requested" || x.ChangeRequested) : await DB.query("Listings", `$select=ID,Title,Suburb,PropertyType,AgentName,AskingPrice,Modified,ListingStatus${hasCR ? ",ChangeRequested" : ""}${hasLT ? ",ListingType" : ""}&$filter=ListingStatus eq 'Awaiting checks' or ListingStatus eq 'Withdrawal requested'${hasCR ? " or ChangeRequested eq 1" : ""}&$orderby=Modified asc&$top=300`); }
  catch (e) { $("#q").innerHTML = `<p class="err">Could not load: ${esc(e.message.slice(0, 120))}</p>`; return; }
  const isUpd = r => r.ListingStatus === "Withdrawal requested" || (r.ChangeRequested && r.ListingStatus !== "Awaiting checks");
  rows = rows.filter(r => upd ? isUpd(r) : !isUpd(r) && typeOf(r) === kind);
  const when = r => r.Modified ? `<small>${isUpd(r) ? "Requested" : "Submitted"} ${new Date(r.Modified).toLocaleString("en-ZA", { day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" })}</small>` : "";
  $("#q").innerHTML = rows.length ? rows.map(r => `<div class="item" ${isUpd(r) ? `data-w="${r.ID}"` : `data-q="${r.ID}"`}><div><b>${esc(r.Title)}</b><small>${esc(r.Suburb || "")} · ${esc(r.AgentName || "")}${r.AskingPrice ? " · " + R(r.AskingPrice) : ""}</small>${when(r)}</div><span class="pills">${upd ? typePill(r) : commPill(r)}<span class="pill wait">${r.ListingStatus === "Withdrawal requested" ? "Withdraw" : isUpd(r) ? "Change" : "To capture"}</span></span></div>`).join("") : `<p class="audit">Nothing waiting. All caught up.</p>`;
  document.querySelectorAll("[data-q]").forEach(el => el.onclick = () => capture(+el.dataset.q));
  document.querySelectorAll("[data-w]").forEach(el => el.onclick = () => listingCard(+el.dataset.w));
  loadAdminCounts().then(() => { const t = document.querySelector(".tabs"); if (t && view === "queue") { t.outerHTML = adminTabs(kind); bindTabs(); } });
}
async function capture(id) {
  toast("Opening…");
  try { await loadServer(id); } catch (e) { toast("Could not open: " + e.message.slice(0, 100), 1); return; }
  view = "capture"; $("#hSub").textContent = title(); document.querySelector(".navbar")?.remove();
  const secs = pack(), miss = checklist().filter(x => !x[2]);
  mount(`<div class="stack"><button class="btn wide" id="qback">← Back</button>
  <div class="card step"><h2>${esc(title())} ${isCommS() ? `<span class="pill comm">Commercial</span>` : ""}</h2><p class="lead">${esc(S.L.Suburb)} · agent ${esc(S.agentName || "")} · status: ${S.status === "Awaiting checks" ? "waiting for capture" : esc(S.status)}</p>
  <div id="regChk" style="margin:0 0 10px"></div>
  ${miss.length ? `<div class="note"><b>Agent flagged as outstanding (${miss.length}):</b> ${miss.map(x => esc(x[1])).join(" · ")}</div>` : `<div class="note ok"><b>Everything is in.</b></div>`}
  <p class="audit" style="margin:12px 0 0">Click any value to copy just that value, then paste it into the matching MOON field.</p>
  ${secs.map((s, i) => `<h3 class="sec">${esc(s[0])}<button type="button" class="btn cp" data-cp="${i}">Copy</button></h3><table class="kv"><tbody>${s[1].map(([a, b]) => `<tr><th>${esc(a)}</th><td class="cv" title="Click to copy">${esc(b ?? "")}</td></tr>`).join("")}</tbody></table>`).join("")}
  <h3 class="sec">Photos<button type="button" class="btn cp" id="dlall">Download all</button></h3><div class="thumbs" id="thumbs"><p class="audit">Loading…</p></div>
  <h3 class="sec">Signed and attached files</h3><div class="files" id="docs"></div>
  <h3 class="sec">Seller's private documents</h3><p class="audit" style="margin:0 0 6px">Signed mandate, disclosure and FICA. Only admins and the listing agent can open these.</p><div class="files" id="sdocs"><p class="audit">Loading…</p></div>
  </div>
  <div class="card"><h2 style="font-size:20px">Wrong queue?</h2><p class="lead" style="margin:4px 0 12px">This is a ${typeOf(S.L).toLowerCase() === "rental" ? "rental" : "sales"} listing. If it is actually a ${typeOf(S.L) === "Rental" ? "sale" : "rental"}, move it. The agent fills in the ${typeOf(S.L) === "Rental" ? "sales" : "rental"} details when it is sent back.</p>
    <button class="btn wide" id="swapType">Move to the ${typeOf(S.L) === "Rental" ? "sales" : "rental"} queue</button></div>
  <div class="card"><h2 style="font-size:20px">Captured on MOON?</h2><p class="lead" style="margin:4px 0 12px">Enter the MOON reference. The listing becomes Active and locks for the agent.</p>
    <label class="f">MOON reference<input id="moon" value="${esc(S.moon || "")}" autocomplete="off"></label>
    <button class="btn acc wide" id="activate" style="margin-top:12px">Make Active</button>
    <details style="margin-top:16px"><summary class="audit" style="cursor:pointer">Something wrong? Send it back to the agent</summary>
      <label class="f" style="margin-top:10px">What must the agent fix?<textarea id="rnote" placeholder="e.g. Title deed number missing; photo 3 is blurry"></textarea></label>
      <button class="btn wide" id="ret" style="margin-top:10px">Send back to ${esc(S.agentName || "the agent")}</button></details>
  </div></div>`);
  $("#qback").onclick = () => queue(lastQ);
  document.querySelectorAll("[data-cp]").forEach(b => b.onclick = () => { const s = secs[+b.dataset.cp]; navigator.clipboard.writeText(s[1].map(r => r.join(": ")).join("\n")).then(() => toast("Copied " + s[0]), () => toast("Copy blocked", 1)); });
  thumbs();
  document.querySelectorAll("td.cv").forEach(td => td.onclick = () => { const t = td.textContent.trim(); if (!t) return; const v = /^R [\d ]+$/.test(t) ? t.replace(/[^\d]/g, "") : t; navigator.clipboard.writeText(v).then(() => { td.classList.add("copied"); setTimeout(() => td.classList.remove("copied"), 900); toast("Copied: " + v.slice(0, 40)); }, () => toast("Copy blocked", 1)); });
  const files = (S.attached || []).filter(n => !/^photo-/.test(n));
  $("#docs").innerHTML = files.length ? files.map(n => `<div><button type="button" class="linkb" data-dl="${esc(n)}">${esc(n)}</button></div>`).join("") : `<p class="audit">None.</p>`;
  document.querySelectorAll("[data-dl]").forEach(b => b.onclick = () => dl([b.dataset.dl]));
  sellerDocs($("#sdocs")); regSellerCheck($("#regChk"));
  $("#dlall").onclick = () => dl(photoOrder((S.attached || []).filter(isPhoto)), true);
  $("#activate").onclick = async () => {
    const ref = $("#moon").value.trim(); if (!ref) { toast("Enter the MOON reference first", 1); return; }
    try { await patchListing(id, { MoonRef: ref, ListingStatus: "Active", ...(+localStorage.getItem("schema") >= 2 || PREVIEW ? { ActiveDate: new Date().toISOString() } : {}) }, { status: "Active", reason: "Captured on MOON " + ref }); await regAfterActive(id); toast("Active · MOON " + ref); queue(); }
    catch (e) { toast("Could not update: " + e.message.slice(0, 100), 1); }
  };
  $("#swapType").onclick = async () => {
    const to = typeOf(S.L) === "Rental" ? "Sale" : "Rental";
    if (!confirm(`Move this listing to the ${to === "Rental" ? "rental" : "sales"} queue?`)) return;
    try {
      const X = S.X; if (to === "Rental") { X.r = X.r || rentDefaults(); if (!X.r.rent && (X.m.price || X.m.nett)) X.r.rent = String(num(X.m.price) || num(X.m.nett)); }
      X.statusLog = [...(X.statusLog || []), { status: "Moved to " + (to === "Rental" ? "rentals" : "sales"), by: me.name, at: new Date().toISOString() }];
      await DB.update("Listings", id, { ListingType: to, MandateType: to === "Rental" ? null : (X.m.mtype === "Open" ? "Open" : "Sole"), IntakeData: JSON.stringify(X) });
      toast("Moved to the " + (to === "Rental" ? "rental" : "sales") + " queue"); queue(to);
    } catch (e) { toast("Could not move it: " + e.message.slice(0, 100), 1); }
  };
  $("#ret").onclick = async () => {
    const n = $("#rnote").value.trim(); if (!n) { toast("Say what must be fixed", 1); return; }
    S.X.returnNote = { text: n, by: me.name, at: new Date().toISOString() };
    try { await DB.update("Listings", id, { ListingStatus: "Draft", IntakeData: JSON.stringify({ ...S.X, statusLog: [...(S.X.statusLog || []), { status: "Sent back", reason: n, by: me.name, at: new Date().toISOString() }] }) }); toast("Sent back to " + (S.agentName || "the agent")); queue(); }
    catch (e) { toast("Could not update: " + e.message.slice(0, 100), 1); }
  };
}
async function sellerDocs(el) {
  if (!el) return;
  if (PREVIEW) { el.innerHTML = `<p class="audit">Preview: none.</p>`; return; }
  try {
    const out = [];
    for (const [i, s] of S.sellers.entries()) { if (!s.id) continue; for (const a of await DB.attachUrls("Sellers", s.id)) out.push({ ...a, who: ownerName(s, i) }); }
    const lab = n => /^signed-mandate/.test(n) ? "Signed mandate" : /^signed-disclosure/.test(n) ? "Signed disclosure (Annexure A)" : /^paper-mand/.test(n) ? "Paper mandate · page" : /^paper-disc/.test(n) ? "Paper disclosure · page" : /^paper-popia/.test(n) ? "Paper POPIA consent · page" : /^fica-/.test(n) ? "FICA · " + n.replace(/^fica-|-\d{10,}.*$/g, "").replace(/-/g, " ") : n;
    out.sort((a, b) => (/^(signed|paper)/.test(b.name) - /^(signed|paper)/.test(a.name)) || a.name.localeCompare(b.name));
    el.innerHTML = out.length ? out.map((a, i) => `<div><button type="button" class="linkb" data-sd="${i}">${esc(lab(a.name))}</button> <span class="audit">${esc(a.who)}</span></div>`).join("") : `<p class="audit">None yet.</p>`;
    el.querySelectorAll("[data-sd]").forEach(b => b.onclick = async () => { const a = out[+b.dataset.sd]; const r = await fetch(C.site + `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(a.url.replace(/'/g, "''"))}')/$value`, { headers: { Authorization: "Bearer " + await token() } }); if (!r.ok) return toast("Could not open it", 1); const u = URL.createObjectURL(await r.blob()); const w = window.open(u, "_blank"); if (!w) { const l = document.createElement("a"); l.href = u; l.download = a.name; document.body.appendChild(l); l.click(); l.remove(); } setTimeout(() => URL.revokeObjectURL(u), 120000); });
  } catch (e) { el.innerHTML = `<p class="audit">${/403|401|Access denied/i.test(e.message) ? "Only admins and the listing agent can open these." : "Could not load: " + esc(e.message.slice(0, 100))}</p>`; }
}
async function dl(names, numbered) {
  if (PREVIEW) { toast("Preview: nothing to download"); return; }
  const a = await DB.attachUrls("Listings", S.id), t = await token();
  let i = 0;
  for (const n of names) {
    const x = a.find(y => y.name === n); if (!x) continue;
    const r = await fetch(C.site + `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(x.url.replace(/'/g, "''"))}')/$value`, { headers: { Authorization: "Bearer " + t } });
    const b = await r.blob(), u = URL.createObjectURL(b), link = document.createElement("a");
    i++; link.href = u; link.download = numbered ? `${title().replace(/[^\w ]/g, "")} ${String(i).padStart(2, "0")}.jpg` : n;
    document.body.appendChild(link); link.click(); link.remove(); setTimeout(() => URL.revokeObjectURL(u), 4000);
    await new Promise(res => setTimeout(res, 350));
  }
  toast(i + " file" + (i === 1 ? "" : "s") + " downloaded");
}

/* ---------------- vault upkeep: run by an admin's app, adds what newer versions need ---------------- */
const SCHEMA = 13;
async function ensureSchema() {
  if (PREVIEW || !isAdmin || !navigator.onLine || +localStorage.getItem("schema") >= SCHEMA) return;
  const MS = [C.spHost + "/AllSites.Manage"];
  const sp = (p, o = {}) => window.__sp(p, { ...o, scopes: MS });
  const LF = L("Listings") + "/fields";
  try {
    const have = new Set((await sp(LF + "?$select=InternalName")).value.map(f => f.InternalName));
    const add = [
      ["ActiveDate", `<Field Type="DateTime" DisplayName="ActiveDate" Format="DateOnly" />`],
      ["WithdrawnDate", `<Field Type="DateTime" DisplayName="WithdrawnDate" Format="DateOnly" />`],
      ["StatusReason", `<Field Type="Note" DisplayName="StatusReason" NumLines="3" RichText="FALSE" />`],
      ["SellerCell", `<Field Type="Text" DisplayName="SellerCell" />`],
      ["SellerEmail", `<Field Type="Text" DisplayName="SellerEmail" />`],
      ["ChangeRequested", `<Field Type="Boolean" DisplayName="ChangeRequested" Indexed="TRUE"><Default>0</Default></Field>`],
      ["ListingType", `<Field Type="Choice" DisplayName="ListingType" Format="Dropdown"><Default>Sale</Default><CHOICES><CHOICE>Sale</CHOICE><CHOICE>Rental</CHOICE></CHOICES></Field>`]
    ];
    for (const [n, xml] of add) if (!have.has(n)) await sp(LF + "/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: { "Content-Type": "application/json;odata=verbose", Accept: "application/json;odata=nometadata" } });
    const ls = await sp(LF + "/getbyinternalnameortitle('ListingStatus')?$select=Choices,Indexed");
    const ch = ls.Choices || [];
    if (!ch.includes("Withdrawal requested")) await sp(LF + "/getbyinternalnameortitle('ListingStatus')", { body: { __metadata: { type: "SP.FieldChoice" }, Choices: { __metadata: { type: "Collection(Edm.String)" }, results: [...ch.slice(0, ch.indexOf("Withdrawn") + 1 || ch.length), "Withdrawal requested", ...ch.slice(ch.indexOf("Withdrawn") + 1 || ch.length)].filter((v, i, a) => a.indexOf(v) === i) } }, headers: { ...{ "Content-Type": "application/json;odata=verbose", Accept: "application/json;odata=nometadata" }, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
    if (!ls.Indexed) await sp(LF + "/getbyinternalnameortitle('ListingStatus')", { body: { __metadata: { type: "SP.FieldChoice" }, Indexed: true }, headers: { ...{ "Content-Type": "application/json;odata=verbose", Accept: "application/json;odata=nometadata" }, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
    const vf = (await sp(L("Listings") + "/DefaultView/ViewFields")).Items || [];
    for (const f of ["ListingType", "ListingStatus", "AgentName", "AskingPrice", "MandateStart", "ActiveDate", "MandateExpiry", "SellerCell"]) if (!vf.includes(f)) await sp(L("Listings") + `/DefaultView/ViewFields/addviewfield('${f}')`, { method: "POST" });
    // v5: Tenants list for rental applications, each agent sees only their own
    const V = { "Content-Type": "application/json;odata=verbose", Accept: "application/json;odata=nometadata" };
    let tl = null; try { tl = await sp(L("Tenants") + "?$select=Id"); } catch (e) {}
    if (!tl) await sp("/_api/web/lists", { body: { __metadata: { type: "SP.List" }, Title: "Tenants", BaseTemplate: 100, Description: "Rental applications from the office app" }, headers: V });
    const th = new Set((await sp(L("Tenants") + "/fields?$select=InternalName")).value.map(f => f.InternalName));
    for (const [n, xml] of [["ListingId", `<Field Type="Number" DisplayName="ListingId" Indexed="TRUE" />`], ["Property", `<Field Type="Text" DisplayName="Property" MaxLength="255" />`], ["AgentName", `<Field Type="Text" DisplayName="AgentName" />`], ["AgentEmail", `<Field Type="Text" DisplayName="AgentEmail" Indexed="TRUE" />`], ["AppStatus", `<Field Type="Choice" DisplayName="AppStatus" Format="Dropdown" Indexed="TRUE"><Default>Draft</Default><CHOICES><CHOICE>Draft</CHOICE><CHOICE>Submitted</CHOICE><CHOICE>With landlord</CHOICE><CHOICE>Approved</CHOICE><CHOICE>Declined</CHOICE><CHOICE>Lease sent</CHOICE><CHOICE>Signed</CHOICE></CHOICES></Field>`], ["ApplicantCell", `<Field Type="Text" DisplayName="ApplicantCell" />`], ["ApplicantEmail", `<Field Type="Text" DisplayName="ApplicantEmail" />`], ["NetIncome", `<Field Type="Number" DisplayName="NetIncome" />`], ["Rent", `<Field Type="Number" DisplayName="Rent" />`], ["AppData", `<Field Type="Note" DisplayName="AppData" NumLines="6" RichText="FALSE" UnlimitedLengthInDocumentLibrary="TRUE" />`]])
      if (!th.has(n)) await sp(L("Tenants") + "/fields/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: V });
    await sp(L("Tenants"), { body: { __metadata: { type: "SP.List" }, ReadSecurity: 2, WriteSecurity: 2 }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
    // v6: online applications – status choices, locked TenantDocs library, Contacts list
    const asf = await sp(L("Tenants") + "/fields/getbyinternalnameortitle('AppStatus')?$select=Choices"), ach = asf.Choices || [];
    const want = ["Draft", "Sent to tenant", "Submitted", "With landlord", "Approved", "Declined", "Lease sent", "Signed", "Cancelled"];
    if (want.some(c => !ach.includes(c))) await sp(L("Tenants") + "/fields/getbyinternalnameortitle('AppStatus')", { body: { __metadata: { type: "SP.FieldChoice" }, Choices: { __metadata: { type: "Collection(Edm.String)" }, results: [...new Set([...want, ...ach])] } }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
    let lib = null; try { lib = await sp(`/_api/web/GetList('${new URL(C.site).pathname}/TenantDocs')?$select=Id,HasUniqueRoleAssignments`); } catch (e) {}
    if (!lib) { await sp("/_api/web/lists", { body: { __metadata: { type: "SP.List" }, Title: "TenantDocs", BaseTemplate: 101, Description: "Documents tenants upload with online rental applications (admins only)" }, headers: V });
      await sp(L("TenantDocs"), { body: { __metadata: { type: "SP.List" }, Title: "Tenant documents" }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
      lib = await sp(`/_api/web/GetList('${new URL(C.site).pathname}/TenantDocs')?$select=Id,HasUniqueRoleAssignments`); }
    if (!lib.HasUniqueRoleAssignments) try {
      const LB = `/_api/web/lists(guid'${lib.Id}')`;
      await sp(LB + "/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)", { method: "POST" });
      for (const gn of ["C21 Rustenburg Vault Agents", "C21 Rustenburg Vault Visitors"]) { try { const gi = await sp(`/_api/web/sitegroups/getbyname('${gn}')?$select=Id`); await sp(LB + `/roleassignments/removeroleassignment(principalid=${gi.Id})`, { method: "POST" }); } catch (e) {} }
      try { const va = await sp("/_api/web/sitegroups/getbyname('C21 Rustenburg Vault Admins')?$select=Id"); await sp(LB + `/roleassignments/addroleassignment(principalid=${va.Id},roledefid=1073741827)`, { method: "POST" }); } catch (e) { console.error("vault admins", e); }
    } catch (e) { console.warn("TenantDocs permissions must be set by hand", e); }
    // v7: the master Contacts list already exists – only add the "Rental application" lead source
    try { const lf = await sp(L("Contacts") + "/fields/getbyinternalnameortitle('LeadSource')?$select=Choices"), lc = lf.Choices || [];
      if (!lc.includes("Rental application")) await sp(L("Contacts") + "/fields/getbyinternalnameortitle('LeadSource')", { body: { __metadata: { type: "SP.FieldChoice" }, Choices: { __metadata: { type: "Collection(Edm.String)" }, results: [...lc.filter(x => x !== "Other"), "Rental application", ...(lc.includes("Other") ? ["Other"] : [])] } }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
    } catch (e) { console.warn("LeadSource choice", e); }
    // v8: Buyers (contact, wish list, finance; all agents read so referrals and the office pool work) and Offers (each agent their own; admins all)
    for (const [ln, desc, fields, rs] of [["Buyers", "Buyers from the office app", [["AgentName", `<Field Type="Text" DisplayName="AgentName" />`], ["AgentEmail", `<Field Type="Text" DisplayName="AgentEmail" Indexed="TRUE" />`], ["BuyerCell", `<Field Type="Text" DisplayName="BuyerCell" />`], ["BuyerEmail", `<Field Type="Text" DisplayName="BuyerEmail" />`], ["LeadSource", `<Field Type="Text" DisplayName="LeadSource" />`], ["BuyerStatus", `<Field Type="Choice" DisplayName="BuyerStatus" Format="Dropdown" Indexed="TRUE"><Default>Active</Default><CHOICES>${BSTAT.map(c => `<CHOICE>${c}</CHOICE>`).join("")}</CHOICES></Field>`], ["MaxPrice", `<Field Type="Number" DisplayName="MaxPrice" />`], ["ReferredBy", `<Field Type="Text" DisplayName="ReferredBy" />`], ["BuyerData", `<Field Type="Note" DisplayName="BuyerData" NumLines="6" RichText="FALSE" UnlimitedLengthInDocumentLibrary="TRUE" />`]], 1],
      ["Offers", "Offers to purchase from the office app", [["ListingId", `<Field Type="Number" DisplayName="ListingId" Indexed="TRUE" />`], ["BuyerId", `<Field Type="Number" DisplayName="BuyerId" Indexed="TRUE" />`], ["AgentName", `<Field Type="Text" DisplayName="AgentName" />`], ["AgentEmail", `<Field Type="Text" DisplayName="AgentEmail" Indexed="TRUE" />`], ["OfferStatus", `<Field Type="Choice" DisplayName="OfferStatus" Format="Dropdown" Indexed="TRUE"><Default>Draft</Default><CHOICES>${OSTAT.map(c => `<CHOICE>${c}</CHOICE>`).join("")}</CHOICES></Field>`], ["OfferPrice", `<Field Type="Number" DisplayName="OfferPrice" />`], ["OfferData", `<Field Type="Note" DisplayName="OfferData" NumLines="6" RichText="FALSE" />`]], 2]]) {
      let ex = null; try { ex = await sp(L(ln) + "?$select=Id"); } catch (e) {}
      if (!ex) await sp("/_api/web/lists", { body: { __metadata: { type: "SP.List" }, Title: ln, BaseTemplate: 100, Description: desc }, headers: V });
      const hv = new Set((await sp(L(ln) + "/fields?$select=InternalName")).value.map(f => f.InternalName));
      for (const [n, xml] of fields) if (!hv.has(n)) await sp(L(ln) + "/fields/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: V });
      if (rs === 2) await sp(L(ln), { body: { __metadata: { type: "SP.List" }, ReadSecurity: 2, WriteSecurity: 2 }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
    }
    try { const sf = await sp(L("Listings") + "/fields/getbyinternalnameortitle('ListingStatus')?$select=Choices"), sc = sf.Choices || []; if (!sc.includes("Under offer")) await sp(L("Listings") + "/fields/getbyinternalnameortitle('ListingStatus')", { body: { __metadata: { type: "SP.FieldChoice" }, Choices: { __metadata: { type: "Collection(Edm.String)" }, results: [...new Set([...sc, "Under offer", "Sold"])] } }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } }); } catch (e) { console.warn("Under offer choice", e); }
    // v9: AgentProfiles – each agent's PPRA number, filled in once and used on every offer
    { let ex = null; try { ex = await sp(L("AgentProfiles") + "?$select=Id"); } catch (e) {}
      if (!ex) await sp("/_api/web/lists", { body: { __metadata: { type: "SP.List" }, Title: "AgentProfiles", BaseTemplate: 100, Description: "Agent details for documents (PPRA number)" }, headers: V });
      const hv = new Set((await sp(L("AgentProfiles") + "/fields?$select=InternalName")).value.map(f => f.InternalName));
      for (const [n, xml] of [["Email", `<Field Type="Text" DisplayName="Email" Indexed="TRUE" />`], ["PPRA", `<Field Type="Text" DisplayName="PPRA" />`], ["FFC", `<Field Type="Text" DisplayName="FFC" />`]]) if (!hv.has(n)) await sp(L("AgentProfiles") + "/fields/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: V });
      for (const em of ["alex.conradie@century21.co.za", "alex@rpmsgroup.co.za"]) { const mine = await sp(L("AgentProfiles") + `/items?$select=ID&$filter=Email eq '${em}'`);
        if (!mine.value.length) await window.__sp(L("AgentProfiles") + "/items", { body: { Title: "Alex Conradie", Email: em, PPRA: "1147694" } }); } }
    // v10: CommercialAnalyses – saved pricing & returns calculations (each agent their own; admins all)
    { let ex = null; try { ex = await sp(L("CommercialAnalyses") + "?$select=Id"); } catch (e) {}
      if (!ex) await sp("/_api/web/lists", { body: { __metadata: { type: "SP.List" }, Title: "CommercialAnalyses", BaseTemplate: 100, Description: "Commercial pricing and returns calculations from the office app" }, headers: V });
      const hv = new Set((await sp(L("CommercialAnalyses") + "/fields?$select=InternalName")).value.map(f => f.InternalName));
      for (const [n, xml] of [["AgentName", `<Field Type="Text" DisplayName="AgentName" />`], ["AgentEmail", `<Field Type="Text" DisplayName="AgentEmail" Indexed="TRUE" />`], ["PropertyRef", `<Field Type="Text" DisplayName="PropertyRef" Indexed="TRUE" />`], ["AskingPrice", `<Field Type="Number" DisplayName="AskingPrice" />`], ["Value", `<Field Type="Number" DisplayName="Value" />`], ["NetYield", `<Field Type="Number" DisplayName="NetYield" />`], ["AnalysisData", `<Field Type="Note" DisplayName="AnalysisData" NumLines="6" RichText="FALSE" UnlimitedLengthInDocumentLibrary="TRUE" />`]])
        if (!hv.has(n)) await sp(L("CommercialAnalyses") + "/fields/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: V });
      await sp(L("CommercialAnalyses"), { body: { __metadata: { type: "SP.List" }, ReadSecurity: 2, WriteSecurity: 2 }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } }); }
    // v11: CommercialLeases – commercial offers to lease, signed and existing leases (lease expiry tracking); listing status "Let"
    { let ex = null; try { ex = await sp(L("CommercialLeases") + "?$select=Id"); } catch (e) {}
      if (!ex) await sp("/_api/web/lists", { body: { __metadata: { type: "SP.List" }, Title: "CommercialLeases", BaseTemplate: 100, Description: "Commercial offers to lease and leases from the office app (lease expiry tracking)" }, headers: V });
      const hv = new Set((await sp(L("CommercialLeases") + "/fields?$select=InternalName")).value.map(f => f.InternalName));
      for (const [n, xml] of [["AgentName", `<Field Type="Text" DisplayName="AgentName" />`], ["AgentEmail", `<Field Type="Text" DisplayName="AgentEmail" Indexed="TRUE" />`], ["ListingId", `<Field Type="Number" DisplayName="ListingId" Indexed="TRUE" />`], ["BuyerId", `<Field Type="Number" DisplayName="BuyerId" />`],
        ["Tenant", `<Field Type="Text" DisplayName="Tenant" />`], ["Property", `<Field Type="Text" DisplayName="Property" MaxLength="255" />`], ["LeaseStatus", `<Field Type="Choice" DisplayName="LeaseStatus" Format="Dropdown" Indexed="TRUE"><Default>Offer to lease</Default><CHOICES>${LSTAT.map(c => `<CHOICE>${c}</CHOICE>`).join("")}</CHOICES></Field>`],
        ["LeaseStart", `<Field Type="DateTime" DisplayName="LeaseStart" Format="DateOnly" />`], ["LeaseEnd", `<Field Type="DateTime" DisplayName="LeaseEnd" Format="DateOnly" Indexed="TRUE" />`], ["Rent", `<Field Type="Number" DisplayName="Rent" />`], ["LeaseData", `<Field Type="Note" DisplayName="LeaseData" NumLines="6" RichText="FALSE" UnlimitedLengthInDocumentLibrary="TRUE" />`]])
        if (!hv.has(n)) await sp(L("CommercialLeases") + "/fields/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: V });
      await sp(L("CommercialLeases"), { body: { __metadata: { type: "SP.List" }, ReadSecurity: 2, WriteSecurity: 2 }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
      try { const sf = await sp(L("Listings") + "/fields/getbyinternalnameortitle('ListingStatus')?$select=Choices"), sc = sf.Choices || []; if (!sc.includes("Let")) await sp(L("Listings") + "/fields/getbyinternalnameortitle('ListingStatus')", { body: { __metadata: { type: "SP.FieldChoice" }, Choices: { __metadata: { type: "Collection(Edm.String)" }, results: [...new Set([...sc, "Let"])] } }, headers: { ...V, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } }); } catch (e) { console.warn("Let choice", e); } }
    // v12: Deals – the deals register from the OTP to registration; admins only (agents and visitors taken off the list)
    { let ex = null; try { ex = await sp(L("Deals") + "?$select=Id"); } catch (e) {}
      if (!ex) await sp("/_api/web/lists", { body: { __metadata: { type: "SP.List" }, Title: "Deals", BaseTemplate: 100, Description: "Deals register from the office app: OTP to registration, bond originator, bank, interest rate (admins only)" }, headers: V });
      const hv = new Set((await sp(L("Deals") + "/fields?$select=InternalName")).value.map(f => f.InternalName));
      const T = n => [n, `<Field Type="Text" DisplayName="${n}" MaxLength="255" />`], N = n => [n, `<Field Type="Number" DisplayName="${n}" />`], D = (n, ix) => [n, `<Field Type="DateTime" DisplayName="${n}" Format="DateOnly"${ix ? ' Indexed="TRUE"' : ""} />`];
      for (const [n, xml] of [D("DealDate", 1), T("LeadNo"), [`ListingId`, `<Field Type="Number" DisplayName="ListingId" Indexed="TRUE" />`], [`OfferId`, `<Field Type="Number" DisplayName="OfferId" Indexed="TRUE" />`], T("AgentName"), [`AgentEmail`, `<Field Type="Text" DisplayName="AgentEmail" Indexed="TRUE" />`], T("Buyer"), T("Seller"), N("Price"),
        ["Finance", `<Field Type="Choice" DisplayName="Finance" Format="Dropdown"><Default>Bond</Default><CHOICES>${FINS.map(c => `<CHOICE>${c}</CHOICE>`).join("")}</CHOICES></Field>`], T("Originator"), T("Consultant"), T("OriginatorRef"), T("Bank"), N("LoanAmount"), T("RateType"), N("RateMargin"), N("RateValue"), N("PrimeRate"), D("GrantDate"), T("Conveyancer"),
        ["DealStatus", `<Field Type="Choice" DisplayName="DealStatus" Format="Dropdown" Indexed="TRUE"><Default>Instruction sent</Default><CHOICES>${DSTAT.map(c => `<CHOICE>${c}</CHOICE>`).join("")}</CHOICES></Field>`], D("RegDate"),
        ["Comment", `<Field Type="Note" DisplayName="Comment" NumLines="4" RichText="FALSE" />`], T("Stage"), N("Progress"), T("NextStep"), D("NextDue"), T("BondLine"), T("AttLine"), ["CallList", `<Field Type="Note" DisplayName="CallList" NumLines="4" RichText="FALSE" />`], ["DealData", `<Field Type="Note" DisplayName="DealData" NumLines="6" RichText="FALSE" UnlimitedLengthInDocumentLibrary="TRUE" />`]])
        if (!hv.has(n)) await sp(L("Deals") + "/fields/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: V });
      const vf = (await sp(L("Deals") + "/DefaultView/ViewFields")).Items || [];
      for (const f of ["DealDate", "AgentName", "Buyer", "Price", "Finance", "Originator", "Bank", "LoanAmount", "RateValue", "DealStatus", "Stage", "Progress", "NextStep", "NextDue"]) if (!vf.includes(f)) await sp(L("Deals") + `/DefaultView/ViewFields/addviewfield('${f}')`, { method: "POST" });
      try { const dl = await sp(L("Deals") + "?$select=Id,HasUniqueRoleAssignments");
        if (!dl.HasUniqueRoleAssignments) { const LB = `/_api/web/lists(guid'${dl.Id}')`;
          await sp(LB + "/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)", { method: "POST" });
          for (const gn of ["C21 Rustenburg Vault Agents", "C21 Rustenburg Vault Visitors"]) { try { const gi = await sp(`/_api/web/sitegroups/getbyname('${gn}')?$select=Id`); await sp(LB + `/roleassignments/removeroleassignment(principalid=${gi.Id})`, { method: "POST" }); } catch (e) {} } }
      } catch (e) { console.warn("Deals permissions must be set by hand", e); } }
    localStorage.setItem("schema", SCHEMA); localStorage.setItem("hasCR", "1"); localStorage.setItem("hasLT", "1"); hasCR = true; hasLT = true;
    toast("Vault updated with the new fields");
  } catch (e) {
    console.error("schema", e);
    const d = new Date().toISOString().slice(0, 10);
    if (localStorage.getItem("schemaWarn") !== d) { localStorage.setItem("schemaWarn", d); toast(/SIGNIN|consent|AADSTS65001/i.test(e.message) ? "Vault update waiting for permission (Alex is setting this up)" : "Vault update needs attention: " + e.message.slice(0, 90), 1); }
  }
}

/* ---------------- listing status: withdraw, reactivate ---------------- */
const STATUS_LABEL = { "Awaiting checks": "With the Sales Administrator", "Withdrawal requested": "Withdrawal requested" };
const REASONS = ["Seller cancelled the mandate", "Sold privately / by another agency", "Seller no longer selling", "Mandate expired, not renewed", "Other"];
async function patchListing(id, fields, logEntry) {
  const it = PREVIEW ? DB.mem.Listings.find(x => x.ID === id) : await sp(L("Listings") + `/items(${id})?$select=IntakeData`);
  let X = {}; try { X = JSON.parse(it.IntakeData || "{}"); } catch (e) {}
  X.statusLog = [...(X.statusLog || []), { ...logEntry, by: me.name, at: new Date().toISOString() }];
  if (logEntry.status === "Withdrawal requested") X.withdrawReq = { reason: logEntry.reason, by: me.name, at: new Date().toISOString() };
  else delete X.withdrawReq;
  await DB.update("Listings", id, { ...fields, IntakeData: JSON.stringify(X) });
}
async function listingCard(id, keep) {
  if (!navigator.onLine) return toast("Needs signal", 1);
  if (!keep) { toast("Opening…"); try { await loadServer(id); } catch (e) { return toast("Could not open: " + e.message.slice(0, 100), 1); } }
  view = "card"; document.querySelector(".navbar")?.remove(); $("#hSub").textContent = title();
  const c = money(), m = S.X.m, st = S.status, wr = S.X.withdrawReq, log = S.X.statusLog || [];
  const rows = [["Status", STATUS_LABEL[st] || st], ["MOON reference", S.moon || "not yet"], ["Selling price", R(c.p)], ["Mandate", `${fmtD(m.mdate)} to ${fmtD(expiry())}`], ["Agent", S.agentName]];
  mount(() => `<div class="stack"><button class="btn wide" id="cback">← Back</button>
  <div class="card step"><h2>${esc(title())}</h2><p class="lead">${esc(S.L.Suburb)}</p>
  <table class="kv"><tbody>${rows.map(([a, b]) => `<tr><th>${esc(a)}</th><td>${esc(b || "")}</td></tr>`).join("")}</tbody></table>
  ${wr ? `<div class="note" style="margin-top:12px"><b>Withdrawal requested</b> by ${esc(wr.by)}: ${esc(wr.reason)}</div>` : ""}
  ${isAdmin || S.agentEmail === me.email ? `<h3 class="sec">Seller's private documents</h3><div class="files" id="sdocs"><p class="audit">Loading…</p></div>` : ""}
  ${log.length ? `<h3 class="sec">History</h3><div class="files">${log.map(l => `<div>${new Date(l.at).toLocaleDateString("en-ZA")} · ${esc(l.status)} · ${esc(l.by)}${l.reason ? " · " + esc(l.reason) : ""}</div>`).join("")}</div>` : ""}
  ${isCommS() && canComm() && !RENT() ? `<button class="btn pri wide" id="cPrice" style="margin-top:12px">Pricing &amp; returns (commercial)</button>` : ""}
  </div>${changeReview()}${st === "Active" && S.agentEmail === me.email && !S.X.changeReq && hasCR ? changeForm() : ""}${statusActions(st)}</div>`);
  bind();
  $("#cback").onclick = () => { S.cr = null; (cardBack || home)(); };
  sellerDocs($("#sdocs"));
  const cp = $("#cPrice"); if (cp) cp.onclick = () => { const c = CX(), L0 = S.L; commCalc({ title: title() + (L0.Suburb ? ", " + L0.Suburb : ""), addr: [title(), L0.Suburb, L0.Town].filter(Boolean).join(", "), erf: L0.ErfNumber, zoning: c.zoning, size: c.erf, bsize: c.gla, price: String(money().p || ""), units: [{ name: "Current income", m2: c.gla || "", rate: "", rent: c.grossRent || "", esc: String(C.commEsc ?? 7), expiry: "" }] }); };
  bindStatus(id, st);
}
let cardBack = null;
function statusActions(st) {
  const reasonBox = `<label class="f">Reason<select id="wreason">${REASONS.map(r => `<option>${r}</option>`).join("")}</select></label><label class="f" style="margin-top:10px">Note <span class="h">optional</span><textarea id="wnote"></textarea></label>`;
  if (isAdmin && (st === "Active" || st === "Withdrawal requested")) return `<div class="card"><h2 style="font-size:20px">Withdraw this listing</h2><p class="lead" style="margin:4px 0 12px">Withdraw it on MOON first, then mark it withdrawn here. It moves to the archive.</p>${reasonBox}<button class="btn acc wide" id="wdo" style="margin-top:12px">Mark withdrawn</button>${st === "Withdrawal requested" ? `<button class="btn wide" id="wkeep" style="margin-top:10px">Keep it Active (decline the request)</button>` : ""}</div>`;
  if (isAdmin && (st === "Withdrawn" || st === "Expired")) return `<div class="card"><h2 style="font-size:20px">Reactivate</h2><p class="lead" style="margin:4px 0 12px">For a new or renewed mandate. Make it Active on MOON as well.</p><button class="btn pri wide" id="wreact">Make Active again</button></div>`;
  if (!isAdmin && st === "Active" && S.agentEmail === me.email) return `<div class="card"><h2 style="font-size:20px">Request withdrawal</h2><p class="lead" style="margin:4px 0 12px">The Sales Administrator withdraws it on MOON and archives it here.</p>${reasonBox}<button class="btn acc wide" id="wreq" style="margin-top:12px">Send request to the Sales Administrator</button></div>`;
  return "";
}
function bindStatus(id, st) {
  const reason = () => { const r = $("#wreason").value, n = $("#wnote").value.trim(); return n ? `${r}: ${n}` : r; };
  const run = async (fields, log, msg) => { try { await patchListing(id, fields, log); toast(msg); (cardBack || home)(); } catch (e) { toast("Could not update: " + e.message.slice(0, 100), 1); } };
  const b = x => document.getElementById(x);
  if (b("wreq")) b("wreq").onclick = () => run({ ListingStatus: "Withdrawal requested" }, { status: "Withdrawal requested", reason: reason() }, "Request sent to the Sales Administrator");
  if (b("wdo")) b("wdo").onclick = () => { if (confirm("Mark this listing as withdrawn? Make sure it is withdrawn on MOON too.")) run({ ListingStatus: "Withdrawn", WithdrawnDate: new Date().toISOString(), StatusReason: reason() }, { status: "Withdrawn", reason: reason() }, "Listing withdrawn and archived"); };
  if (b("wkeep")) b("wkeep").onclick = () => run({ ListingStatus: "Active" }, { status: "Active", reason: "Withdrawal request declined" }, "Kept Active");
  if (b("wreact")) b("wreact").onclick = () => run({ ListingStatus: "Active", ActiveDate: new Date().toISOString(), WithdrawnDate: null, StatusReason: "" }, { status: "Active", reason: "Reactivated" }, "Listing is Active again");
}

/* ---------------- admin: all listings by status ---------------- */
const ALLST = ["Active", "Withdrawal requested", "Awaiting checks", "Under offer", "Sold", "Withdrawn", "Expired"];
let allSt = "Active", allType = "All";
async function allListings() {
  view = "all"; cardBack = allListings; $("#hSub").textContent = "All listings"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${adminTabs("all")}<button class="btn wide" id="ahome">← Home</button>
  <div class="card"><h2 style="font-size:22px">All listings</h2>
  <div class="chips" style="margin:10px 0 0">${["All", "Sale", "Rental"].map(t => `<button type="button" class="chip ${t === allType ? "on" : ""}" data-ty="${t}">${t === "All" ? "Sales and rentals" : t === "Sale" ? "Sales" : "Rentals"}</button>`).join("")}</div>
  <div class="chips" style="margin:10px 0 14px">${ALLST.map(s => `<button type="button" class="chip ${s === allSt ? "on" : ""}" data-st="${s}">${esc(STATUS_LABEL[s] || s)}</button>`).join("")}</div>
  <input id="afind" placeholder="Search address or agent" autocomplete="off"><div class="stack" id="al" style="margin-top:12px"><p class="audit">Loading…</p></div></div></div>`);
  $("#ahome").onclick = () => { cardBack = null; home(); }; bindTabs();
  document.querySelectorAll("[data-ty]").forEach(b => b.onclick = () => { allType = b.dataset.ty; allListings(); });
  document.querySelectorAll("[data-st]").forEach(b => b.onclick = () => { allSt = b.dataset.st; allListings(); });
  let rows = [];
  try { rows = PREVIEW ? DB.mem.Listings.filter(x => x.ListingStatus === allSt) : await DB.query("Listings", `$select=ID,Title,Suburb,PropertyType,AgentName,AskingPrice,MoonRef${hasLT ? ",ListingType" : ""}&$filter=ListingStatus eq '${allSt}'&$orderby=Modified desc&$top=500`); }
  catch (e) { $("#al").innerHTML = `<p class="err">Could not load: ${esc(e.message.slice(0, 140))}</p>`; return; }
  if (allType !== "All") rows = rows.filter(r => typeOf(r) === allType);
  const draw = q => { const f = rows.filter(r => !q || (r.Title + " " + r.Suburb + " " + r.AgentName).toLowerCase().includes(q)); $("#al").innerHTML = `<p class="audit">${f.length} listing${f.length === 1 ? "" : "s"}</p>` + f.map(r => `<div class="item" data-c="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Suburb || "")} · ${esc(r.AgentName || "")}${r.AskingPrice ? " · " + R(r.AskingPrice) : ""}${r.MoonRef ? " · MOON " + esc(r.MoonRef) : ""}</small></div>${typePill(r)}</div>`).join(""); document.querySelectorAll("[data-c]").forEach(el => el.onclick = () => listingCard(+el.dataset.c)); };
  draw(""); $("#afind").oninput = e => draw(e.target.value.trim().toLowerCase());
}

/* ---------------- change requests on Active listings (price, mandate extension, other) ---------------- */
let hasCR = false, hasLT = false;
async function checkCR() {
  if (PREVIEW) { hasLT = true; return (hasCR = true); }
  hasCR = !!localStorage.getItem("hasCR"); hasLT = !!localStorage.getItem("hasLT");
  if (hasCR && hasLT) return true;
  try { const v = (await sp(L("Listings") + "/fields?$select=InternalName&$filter=InternalName eq 'ChangeRequested' or InternalName eq 'ListingType'")).value.map(f => f.InternalName); hasCR = v.includes("ChangeRequested"); hasLT = v.includes("ListingType"); if (hasCR) localStorage.setItem("hasCR", "1"); if (hasLT) localStorage.setItem("hasLT", "1"); } catch (e) {}
  return hasCR;
}
const typeOf = r => (r && r.ListingType) || "Sale";
const typePill = r => `<span class="pill ${typeOf(r) === "Rental" ? "rent" : ""}">${typeOf(r)}</span>${commPill(r)}`;
const CHANGES = ["Price change", "Extend the mandate", "Commission change", "Details or photos", "Other"];
function changeForm() {
  const m = S.X.m, cur = money();
  const open = m.mtype === "Open";
  const cr = S.cr = S.cr || { type: "Price change", basis: "seller", price: String(cur.p || ""), comm: m.comm, expiry: addDays(expiry(), 90).toISOString().slice(0, 10), note: "", proof: null, other: "", otherPrice: "" };
  const match = cr.type === "Price change" && cr.basis === "match" && open;
  const calc = () => { const p = num(cr.price), pc = +cr.comm || 0, ex = p * pc / 100; return `<div class="calc"><div><small>Now</small><b>${R(cur.p)}</b></div><div><small>New selling price</small><b>${R(p)}</b></div><div><small>New nett to seller</small><b>${R(p - ex * 1.15)}</b></div></div>`; };
  binders.push(() => {
    $("#crt").onchange = e => { cr.type = e.target.value; listingCard(S.id, true); };
    const pr = $("#crp"), cm = $("#crc"), up = () => { $("#crcalc").innerHTML = calc(); };
    if (pr) pr.oninput = () => { cr.price = pr.value; up(); };
    if (cm) cm.onchange = () => { cr.comm = cm.value; up(); };
    const ex = $("#cre"); if (ex) ex.onchange = () => { cr.expiry = ex.value; };
    $("#crn").oninput = e => { cr.note = e.target.value; };
    document.querySelectorAll("[data-basis]").forEach(b => b.onclick = () => { cr.basis = b.dataset.basis; listingCard(S.id, true); });
    const pf = $("#crproof"); if (pf) pf.onchange = async () => { const f = pf.files[0]; if (!f) return; const s2 = await shrink(f, 0); cr.proof = s2 ? new File([s2], `proof-${Date.now()}.jpg`, { type: "image/jpeg" }) : null; listingCard(S.id, true); };
    const oa = $("#crother"); if (oa) oa.oninput = () => { cr.other = oa.value; };
    const op = $("#crop"); if (op) op.oninput = () => { cr.otherPrice = op.value; cr.price = op.value; const p2 = $("#crp"); if (p2) p2.value = op.value; up(); };
    $("#crsend").onclick = sendChange;
  });
  const t = cr.type, money2 = t === "Price change" || t === "Commission change";
  return `<div class="card"><h2 style="font-size:20px">Request a change</h2><p class="lead" style="margin:4px 0 12px">The Sales Administrator updates MOON, then the listing here.</p>
  <label class="f">What must change?<select id="crt">${CHANGES.map(c => `<option ${c === t ? "selected" : ""}>${c}</option>`).join("")}</select></label>
  ${t === "Price change" && open ? `<div class="seg" style="margin-top:12px"><button type="button" data-basis="seller" aria-pressed="${cr.basis !== "match"}"><b>Seller's instruction</b><span>Seller approves the new price</span></button><button type="button" data-basis="match" aria-pressed="${cr.basis === "match"}"><b>Match another agency</b><span>Open mandate · photo proof needed</span></button></div>` : ""}
  ${match ? `<div class="grid" style="margin-top:12px"><label class="f">Other agency<input id="crother" value="${esc(cr.other)}" placeholder="e.g. Pam Golding"></label><label class="f">Their asking price (R)<input id="crop" inputmode="numeric" value="${esc(cr.otherPrice)}"></label></div>
  <label class="f" style="margin-top:12px">Photo or screenshot of their listing <span class="h">required</span><input id="crproof" type="file" accept="image/*"></label>${cr.proof ? `<div class="thumbs"><figure><img src="${URL.createObjectURL(cr.proof)}" alt="Proof"><figcaption>Proof</figcaption></figure></div>` : `<p class="err" style="margin:6px 0 0">No photo, no change.</p>`}` : ""}
  ${money2 ? `<div class="grid" style="margin-top:12px">${t === "Price change" ? `<label class="f">New selling price (R)<input id="crp" inputmode="numeric" value="${esc(cr.price)}"></label>` : ""}<label class="f">Commission %<select id="crc">${COMMS.map(c => `<option ${c === String(cr.comm) ? "selected" : ""}>${c}</option>`).join("")}</select></label></div><div id="crcalc">${calc()}</div>` : ""}
  ${t === "Extend the mandate" ? `<label class="f" style="margin-top:12px">New expiry date<input id="cre" type="date" value="${esc(cr.expiry)}"></label>` : ""}
  <label class="f" style="margin-top:12px">${t === "Details or photos" || t === "Other" ? "What must change?" : "Note"} <span class="h">${t === "Details or photos" || t === "Other" ? "" : "optional"}</span><textarea id="crn">${esc(cr.note)}</textarea></label>
  ${t === "Details or photos" || t === "Other" || match ? "" : `${pad("chg", "Seller signs to approve the change")}<p class="audit">The seller's signature is the written instruction for the change. If the seller is not with you, attach their signed letter or email after sending.</p>`}
  <button class="btn acc wide" id="crsend" style="margin-top:12px">Send to the Sales Administrator</button></div>`;
}
async function sendChange() {
  const cr = S.cr, t = cr.type;
  if (t === "Price change" && !num(cr.price)) return toast("Fill in the new price", 1);
  const match = t === "Price change" && cr.basis === "match" && S.X.m.mtype === "Open";
  if (match && !cr.proof) return toast("Add a photo of the other agency's listing. No photo, no change.", 1);
  if (match && !cr.other.trim()) return toast("Which agency?", 1);
  if ((t === "Details or photos" || t === "Other") && !cr.note.trim()) return toast("Say what must change", 1);
  const req = { type: t, note: cr.note.trim(), by: me.name, at: new Date().toISOString() };
  if (t === "Price change") { req.price = num(cr.price); req.comm = cr.comm; if (match) { req.basis = "match"; req.other = cr.other.trim(); req.otherPrice = num(cr.otherPrice); } }
  if (t === "Commission change") req.comm = cr.comm;
  if (t === "Extend the mandate") req.expiry = cr.expiry;
  try {
    const sg = S.pendingSig && S.pendingSig.chg;
    if (match) { await DB.attach("Listings", S.id, cr.proof); req.proof = cr.proof.name; }
    if (sg) { const name = `sig-change-${Date.now()}.png`; await DB.attach("Listings", S.id, dataUrlFile(sg.url, name)); req.sig = name; delete S.pendingSig.chg; }
    await patchX(S.id, X => { X.changeReq = req; }, { ChangeRequested: true }, { status: "Change requested", reason: describeChange(req) });
    S.cr = null; toast("Change sent to the Sales Administrator"); (cardBack || home)();
  } catch (e) { toast("Could not send: " + e.message.slice(0, 100), 1); }
}
function describeChange(r) {
  if (r.type === "Price change") return `Price to ${R(r.price)} at ${r.comm}%` + (r.basis === "match" ? ` · matching ${r.other} at ${R(r.otherPrice)}` : "") + (r.note ? ` · ${r.note}` : "");
  if (r.type === "Commission change") return `Commission to ${r.comm}%` + (r.note ? ` · ${r.note}` : "");
  if (r.type === "Extend the mandate") return `Mandate extended to ${fmtD(r.expiry)}` + (r.note ? ` · ${r.note}` : "");
  return r.type + ": " + r.note;
}
async function patchX(id, fn, fields, log) {
  const it = PREVIEW ? DB.mem.Listings.find(x => x.ID === id) : await sp(L("Listings") + `/items(${id})?$select=IntakeData`);
  let X = {}; try { X = JSON.parse(it.IntakeData || "{}"); } catch (e) {}
  fn(X); X.statusLog = [...(X.statusLog || []), { ...log, by: me.name, at: new Date().toISOString() }];
  await DB.update("Listings", id, { ...fields, IntakeData: JSON.stringify(X) });
  return X;
}
function changeReview() {
  const r = S.X.changeReq; if (!r) return "";
  binders.push(() => {
    $("#capply").onclick = async () => {
      if (!confirm("Is the change done on MOON? Apply it to the listing here?")) return;
      const f = { ChangeRequested: false };
      if (r.price) { const ex = r.price * (+r.comm) / 100; Object.assign(f, { AskingPrice: r.price, NettToSeller: Math.round(r.price - ex * 1.15), CommissionPct: +r.comm }); }
      else if (r.comm) { const p = money().p, ex = p * (+r.comm) / 100; Object.assign(f, { CommissionPct: +r.comm, NettToSeller: Math.round(p - ex * 1.15) }); }
      if (r.expiry) f.MandateExpiry = new Date(r.expiry).toISOString();
      try {
        await patchX(S.id, X => { X.m = X.m || {}; if (r.price) { X.priceHistory = [...(X.priceHistory || []), { from: money().p, to: r.price, at: new Date().toISOString() }]; X.m.pmode = "Selling price"; X.m.price = String(r.price); } if (r.comm) X.m.comm = String(r.comm); if (r.expiry) X.m.expiry = r.expiry; X.changes = [...(X.changes || []), { ...r, appliedBy: me.name, appliedAt: new Date().toISOString() }]; delete X.changeReq; }, f, { status: "Changed", reason: describeChange(r) });
        toast("Listing updated"); (cardBack || home)();
      } catch (e) { toast("Could not update: " + e.message.slice(0, 100), 1); }
    };
    $("#cdecl").onclick = async () => { const why = prompt("Why is the change declined? The agent sees this.") ; if (why === null) return; try { await patchX(S.id, X => { delete X.changeReq; }, { ChangeRequested: false }, { status: "Change declined", reason: why || describeChange(r) }); toast("Declined"); (cardBack || home)(); } catch (e) { toast("Could not update", 1); } };
    document.querySelectorAll("[data-dl]").forEach(b => b.onclick = () => dl([b.dataset.dl]));
  });
  return `<div class="card"><h2 style="font-size:20px">Change requested</h2><p class="lead" style="margin:4px 0 12px">By ${esc(r.by)} on ${new Date(r.at).toLocaleString("en-ZA")}</p>
  <div class="note"><b>${esc(r.type)}:</b> ${esc(describeChange(r))}</div>
  ${r.proof ? `<p class="audit" style="margin-top:8px">Matching another agency on an open mandate. Proof: <button type="button" class="linkb" data-dl="${esc(r.proof)}">view photo</button></p>` : r.sig ? `<p class="audit" style="margin-top:8px">Seller signed the instruction: <button type="button" class="linkb" data-dl="${esc(r.sig)}">view signature</button></p>` : `<p class="audit" style="margin-top:8px">No seller signature in the app. Check for a signed letter or email before applying.</p>`}
  ${isAdmin ? `<button class="btn acc wide" id="capply" style="margin-top:12px">Done on MOON · apply the change</button><button class="btn wide" id="cdecl" style="margin-top:10px">Decline</button>` : ""}</div>`;
}

/* ---------------- property register ----------------
   Every property on the Rustenburg valuation roll, browsable by suburb › street › number (or stand),
   with a search box. Property facts come from the vault (Sales › Property Register › 6 App data).
   Owner details sit in the restricted folder (5 Owners (restricted) › App owners): SharePoint only
   lets Alex and Cathy open it, so only they see the "Show owner" button. Every owner view is logged. */
const REG_DIR = "/sites/vault/Sales/Property Register/6 App data/";
const OWN_DIR = "/sites/vault/Sales/Property Register/5 Owners (restricted)/App owners/";
const REG_ROOT = "/sites/vault/Sales/Property Register/";
const REG = { idx: null, sub: new Map(), own: new Map(), search: null, ownSearch: null, canOwn: null, cur: {}, stack: [] };
if (PREVIEW) { window.__REG = REG; window.__norm = s => norm(s); }
const COLS = { id: 0, ext: 1, erf: 2, ptn: 3, unit: 4, scheme: 5, stno: 6, street: 7, addr: 8, zoning: 9, category: 10, size: 11, value: 12, lastSale: 13, lastPrice: 14, sdfUnits: 15, deed: 16, regDate: 17, sg: 18, purchDate: 19, purchPrice: 20 };
async function regFile(path, ver) {
  const url = C.site + `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(path.replace(/'/g, "''"))}')/$value`;
  const key = "https://reg.cache/" + encodeURIComponent(path) + "?v=" + (ver || "");
  let cache = null; try { cache = await caches.open("c21-register"); const hit = await cache.match(key); if (hit) return hit.json(); } catch (e) {}
  if (PREVIEW) throw new Error("Preview has no vault data");
  // online: through the office service, which compresses the file (about 8 times less data); falls back to SharePoint directly
  const rel = path.startsWith(REG_ROOT) && /^(6 App data\/reg-[a-z0-9-]+\.json|5 Owners \(restricted\)\/App owners\/(own-[a-z0-9-]+|access)\.json)$/.test(path.slice(REG_ROOT.length)) ? path.slice(REG_ROOT.length) : "";
  let r = null;
  if (rel && C.applyApi) try { r = await fetch(C.applyApi + "/api/reg/file?p=" + encodeURIComponent(rel), { headers: { Authorization: "Bearer " + await token() } }); if (r.status >= 500) r = null; } catch (e) { r = null; }
  if (!r) r = await fetch(url, { headers: { Authorization: "Bearer " + await token() } });
  if (!r.ok) { const e = new Error(r.status === 403 || r.status === 401 || r.status === 404 ? "NOACCESS" : r.status + " " + (await r.text()).slice(0, 200)); e.status = r.status; throw e; }
  const tx = await r.text();
  try { if (cache && ver) await cache.put(key, new Response(tx, { headers: { "Content-Type": "application/json" } })); } catch (e) {}
  return JSON.parse(tx);
}
async function regIndex() {
  if (REG.idx) return REG.idx;
  try { REG.idx = await regFile(REG_DIR + "reg-index.json"); localStorage.setItem("regIdx", JSON.stringify(REG.idx)); }
  catch (e) { const c = localStorage.getItem("regIdx"); if (c) REG.idx = JSON.parse(c); else throw e; }
  return REG.idx;
}
async function regSuburb(k) {
  if (REG.sub.has(k)) return REG.sub.get(k);
  const d = await regFile(REG_DIR + `reg-${k}.json`, REG.idx && REG.idx.v);
  REG.sub.set(k, d.rows); return d.rows;
}
async function regMine() {
  if (REG.mine !== undefined) return REG.mine;
  try { REG.mine = await regFile(REG_DIR + "reg-mine.json", REG.idx && REG.idx.v); } catch (e) { REG.mine = null; }
  return REG.mine;
}
const mineOf = id => REG.mine && REG.mine[String(id)];
const mineSq = (m, cls = "") => m ? `<i class="mn ${m[1] === 2 ? "sh" : ""} ${cls}" title="${m[1] === 2 ? "Shared with mine: " : "Mine-owned: "}${esc(m[0])}"></i>` : "";
const mineList = l => l.map(r => mineOf(r[COLS.id])).filter(Boolean);
async function regFeat() {
  if (REG.feat !== undefined) return REG.feat;
  try { REG.feat = await regFile(REG_DIR + "reg-feat.json", REG.idx && REG.idx.v); } catch (e) { REG.feat = null; }
  return REG.feat;
}
const featLine = f => [f[3] && f[3] + " bed", f[4] && f[4] + " bath", f[5] && f[5] + " lounge" + (f[5] > 1 ? "s" : ""), f[8] && f[8] + " garage" + (f[8] > 1 ? "s" : ""),
  (f[9] || 0) + (f[10] || 0) ? (f[9] || 0) + (f[10] || 0) + " parking" : "", f[7] && "pool", f[11] && (f[11] > 1 ? f[11] + " flatlets" : "flatlet"), f[12] && f[12].toLocaleString("en-ZA") + " m² floor"].filter(Boolean).join(" · ");
async function canSeeOwners() {
  if (VA) return (REG.canOwn = false);
  if (REG.canOwn !== null) return REG.canOwn;
  try { await regFile(OWN_DIR + "access.json"); REG.canOwn = true; } catch (e) { REG.canOwn = false; }
  return REG.canOwn;
}
async function regOwners(k) {
  if (REG.own.has(k)) return REG.own.get(k);
  const d = await regFile(OWN_DIR + `own-${k}.json`, REG.idx && REG.idx.v); REG.own.set(k, d); return d;
}
/* which properties have a phone number (Alex and Cathy only): own-flags.json = {suburb: {id: "h"|"m"|"l"}} */
async function regFlags() {
  if (REG.flags !== undefined) return REG.flags;
  if (!(await canSeeOwners())) return (REG.flags = null);
  try { REG.flags = await regFile(OWN_DIR + "own-flags.json", REG.idx && REG.idx.v); } catch (e) { REG.flags = null; }
  if (REG.flags) { try { REG.occ = await regFile(OWN_DIR + "own-occ.json", REG.idx && REG.idx.v); } catch (e) { REG.occ = {}; }
    try { REG.occMarks = (await readJ(ODIR + "_index.json")) || {}; } catch (e) { REG.occMarks = {}; } }
  if (REG.flags) try { const vi = await readJ(VDIR + "_index.json"); if (vi) for (const [pid, x] of Object.entries(vi)) if (x.s === "ok") { (REG.flags[x.k] = REG.flags[x.k] || {})[pid] = "v"; } } catch (e) {}
  return REG.flags;
}
const ODIR = OWN_DIR + "Occupancy/";
const OCC_TXT = { tenant: "Tenant", owner: "Owner lives there", vacant: "Vacant" };
function occOf(k, id) {
  const m = REG.occMarks && REG.occMarks[String(id)];
  if (m) return m.s === "tenant" ? ["r", "Marked tenant-occupied by " + m.by + ", " + fmtD(m.at.slice(0, 10)), m] : [m.s === "owner" ? "o" : "v", (m.s === "owner" ? "Marked owner-occupied" : "Marked vacant") + " by " + m.by + ", " + fmtD(m.at.slice(0, 10)), m];
  return REG.occ && REG.occ[k] && REG.occ[k][String(id)] || null;
}
const isRent = (k, id) => { const o = occOf(k, id); return !!o && "rlp".includes(o[0]); };
const occSq = o => o && "rlp".includes(o[0]) ? `<i class="oc ${o[0]}" title="${esc(o[1])}"></i>` : "";
const bestOcc = (k, l) => l.map(r => occOf(k, r[COLS.id])).filter(o => o && "rlp".includes(o[0])).sort((x, y) => "rlp".indexOf(x[0]) - "rlp".indexOf(y[0]))[0];
const passF = (k, l) => (!REG.phOnly || bestLv(k, l)) && (!REG.rentOnly || bestOcc(k, l));
const phLv = (k, id) => REG.flags && REG.flags[k] && REG.flags[k][String(id)] || "";
const bestLv = (k, list) => list.map(r => phLv(k, r[COLS.id])).filter(Boolean).sort((x, y) => "vhml".indexOf(x) - "vhml".indexOf(y))[0] || "";
const phDot = lv => lv ? `<i class="phd ${lv}" title="${lv === "v" ? "Number verified by phone" : lv === "h" ? "Number on file (same ID)" : lv === "m" ? "Number on file (name match)" : "Possible number (check)"}"></i>` : "";
const phToggle = (n, nr) => REG.flags ? `${n ? `<label class="phonly"><input type="checkbox" id="rgPh" ${REG.phOnly ? "checked" : ""}> Only show the ${n} with a phone number</label>` : ""}${nr ? `<label class="phonly"><input type="checkbox" id="rgRt" ${REG.rentOnly ? "checked" : ""}> Only show the ${nr} rented or likely rented</label>` : ""}<p class="phonly"><span class="phkey"><i class="oc r"></i>rented <i class="oc l"></i>likely rented <i class="oc p"></i>maybe (company/trust) <i class="mn"></i>mine-owned <i class="phd v"></i>verified <i class="phd h"></i>same ID <i class="phd m"></i>name <i class="phd l"></i>check</span></p>` : "";
function phBind(redraw) { const c = $("#rgPh"); if (c) c.onchange = () => { REG.phOnly = c.checked; redraw(); }; const t = $("#rgRt"); if (t) t.onchange = () => { REG.rentOnly = t.checked; redraw(); }; }
const subName = k => ((REG.idx && REG.idx.suburbs.find(s => s.k === k)) || {}).name || k;
const numKey = v => { const m = String(v || "").match(/^(\d+)(.*)$/); return m ? [+m[1], m[2]] : [1e9, String(v || "")]; };
const byNum = (a, b) => { const x = numKey(a), y = numKey(b); return x[0] - y[0] || x[1].localeCompare(y[1]); };
const rLabel = r => r[COLS.unit] ? `Unit ${r[COLS.unit]}${r[COLS.scheme] ? " " + r[COLS.scheme] : ""}` : (r[COLS.stno] && r[COLS.street] ? `${r[COLS.stno]} ${r[COLS.street]}` : `Erf ${r[COLS.erf]}${r[COLS.ptn] ? "/" + r[COLS.ptn] : ""}`);
const erfLabel = r => `Erf ${r[COLS.erf]}${r[COLS.ptn] ? " portion " + r[COLS.ptn] : ""}`;
const regBar = (crumbs) => `<div class="regbar"><button class="btn" id="rgBack">←</button><div class="crumbs">${crumbs.map((c, i) => i < crumbs.length - 1 ? `<button type="button" class="linkb" data-crumb="${i}">${esc(c[0])}</button> › ` : `<b>${esc(c[0])}</b>`).join("")}</div></div>
  <div class="regsearch"><input id="rgQ" type="search" placeholder="Search: 17 sysie, erf 918, a suburb${REG.canOwn ? ", an owner" : ""}" autocomplete="off" value="${esc(REG.q || "")}"><div id="rgRes"></div></div>`;
function regBind(crumbs) {
  // Back = the screen you were actually on (and its search), not one level up the breadcrumbs
  const key = crumbs.map(c => c[0]).join(" › "), st = REG.stack, top = st[st.length - 1];
  if (top && top.key === key) top.fn = crumbs[crumbs.length - 1][1]; else { st.push({ key, fn: crumbs[crumbs.length - 1][1], q: "" }); if (st.length > 40) st.shift(); }
  $("#rgBack").onclick = () => {
    st.pop(); const prev = st.pop();
    if (prev) { REG.q = prev.q || ""; prev.fn(); } else (crumbs.length > 1 ? crumbs[crumbs.length - 2][1] : home)();
  };
  document.querySelectorAll("[data-crumb]").forEach(b => b.onclick = () => crumbs[+b.dataset.crumb][1]());
  const q = $("#rgQ"); let h;
  q.oninput = () => { clearTimeout(h); h = setTimeout(() => regSearch(q.value), 180); };
  if (REG.q) regSearch(REG.q);
}

/* search */
const SYN = [[/\blaan\b/g, "avenue"], [/\bstraat\b/g, "street"], [/\bstr\b/g, "street"], [/\bst\b/g, "street"], [/\bave?\b/g, "avenue"], [/\brd\b/g, "road"], [/\bweg\b/g, "road"], [/\brylaan\b/g, "drive"], [/\bdr\b/g, "drive"], [/\bsingel\b/g, "crescent"], [/\bcres\b/g, "crescent"], [/\bext\.?\s*(\d+)/g, "ext $1"], [/\bx\s*0*(\d+)/g, "ext $1"]];
const norm = s => { s = " " + String(s || "").toLowerCase().replace(/[^a-z0-9 ]+/g, " ") + " "; SYN.forEach(([a, b]) => s = s.replace(a, b)); return s.replace(/\s+/g, " ").trim(); };
async function loadSearch() {
  if (REG.search) return REG.search;
  const v = REG.idx && REG.idx.v;
  const parts = await Promise.all(["reg-search-1.json", "reg-search-2.json"].map(f => regFile(REG_DIR + f, v)));
  REG.search = parts.flat().map(x => [x[0], x[1], x[2], norm(x[2] + " " + subName(x[1]))]);
  return REG.search;
}
// online search and single-property lookup through the office's Cloudflare service (no big downloads on the phone)
const regOnlineOk = () => !!C.applyApi && navigator.onLine && !PREVIEW;
async function regApiGet(path) {
  const r = await fetch(C.applyApi + path, { headers: { Authorization: "Bearer " + await token() } });
  const j = await r.json().catch(() => ({})); if (!r.ok) { const e = new Error(j.error || "register " + r.status); e.status = r.status; throw e; } return j;
}
async function regQuery(qv, n) {
  if (regOnlineOk()) try { const j = await regApiGet(`/api/reg/search?q=${encodeURIComponent(qv)}&n=${n || 40}`); return { subs: j.subs, hits: j.hits, total: j.total, own: j.own || [] }; } catch (e) { if (e.status === 403) throw new Error("NOACCESS"); console.warn("online search", e); }
  // offline (or the service is down): search the files on this phone
  const idx = await loadSearch(), q = norm(qv), toks = q.split(" "), nums = toks.filter(t => /^\d+[a-z]?$/.test(t)), words = toks.filter(t => !/^\d+[a-z]?$/.test(t)), hits = [];
  for (const r of idx) { const t = r[3]; if (!words.every(w => t.includes(w))) continue; if (nums.length && !nums.every(x => new RegExp("(^| )" + x + "( |$)").test(t))) continue; hits.push([nums.length && new RegExp("^" + nums[0] + " ").test(t) ? 0 : 1, r]); if (hits.length > 400) break; }
  hits.sort((a, b) => a[0] - b[0]);
  const subs = nums.length ? [] : (REG.idx.suburbs || []).filter(s => words.length && words.every(w => norm(s.name).includes(w))).slice(0, 4);
  let own = []; if (REG.canOwn && words.length && !nums.length) { const os = await loadOwnSearch(); if (os) for (const r of os) { if (words.every(w => r[2].includes(w))) { own.push(r); if (own.length > 30) break; } } }
  return { subs, hits: hits.slice(0, n || 40).map(h => h[1]), total: hits.length, own };
}
async function regRow(k, id) {
  if (REG.sub.has(k)) return REG.sub.get(k).find(x => String(x[COLS.id]) === String(id));
  if (regOnlineOk()) try { return (await regApiGet(`/api/reg/prop?k=${encodeURIComponent(k)}&id=${encodeURIComponent(id)}`)).row; } catch (e) { if (e.status === 404) return null; console.warn("online property", e); }
  return (await regSuburb(k)).find(x => String(x[COLS.id]) === String(id));
}
async function loadOwnSearch() {
  if (REG.ownSearch || !REG.canOwn) return REG.ownSearch;
  try { REG.ownSearch = (await regFile(OWN_DIR + "own-search.json", REG.idx && REG.idx.v)).map(x => [x[0], x[1], norm(x[2])]); } catch (e) { REG.ownSearch = []; }
  return REG.ownSearch;
}
async function regSearch(qv) {
  REG.q = qv; const box = $("#rgRes"); if (!box) return;
  const q = norm(qv);
  if (q.length < 2) { box.innerHTML = ""; return; }
  box.innerHTML = `<p class="audit">Searching…</p>`;
  let F; try { F = await regQuery(qv, 40); } catch (e) { box.innerHTML = `<p class="err">Could not search: ${esc(e.message === "NOACCESS" ? "your account can't open the register" : e.message.slice(0, 80))}</p>`; return; }
  if (REG.q !== qv) return;
  const subs = F.subs, own = F.own, hits = { length: F.total };
  const top = F.hits;
  box.innerHTML = `<div class="suggest reg">${subs.map(s => `<button data-sub="${esc(s.k)}"><b>${esc(s.name)}</b> <small>suburb · ${s.n.toLocaleString("en-ZA")} properties</small></button>`).join("")}
    ${top.map(r => `<button data-hit="${esc(r[0])}" data-k="${esc(r[1])}"><b>${esc(r[2].split(" · ")[0])}</b> <small>${esc(r[2].split(" · ").slice(1).join(" · "))} · ${esc(subName(r[1]))}</small></button>`).join("")}
    ${own.map(r => `<button data-hit="${esc(r[0])}" data-k="${esc(r[1])}"><b>${esc(r[2].toUpperCase())}</b> <small>owner · ${esc(subName(r[1]))}</small></button>`).join("")}
    ${!subs.length && !top.length && !own.length ? `<p class="audit" style="padding:12px">Nothing found. Try only the number and street name, e.g. "17 sysie", or "erf 918".</p>` : ""}
    ${hits.length > 40 ? `<p class="audit" style="padding:8px 12px">Showing 40 of ${hits.length > 400 ? "400+" : hits.length}. Add more of the address to narrow it down.</p>` : ""}</div>`;
  const keepQ = () => { const t = REG.stack[REG.stack.length - 1]; if (t) t.q = REG.q; REG.q = ""; };
  box.querySelectorAll("[data-sub]").forEach(b => b.onclick = () => { keepQ(); regSub(b.dataset.sub); });
  box.querySelectorAll("[data-hit]").forEach(b => b.onclick = () => { keepQ(); regProp(b.dataset.k, b.dataset.hit); });
}

/* screens */
async function register() {
  view = "register"; cardBack = null; $("#hSub").textContent = "Property register"; document.querySelector(".navbar")?.remove();
  $("#app").innerHTML = `<p class="audit">Loading the register…</p>`;
  try { await regIndex(); } catch (e) { $("#app").innerHTML = `<div class="card"><h2>Register not available</h2><p class="lead">${e.message === "NOACCESS" ? "Your account can't open the register files in the vault yet. Ask Alex for access." : esc(e.message)}</p><button class="btn" id="rgH">← Home</button></div>`; $("#rgH").onclick = home; return; }
  canSeeOwners().then(ok => { const q = $("#rgQ"); if (ok && q) q.placeholder = "Search: 17 sysie, erf 918, a suburb, an owner"; });
  const crumbs = [["Register", register]];
  const tot = REG.idx.suburbs.reduce((a, s) => a + s.n, 0);
  await Promise.all([regFlags(), regMine()]); const fc = k => REG.flags && REG.flags[k] ? Object.keys(REG.flags[k]).length : 0;
  $("#app").innerHTML = `<div class="stack">${regBar(crumbs)}
    <button type="button" class="btn wide" id="rgFind">Find by suburb and erf size</button>
    <p class="audit" style="margin:0">${tot.toLocaleString("en-ZA")} properties · Rustenburg valuation roll (30 June 2025) with sales registered up to ${esc(REG.idx.salesTo || "Sep 2026")}</p>
    <div class="stack" id="rgList">${REG.idx.suburbs.map(s => `<div class="item" data-sub="${esc(s.k)}"><div><b>${esc(s.name)}</b><small>${s.mode === "stand" ? "by stand number" : s.mode === "mixed" ? "streets and stand numbers" : "streets"}${s.ext.length > 1 ? " · " + s.ext.length + " extensions" : ""}${fc(s.k) ? ` · <span class="phn"><i class="phd h"></i>${fc(s.k).toLocaleString("en-ZA")} with a number</span>` : ""}</small></div><span class="pill">${s.n.toLocaleString("en-ZA")}</span></div>`).join("")}</div></div>`;
  regBind(crumbs);
  document.querySelectorAll("#rgList [data-sub]").forEach(el => el.onclick = () => regSub(el.dataset.sub));
  $("#rgFind").onclick = () => regFind();
}
/* Address finder: suburb + erf size (e.g. from an advert) -> the few properties that match */
REG.find = { k: "", ext: "", size: "", tol: "1", kind: "home" };
function lastSaleHtml(r) {
  const sz = r[COLS.size], pm = (p) => sz && p && !r[COLS.unit] ? ` <span class="audit">(${R(Math.round(p / sz))}/m²)</span>` : "";
  const loomP = r[COLS.lastPrice], rollP = r[COLS.purchPrice];
  if (r[COLS.lastSale] && loomP > 0) return `<b>${R(loomP)}</b>${pm(loomP)}<br><span class="audit">registered ${esc(fmtD(r[COLS.lastSale]))} · LOOM</span>`;
  if (rollP) return `<b>${R(rollP)}</b>${pm(rollP)}<br><span class="audit">bought ${esc(fmtD(r[COLS.purchDate]))} · valuation roll</span>${r[COLS.lastSale] ? `<br><span class="audit">transfer registered ${esc(fmtD(r[COLS.lastSale]))}, price not disclosed (LOOM)</span>` : ""}`;
  if (r[COLS.lastSale]) return `Price not disclosed<br><span class="audit">transfer registered ${esc(fmtD(r[COLS.lastSale]))} · LOOM (often a family, estate or part-share transfer)</span>`;
  return `Not on record<br><span class="audit">no sale in the valuation roll or in LOOM since Sep 2023${r[COLS.regDate] ? " · on title since " + esc(fmtD(r[COLS.regDate])) : ""}</span>`;
}
async function regFind(run) {
  view = "register"; const F = REG.find;
  const crumbs = [["Register", register], ["Find by size", () => regFind(!!F.size)]];
  const subs = REG.idx.suburbs, s = subs.find(x => x.k === F.k);
  $("#app").innerHTML = `<div class="stack">${regBar(crumbs)}<h2>Find by suburb and erf size</h2>
    <p class="lead" style="margin:0">For an advert that gives the suburb and erf size: the register lists the properties that size, closest first.</p>
    <div class="card"><div class="grid">
      <label class="f">Suburb<select id="fdSub"><option value="">Choose…</option>${subs.map(x => `<option value="${esc(x.k)}" ${x.k === F.k ? "selected" : ""}>${esc(x.name)}</option>`).join("")}</select></label>
      <label class="f">Extension <span class="h">optional</span><select id="fdExt"><option value="">All extensions</option>${s && s.ext.length > 1 ? s.ext.map(e => `<option ${e === F.ext ? "selected" : ""}>${esc(e)}</option>`).join("") : ""}</select></label>
      <label class="f">Erf size (m²)<input id="fdSize" type="number" inputmode="decimal" value="${esc(F.size)}" placeholder="e.g. 1015"></label>
      <label class="f">How close<select id="fdTol">${[["0", "Exact"], ["1", "Within 1%"], ["3", "Within 3%"], ["5", "Within 5%"], ["10", "Within 10%"]].map(([v, t]) => `<option value="${v}" ${v === F.tol ? "selected" : ""}>${t}</option>`).join("")}</select></label>
      <label class="f">Type<select id="fdKind">${[["home", "Houses (full title)"], ["vacant", "Vacant land"], ["unit", "Sectional title units"], ["all", "Everything"]].map(([v, t]) => `<option value="${v}" ${v === F.kind ? "selected" : ""}>${t}</option>`).join("")}</select></label>
    </div><button type="button" class="btn acc wide" id="fdGo" style="margin-top:12px">Find</button></div>
    <div id="fdRes"></div></div>`;
  regBind(crumbs);
  const read = () => { F.k = $("#fdSub").value; F.ext = $("#fdExt").value; F.size = $("#fdSize").value; F.tol = $("#fdTol").value; F.kind = $("#fdKind").value; };
  $("#fdSub").onchange = () => { read(); F.ext = ""; regFind(false); };
  $("#fdGo").onclick = () => { read(); go(); };
  $("#fdSize").onkeydown = e => { if (e.key === "Enter") { read(); go(); } };
  async function go() {
    const box = $("#fdRes"), size = parseFloat(String(F.size).replace(",", "."));
    if (!F.k) return toast("Choose a suburb", 1); if (!(size > 0)) return toast("Fill in the erf size", 1);
    box.innerHTML = `<p class="audit">Searching…</p>`;
    let rows; try { rows = await regSuburb(F.k); await Promise.all([regFlags(), regMine()]); } catch (e) { box.innerHTML = `<p class="err">Could not load: ${esc(e.message.slice(0, 80))}</p>`; return; }
    const tol = Math.max(+F.tol / 100 * size, +F.tol ? 1 : 0.5);
    const kindOk = r => { const c = (r[COLS.category] || "").toUpperCase(), unit = !!r[COLS.unit], vac = /VACANT/.test(c);
      return F.kind === "all" || (F.kind === "unit" ? unit : F.kind === "vacant" ? !unit && vac : !unit && !vac); };
    const hits = rows.filter(r => r[COLS.size] && Math.abs(r[COLS.size] - size) <= tol && (!F.ext || r[COLS.ext] === F.ext) && kindOk(r))
      .sort((x, y) => Math.abs(x[COLS.size] - size) - Math.abs(y[COLS.size] - size) || (x[COLS.addr] || "").localeCompare(y[COLS.addr] || ""));
    const k = F.k;
    box.innerHTML = !hits.length ? `<div class="note">Nothing that size in ${esc(subName(k))}${F.ext ? " (" + esc(F.ext) + ")" : ""}. Try "Within 3%" or "All extensions" – adverts often round the size.</div>`
      : `<p class="audit" style="margin:4px 0 8px">${hits.length} propert${hits.length === 1 ? "y" : "ies"} ${+F.tol ? "within " + F.tol + "% of" : "of exactly"} ${size.toLocaleString("en-ZA")} m²${hits.length > 60 ? " – showing the closest 60; narrow it with the extension or Exact" : ""}</p>
      <div class="stack">${hits.slice(0, 60).map(r => { const m = mineOf(r[COLS.id]), lv = phLv(k, r[COLS.id]), o = occOf(k, r[COLS.id]);
        return `<div class="item" data-fp="${esc(r[COLS.id])}"><div><b>${esc(rLabel(r))}</b><small>${esc(erfLabel(r))} · ${esc(r[COLS.ext])}${r[COLS.value] ? " · " + R(r[COLS.value]) : ""}${r[COLS.lastPrice] > 0 ? " · sold " + esc(String(r[COLS.lastSale]).slice(0, 4)) + " for " + R(r[COLS.lastPrice]) : r[COLS.purchPrice] ? " · bought " + esc(String(r[COLS.purchDate]).slice(0, 4)) + " for " + R(r[COLS.purchPrice]) : ""}</small>
        ${m || lv || (o && "rlp".includes(o[0])) ? `<small>${mineSq(m)}${m ? esc(m[0]) + " " : ""}${phDot(lv)}${lv ? "number on file " : ""}${occSq(o)}${o && "rlp".includes(o[0]) ? esc(o[0] === "r" ? "rented" : "likely rented") : ""}</small>` : ""}</div><span class="pill">${r[COLS.size].toLocaleString("en-ZA")} m²</span></div>`; }).join("")}</div>`;
    box.querySelectorAll("[data-fp]").forEach(el => el.onclick = () => regProp(k, el.dataset.fp));
  }
  if (run) go();
}
async function regSub(k, ext) {
  view = "register"; const s = REG.idx.suburbs.find(x => x.k === k);
  $("#app").innerHTML = `<p class="audit">Loading ${esc(s.name)}…</p>`;
  let rows; try { rows = await regSuburb(k); } catch (e) { return toast("Could not load " + s.name + ": " + e.message.slice(0, 80), 1); }
  await Promise.all([regFlags(), regMine()]); REG.cur = { k, ext };
  const nPh = l => l.filter(r => phLv(k, r[COLS.id])).length;
  const crumbs = [["Register", register], [s.name, () => regSub(k)]];
  const exts = [...new Set(rows.map(r => r[COLS.ext]))];
  // big stand-only areas with several extensions: pick the extension first
  if (!ext && exts.length > 1 && s.mode === "stand") {
    const n = e => rows.filter(r => r[COLS.ext] === e).length;
    $("#app").innerHTML = `<div class="stack">${regBar(crumbs)}<h2>${esc(s.name)}</h2><p class="lead" style="margin:0">Choose the extension.</p>
      <div class="stack">${exts.sort((a, b) => a.length - b.length || a.localeCompare(b, "en", { numeric: true })).map(e => `<div class="item" data-ext="${esc(e)}"><div><b>${esc(e)}</b></div><span class="pill">${n(e)}</span></div>`).join("")}</div></div>`;
    regBind(crumbs); document.querySelectorAll("[data-ext]").forEach(el => el.onclick = () => regSub(k, el.dataset.ext)); return;
  }
  if (ext && ext !== s.name) crumbs.push([ext, () => regSub(k, ext)]);
  const R0 = ext ? rows.filter(r => r[COLS.ext] === ext) : rows;
  const streets = new Map(); const stands = [];
  R0.forEach(r => isStreet(r, s) ? (streets.has(r[COLS.street]) ? streets.get(r[COLS.street]).push(r) : streets.set(r[COLS.street], [r])) : stands.push(r));
  const blocks = standBlocks(stands);
  $("#app").innerHTML = `<div class="stack">${regBar(crumbs)}<h2>${esc(ext || s.name)}</h2>
    ${streets.size ? `<input id="rgF" type="search" placeholder="Filter the ${streets.size} streets" autocomplete="off">
    <div class="stack" id="rgSt">${[...streets.keys()].sort((a, b) => a.localeCompare(b)).map(n => `<div class="item" data-st="${esc(n)}"><div><b>${esc(n)}</b>${mineList(streets.get(n)).length ? `<small class="phn">${mineSq([0, 1])}${mineList(streets.get(n)).length} mine-owned</small>` : ""}${REG.flags && streets.get(n).filter(r => isRent(k, r[COLS.id])).length ? `<small class="phn"><i class="oc l"></i>${streets.get(n).filter(r => isRent(k, r[COLS.id])).length} rented / likely rented</small>` : ""}${nPh(streets.get(n)) ? `<small class="phn"><i class="phd ${bestLv(k, streets.get(n))}"></i>${nPh(streets.get(n))} with a number</small>` : ""}</div><span class="pill">${streets.get(n).length}</span></div>`).join("")}</div>` : ""}
    ${stands.length ? `<h3 class="sec">${streets.size ? "Stands without a street name" : "Stand numbers"} <span class="audit">${stands.length.toLocaleString("en-ZA")}</span></h3>
    <div class="blocks">${blocks.map(([a, b, list]) => `<button type="button" class="chip" data-blk="${a}-${b}">${a}–${b} <span class="audit">${list.length}</span>${nPh(list) ? ` <i class="phd ${bestLv(k, list)}"></i>` : ""}</button>`).join("")}</div>` : ""}</div>`;
  regBind(crumbs);
  const f = $("#rgF"); if (f) f.oninput = () => { const v = f.value.toLowerCase(); document.querySelectorAll("#rgSt [data-st]").forEach(el => el.style.display = el.dataset.st.toLowerCase().includes(v) ? "" : "none"); };
  document.querySelectorAll("[data-st]").forEach(el => el.onclick = () => regStreet(k, ext, el.dataset.st));
  document.querySelectorAll("[data-blk]").forEach(el => el.onclick = () => { const [a, b] = el.dataset.blk.split("-").map(Number); regStands(k, ext, a, b); });
}
function isStreet(r, s) { const st = r[COLS.street]; if (!st) return false; const a = st.toLowerCase().replace(/[^a-z]/g, ""), b = s.name.toLowerCase().replace(/[^a-z]/g, ""); return !(a.slice(0, 5) === b.slice(0, 5) && !/(street|avenue|road|drive|crescent|close|lane|place|way)$/.test(a)); }
function standBlocks(stands) {
  const by = new Map();
  stands.forEach(r => { const n = parseInt(r[COLS.erf], 10) || 0, a = Math.floor((n - 1) / 100) * 100 + 1; by.has(a) ? by.get(a).push(r) : by.set(a, [r]); });
  return [...by.keys()].sort((a, b) => a - b).map(a => [a, a + 99, by.get(a)]);
}
async function regStreet(k, ext, st) {
  const rows = (await regSuburb(k)).filter(r => r[COLS.street] === st && (!ext || r[COLS.ext] === ext));
  const s = REG.idx.suburbs.find(x => x.k === k);
  const crumbs = [["Register", register], [s.name, () => regSub(k)], ...(ext ? [[ext, () => regSub(k, ext)]] : []), [st, () => regStreet(k, ext, st)]];
  const nums = new Map(); rows.forEach(r => { const n = r[COLS.stno] || "–"; nums.has(n) ? nums.get(n).push(r) : nums.set(n, [r]); });
  await Promise.all([regFlags(), regMine()]); const allKeys = [...nums.keys()].sort(byNum), withPh = allKeys.filter(n => bestLv(k, nums.get(n)));
  const withRt = allKeys.filter(n => bestOcc(k, nums.get(n))), keys = allKeys.filter(n => passF(k, nums.get(n)));
  $("#app").innerHTML = `<div class="stack">${regBar(crumbs)}<h2>${esc(st)}</h2><p class="lead" style="margin:0">${esc(s.name)} · ${rows.length} propert${rows.length === 1 ? "y" : "ies"}</p>
    ${phToggle(withPh.length, withRt.length)}
    <div class="nums">${keys.map(n => { const l = nums.get(n), u = l.filter(r => r[COLS.unit]).length; return `<button type="button" class="numb" data-n="${esc(n)}">${phDot(bestLv(k, l))}${mineSq(mineList(l).sort((x, y) => x[1] - y[1])[0])}${occSq(bestOcc(k, l))}<b>${esc(n)}</b>${u ? `<small>${u} units</small>` : `<small>Erf ${esc(l[0][COLS.erf])}</small>`}</button>`; }).join("")}</div></div>`;
  regBind(crumbs); phBind(() => regStreet(k, ext, st));
  document.querySelectorAll("[data-n]").forEach(el => el.onclick = () => { const l = nums.get(el.dataset.n); l.length === 1 ? regProp(k, l[0][COLS.id]) : regUnits(k, l, crumbs, `${el.dataset.n} ${st}`); });
}
async function regStands(k, ext, a, b) {
  const s0 = REG.idx.suburbs.find(x => x.k === k);
  const rows = (await regSuburb(k)).filter(r => !isStreet(r, s0) && (!ext || r[COLS.ext] === ext)).filter(r => { const n = parseInt(r[COLS.erf], 10) || 0; return n >= a && n <= b; }).sort((x, y) => byNum(x[COLS.erf], y[COLS.erf]) || byNum(x[COLS.ptn], y[COLS.ptn]) || byNum(x[COLS.unit], y[COLS.unit]));
  const s = REG.idx.suburbs.find(x => x.k === k);
  const crumbs = [["Register", register], [s.name, () => regSub(k)], ...(ext && ext !== s.name ? [[ext, () => regSub(k, ext)]] : []), [`Stands ${a}–${b}`, () => regStands(k, ext, a, b)]];
  await Promise.all([regFlags(), regMine()]); const withPh = rows.filter(r => phLv(k, r[COLS.id])), withRt = rows.filter(r => isRent(k, r[COLS.id])), show = rows.filter(r => passF(k, [r]));
  $("#app").innerHTML = `<div class="stack">${regBar(crumbs)}<h2>Stands ${a}–${b}</h2><p class="lead" style="margin:0">${esc(ext || s.name)} · ${rows.length} propert${rows.length === 1 ? "y" : "ies"}</p>
    ${phToggle(withPh.length, withRt.length)}
    <div class="nums">${show.map(r => `<button type="button" class="numb" data-id="${esc(r[COLS.id])}">${phDot(phLv(k, r[COLS.id]))}${mineSq(mineOf(r[COLS.id]))}${occSq(occOf(k, r[COLS.id]))}<b>${esc(r[COLS.erf])}${r[COLS.ptn] ? "/" + esc(r[COLS.ptn]) : ""}</b><small>${r[COLS.unit] ? "Unit " + esc(r[COLS.unit]) : r[COLS.size] ? r[COLS.size].toLocaleString("en-ZA") + " m²" : ""}</small></button>`).join("")}</div></div>`;
  regBind(crumbs); phBind(() => regStands(k, ext, a, b));
  document.querySelectorAll("[data-id]").forEach(el => el.onclick = () => regProp(k, el.dataset.id));
}
function regUnits(k, list, crumbs, title) {
  const c2 = [...crumbs, [title, () => regUnits(k, list, crumbs, title)]];
  list = list.slice().sort((x, y) => byNum(x[COLS.unit], y[COLS.unit]));
  const withPh = list.filter(r => phLv(k, r[COLS.id])), withRt = list.filter(r => isRent(k, r[COLS.id])), show = list.filter(r => passF(k, [r]));
  $("#app").innerHTML = `<div class="stack">${regBar(c2)}<h2>${esc(title)}</h2><p class="lead" style="margin:0">${esc(list[0][COLS.scheme] || "")} · ${list.length} on this number</p>
    ${phToggle(withPh.length, withRt.length)}
    <div class="nums">${show.map(r => `<button type="button" class="numb" data-id="${esc(r[COLS.id])}">${phDot(phLv(k, r[COLS.id]))}${mineSq(mineOf(r[COLS.id]))}${occSq(occOf(k, r[COLS.id]))}<b>${r[COLS.unit] ? "Unit " + esc(r[COLS.unit]) : "Erf " + esc(r[COLS.erf])}</b><small>${r[COLS.size] ? r[COLS.size].toLocaleString("en-ZA") + " m²" : ""}</small></button>`).join("")}</div></div>`;
  regBind(c2); phBind(() => regUnits(k, list, crumbs, title));
  document.querySelectorAll("[data-id]").forEach(el => el.onclick = () => regProp(k, el.dataset.id));
}
async function regProp(k, id) {
  view = "register";
  let r; try { r = await regRow(k, id); } catch (e) { return toast("Could not load: " + e.message.slice(0, 80), 1); }
  if (!r) return toast("Property not found", 1);
  const s = REG.idx.suburbs.find(x => x.k === k), canOwn = await canSeeOwners(), MN = (await regMine(), mineOf(id)), FE = await latestFeat(id);
  const crumbs = [["Register", register], [s.name, () => regSub(k)], ...(r[COLS.street] ? [[r[COLS.street], () => regStreet(k, null, r[COLS.street])]] : []), [rLabel(r), () => regProp(k, id)]];
  const v = (x, f) => x === null || x === undefined || x === "" ? "–" : f ? f(x) : esc(x);
  const per = r[COLS.lastPrice] && r[COLS.size] && !r[COLS.unit] ? " · " + R(r[COLS.lastPrice] / r[COLS.size]) + "/m²" : "";
  const kv = [["Address", v(r[COLS.addr])], ["Suburb / extension", esc(r[COLS.ext])], ["Erf", esc(erfLabel(r))], ...(r[COLS.unit] ? [["Unit / scheme", esc("Unit " + r[COLS.unit] + (r[COLS.scheme] ? ", " + r[COLS.scheme] : ""))]] : []),
    ["Size", v(r[COLS.size], x => x.toLocaleString("en-ZA") + " m²")], ["Current zoning", v(r[COLS.zoning])], ["Rates category", v(r[COLS.category])], ["Municipal value", v(r[COLS.value], R)],
    ["Last sale price", lastSaleHtml(r)],
    ["Title deed", v(r[COLS.deed])], ["Registered on title", v(r[COLS.regDate], x => esc(fmtD(x)))],
    ["SDF rezoning potential", r[COLS.sdfUnits] ? `About ${r[COLS.sdfUnits]} units if rezoned to Residential 2/3/4 <span class="audit">(SDF 2025, indicative)</span>` : "–"], ["SG code", `<span class="audit">${v(r[COLS.sg])}</span>`]];
  $("#app").innerHTML = `<div class="stack">${regBar(crumbs)}
    <div class="card"><h2 style="font-size:22px">${esc(rLabel(r))}</h2>${MN ? `<p style="margin:2px 0 6px"><span class="pill mine">${MN[1] === 2 ? "Shared with mine" : "Mine-owned"} · ${esc(MN[0])}</span></p>` : ""}<p class="lead" style="margin:2px 0 12px">${esc(r[COLS.ext])} · ${esc(erfLabel(r))}</p>
    <table class="kv">${kv.map(([a, b]) => `<tr><th>${a}</th><td>${b}</td></tr>`).join("")}</table></div>
    ${FE.length ? `<div class="card"><h3 style="margin:0 0 4px">From our listings</h3><p style="margin:0 0 4px;font-weight:600;font-size:17px">${esc(featLine(FE.find(f => featLine(f)) || FE[0]) || "No features captured")}</p>
      <p class="audit" style="margin:0 0 10px">${esc(FE[0][2] || "")}${FE[0][16] ? " · levy " + R(FE[0][16]) : ""}${FE[0][17] ? " · rates " + R(FE[0][17]) : ""} · as listed by C21 Rustenburg</p>
      <div class="stack">${FE.map(f => `<div class="item ro"><div><b>${esc(fmtD(f[0]))} · ${esc(f[1] === "Registered" ? "Sold (registered)" : f[1] === "Archived" ? "Listed, not sold" : f[1])}${f[14] ? " · " + R(f[14]) + (f[1] === "Listed for rent" ? " pm" : "") : ""}</b><small>${esc(featLine(f) || "–")}</small>${f[18] && f[18].length ? `<small>${esc(f[18].join(", "))}</small>` : ""}<small>${esc(f[15] || "")}</small></div></div>`).join("")}</div></div>` : ""}
    ${canOwn ? `<div class="card" id="occBox"></div>` : ""}
    ${canOwn ? `<div class="card" id="ownBox"><button class="btn pri wide" id="showOwn">Show owner</button><p class="audit" style="margin:8px 0 0">Owner details are private. Each time they are opened it is logged (who, which property, when).</p></div>` : ""}
    ${isComm(r) && canComm() ? `<button class="btn pri wide" id="rgCalc">Pricing &amp; returns (commercial)</button>` : ""}
    <button class="btn acc wide" id="rgList">+ Start a listing for this property</button></div>`;
  regBind(crumbs);
  $("#rgList").onclick = () => regToIntake(r, s);
  const rc = $("#rgCalc"); if (rc) rc.onclick = () => commFromProp(k, r);
  const so = $("#showOwn"); if (so) so.onclick = () => showOwner(k, r);
  if (canOwn) { await regFlags(); drawOcc(k, r); }
}
const conf = c => c === "High" || c === "C21 client" || c === "Verified" ? "ok" : c === "Medium" ? "wait" : "bad";
const cRow = c => `<div class="item ro"${c[1] || c[2] ? ` data-num="${esc(numKeyOf(c[1] || c[2]))}"` : ""}><div><b>${esc(c[0] || "–")}</b>
      <small>${c[1] ? `<a href="tel:${esc(c[1])}">${esc(c[1])}</a> · <a href="https://wa.me/${esc(waNum(c[1]))}" target="_blank" rel="noopener">WhatsApp</a>` : ""}${c[2] ? (c[1] ? " · " : "") + `<a href="tel:${esc(c[2])}">${esc(c[2])}</a>` : ""}${c[3] ? `<br><a href="mailto:${esc(c[3])}">${esc(c[3])}</a>` : ""}</small>
      <small>${esc(c[5] || "")}</small>${c[1] || c[2] ? `<div class="vrf"></div>` : ""}</div><span class="pill ${conf(c[4])}">${esc(c[4] === "Low - several people" ? "Check: several people" : c[4] === "Low" ? "Check: address only" : c[4])}</span></div>`;
const waNum = c => c && c.startsWith("0") ? "27" + c.slice(1) : c;
async function showOwner(k, r) {
  const box = $("#ownBox"); box.innerHTML = `<p class="audit">Opening…</p>`;
  let d; try { d = await regOwners(k); } catch (e) { box.innerHTML = `<p class="err">${e.message === "NOACCESS" ? "Your account doesn't have access to owner details." : "Could not open: " + esc(e.message.slice(0, 80))}</p>`; return; }
  const ov = ((await ownerUpdates())[String(r[COLS.id])]) || null;
  let o = d[String(r[COLS.id])];
  if (ov) o = { ...(o || { c: [] }), o: ov.o, d: null, ov, p: (o && o.o) || "" };
  logOwnerView(k, r);
  if (!o) { box.innerHTML = `<p class="lead" style="margin:0 0 12px">No owner on the valuation roll for this property.</p><div id="updOwn"></div><div id="addedC"></div><div id="addNum"></div>`; drawUpdOwner(k, r, null); drawVerify(k, r); return; }
  const nm = s => s.split(";").map(x => esc(x.trim())).join("<br>");
  box.innerHTML = (o.ov ? `<h3 style="margin:0 0 4px">Current owner <span class="pill ok">updated</span></h3><p style="margin:0 0 4px;font-weight:600">${nm(o.o)}</p>
    <p class="audit" style="margin:0 0 12px">Updated by ${esc(o.ov.by)}, ${esc(fmtD(o.ov.at.slice(0, 10)))} · ${esc(o.ov.src)}${o.ov.reg ? " · registered " + esc(fmtD(o.ov.reg)) : ""}${o.ov.note ? " · " + esc(o.ov.note) : ""}. Previous owner: ${esc(o.p || "–")}.</p>`
    : o.d ? `<h3 style="margin:0 0 4px">Current owner <span class="pill ok">new</span></h3><p style="margin:0 0 4px;font-weight:600">${nm(o.o)}</p>
    <p class="audit" style="margin:0 0 12px">Buyer on the transfer registered ${esc(fmtD(o.d))} (LOOM). The valuation roll still shows the previous owner${o.p ? `: ${nm(o.p).replace(/<br>/g, "; ")}` : ""}.</p>`
    : `<h3 style="margin:0 0 4px">Owner on the valuation roll</h3><p style="margin:0 0 12px;font-weight:600">${nm(o.o)}</p>`) + `
    <div id="updOwn" style="margin:0 0 10px"></div><div id="addedC"></div><div id="addNum" style="margin:0 0 14px"></div>
    ${o.c.length ? `<h3 style="margin:0 0 6px">${o.ov ? "Contact details matched to the previous owner" : "Possible contact details"}</h3><div class="stack">${o.c.map(cRow).join("")}</div>
      <p class="audit" style="margin:8px 0 0">High = same ID number. Medium = name matches one person. Check the others before calling. Bulk SMS or email needs the owner's consent (POPIA).</p>`
      : `<p class="lead" style="margin:0">No phone number or email on file yet. Look it up in LOOM (R1.20) if this is a prospect.</p>`}
    ${o.pc && o.pc.length ? `<h3 style="margin:16px 0 6px">Previous owner's contact details</h3><p class="audit" style="margin:0 0 6px">${o.p ? esc(o.p) + " · " : ""}sold this property · ask about alterations, plans and the history of the house · may be buying again</p><div class="stack">${o.pc.map(cRow).join("")}</div>` : ""}
    ${o.oh && o.oh.length ? `<h3 style="margin:16px 0 6px">Our office history <span class="audit">(MOON, 2018 onward)</span></h3><div class="stack">${o.oh.map(x => `<div class="item ro"><div><b>${esc(fmtD(x[0]))} · ${esc(x[1] === "Registered" ? "Sold (registered)" : x[1] === "Archived" ? "Listed, not sold" : x[1])}</b><small>Agent: ${esc(x[2] || "–")}</small>
      ${[["Seller", x[3]], ["Buyer", x[4]]].map(([t, l]) => l && l.length ? `<small>${t}: ${l.map(p => `${esc(p[0])}${p[1] ? ` · <a href="tel:${esc(p[1])}">${esc(p[1])}</a> · <a href="https://wa.me/${esc(waNum(p[1]))}" target="_blank" rel="noopener">WhatsApp</a>` : ""}${p[2] ? ` · <a href="mailto:${esc(p[2])}">${esc(p[2])}</a>` : ""}`).join("; ")}</small>` : "").join("")}</div></div>`).join("")}</div>` : ""}
    ${o.h && o.h.length ? `<h3 style="margin:16px 0 6px">Ownership history <span class="audit">(LOOM, Sep 2023 onward)</span></h3><div class="stack">${o.h.map(h => `<div class="item ro"><div><b>${esc(fmtD(h[0]))}${h[1] ? " · " + R(h[1]) : ""}</b><small>Sold by: ${esc(h[2] || "–")}</small><small>Bought by: ${esc(h[3] || "–")}</small></div></div>`).join("")}</div>`
      : `<p class="audit" style="margin:12px 0 0">No transfers in the LOOM report since Sep 2023.</p>`}`;
  drawUpdOwner(k, r, o); drawVerify(k, r);
}
/* number verification: Alex/Cathy mark a number correct or wrong after calling; kept in
   5 Owners (restricted)/App owners/Verified numbers/<property id>.json, plus _index.json for the dots */
const VDIR = OWN_DIR + "Verified numbers/";
const numKeyOf = n => String(n || "").replace(/\D/g, "").replace(/^27/, "0");
async function readJ(path) { try { return await regFile(path); } catch (e) { if (e.message === "NOACCESS") return null; throw e; } }
async function writeJ(dir, name, obj) {
  await sp(`/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent(dir.replace(/\/$/, "").replace(/'/g, "''"))}')/Files/add(url='${encodeURIComponent(name)}',overwrite=true)`, { body: new Blob([JSON.stringify(obj)], { type: "application/json" }) });
}
const UDIR = OWN_DIR + "Owner updates/";
async function ownerUpdates() { try { return (await readJ(UDIR + "_index.json")) || {}; } catch (e) { return {}; } }
function drawUpdOwner(k, r, o) {
  const box = $("#updOwn"); if (!box) return;
  const pid = String(r[COLS.id]);
  box.innerHTML = `<button type="button" class="linkb" id="uoOpen">${o && o.ov ? "Change the owner again" : "Owner out of date? Update the owner"}</button>`;
  $("#uoOpen").onclick = () => {
    box.innerHTML = `<div class="card" style="background:#faf8f2;padding:14px;margin:0"><h3 style="margin:0 0 8px">Update the owner</h3>
      <div class="grid"><label class="f" style="grid-column:1/-1">New owner <span class="h">full names, as on the title deed; separate two owners with ;</span><input id="uoName" autocomplete="off" placeholder="e.g. CONRADIE ALEXANDER; CONRADIE ..."></label>
      <label class="f">How do you know?<select id="uoSrc"><option>Bought it ourselves</option><option>Title deed / deeds office</option><option>Owner told us</option><option>Transfer attorney</option><option>Other</option></select></label>
      <label class="f">Registered on <span class="h">optional</span><input id="uoReg" type="date"></label>
      <label class="f" style="grid-column:1/-1">Note <span class="h">optional</span><input id="uoNote" placeholder="e.g. bought on auction, transfer Nov 2026"></label></div>
      <div class="row" style="margin-top:10px"><button type="button" class="btn acc" id="uoSave">Save</button><button type="button" class="btn" id="uoCancel">Cancel</button>${o && o.ov ? `<button type="button" class="linkb" id="uoUndo">undo the update</button>` : ""}</div>
      <p class="audit" style="margin:8px 0 0">Saved in the vault with your name and the date. The previous owner is kept in the history. A later LOOM transfer replaces it automatically.</p></div>`;
    $("#uoCancel").onclick = () => drawUpdOwner(k, r, o);
    const save = async (clear) => {
      const name = $("#uoName").value.trim().toUpperCase();
      if (!clear && name.length < 3) return toast("Fill in the new owner's name", 1);
      try {
        const idx = await ownerUpdates(), at = new Date().toISOString(), prev = idx[pid];
        if (clear) delete idx[pid];
        else idx[pid] = { k, o: name, src: $("#uoSrc").value, reg: $("#uoReg").value || "", note: $("#uoNote").value.trim(), by: me.name, email: me.email, at, address: rLabel(r), erf: erfLabel(r), was: (o && (o.ov ? o.p : o.o)) || "", h: [...((prev && prev.h) || []), { o: name, at, by: me.name }].slice(-10) };
        await writeJ(UDIR, "_index.json", idx);
        toast(clear ? "Owner update removed" : "Owner updated"); showOwner(k, r);
      } catch (e) { toast("Could not save: " + e.message.slice(0, 80), 1); }
    };
    $("#uoSave").onclick = () => save(false);
    const u = $("#uoUndo"); if (u) u.onclick = () => save(true);
  };
}
async function saveVerify(k, r, change) {
  const pid = String(r[COLS.id]);
  const cur = (await readJ(VDIR + pid + ".json")) || { propertyId: pid, suburb: subName(k), address: rLabel(r), erf: erfLabel(r), marks: {}, history: [] };
  cur.marks = cur.marks || {}; cur.history = cur.history || []; cur.added = cur.added || [];
  change(cur, new Date().toISOString());
  await writeJ(VDIR, pid + ".json", cur);
  const idx = (await readJ(VDIR + "_index.json")) || {}, vals = Object.values(cur.marks), at = new Date().toISOString();
  if (vals.some(x => x.s === "ok")) idx[pid] = { k, s: "ok", at }; else if (vals.length) idx[pid] = { k, s: "wrong", at }; else delete idx[pid];
  await writeJ(VDIR, "_index.json", idx);
  if (REG.flags) { REG.flags[k] = REG.flags[k] || {}; if (idx[pid] && idx[pid].s === "ok") REG.flags[k][pid] = "v"; }
  return cur;
}
function drawAddForm(k, r) {
  const box = $("#addNum"); if (!box) return;
  const canPick = "contacts" in navigator && "ContactsManager" in window;
  box.innerHTML = `<button type="button" class="btn wide" id="anOpen">+ Add a number</button>`;
  $("#anOpen").onclick = () => {
    box.innerHTML = `<div class="card" style="background:#faf8f2;padding:14px;margin:0"><h3 style="margin:0 0 8px">Add a number for this owner</h3>
      ${canPick ? `<button type="button" class="btn wide" id="anPick" style="margin-bottom:10px">Pick from my phone's contacts</button>` : ""}
      <div class="grid"><label class="f">Name<input id="anName" autocomplete="off" placeholder="e.g. Pieter van Wyk"></label><label class="f">Cell<input id="anCell" type="tel" placeholder="e.g. 082 123 4567"></label>
      <label class="f">Email <span class="h">optional</span><input id="anMail" type="email"></label><label class="f">Note <span class="h">optional</span><input id="anNote" placeholder="e.g. owner's son, lives in Joburg"></label></div>
      <div class="row" style="margin-top:10px"><button type="button" class="btn acc" id="anSave">Save</button><button type="button" class="btn" id="anCancel">Cancel</button></div>
      <p class="audit" style="margin:8px 0 0">Saved in the vault with your name and the date, and marked as verified.</p></div>`;
    $("#anCancel").onclick = () => drawAddForm(k, r);
    const pk = $("#anPick"); if (pk) pk.onclick = async () => {
      try {
        let props = ["name", "tel", "email"];
        try { const ok = await navigator.contacts.getProperties(); props = props.filter(p => ok.includes(p)); } catch (e) {}
        const res = await navigator.contacts.select(props, { multiple: false });
        const c = res && res[0]; if (!c) return toast("No contact chosen", 1);
        const pick = v => Array.isArray(v) ? (v.find(x => x && String(x).trim()) || "") : (v || "");
        const nameEl = document.getElementById("anName"), cellEl = document.getElementById("anCell"), mailEl = document.getElementById("anMail");
        if (!nameEl) return toast("The form closed while choosing – tap + Add a number again", 1);
        nameEl.value = pick(c.name); cellEl.value = pick(c.tel); mailEl.value = pick(c.email);
        toast(cellEl.value ? "Filled in from your contacts – check and Save" : "That contact has no phone number", !cellEl.value);
      } catch (e) { toast("Your phone didn't share the contact (" + (e.name || e.message || "blocked") + "). Type or paste the number instead.", 1); }
    };
    $("#anSave").onclick = async () => {
      const name = $("#anName").value.trim(), cell = numKeyOf($("#anCell").value), email = $("#anMail").value.trim(), note = $("#anNote").value.trim();
      if (!cell && !email) return toast("Fill in a cell number or an email", 1);
      if (cell && cell.length !== 10) return toast("The cell number should be 10 digits, e.g. 0821234567", 1);
      $("#anSave").disabled = true;
      try {
        await saveVerify(k, r, (cur, at) => {
          cur.added = [...cur.added.filter(x => x.cell !== cell || !cell), { name, cell, email, note, at, by: me.name, email_by: me.email }];
          if (cell) cur.marks[cell] = { s: "ok", at, by: me.name, email: me.email };
          cur.history.push({ n: cell || email, s: "added", at, by: me.name });
        });
        toast("Number saved"); drawVerify(k, r);
      } catch (e) { toast("Could not save: " + e.message.slice(0, 80), 1); $("#anSave").disabled = false; }
    };
  };
}
async function drawVerify(k, r) {
  const pid = String(r[COLS.id]);
  let v = null; try { v = await readJ(VDIR + pid + ".json"); } catch (e) {}
  const ac = $("#addedC");
  if (ac) ac.innerHTML = v && v.added && v.added.length ? `<h3 style="margin:0 0 6px">Numbers we added</h3><div class="stack" style="margin-bottom:12px">${v.added.map(x => cRow([x.name || "–", x.cell, "", x.email, "Verified", `Added by ${x.by}, ${fmtD(x.at.slice(0, 10))}${x.note ? " · " + x.note : ""}`])).join("")}</div>` : "";
  drawAddForm(k, r);
  const rows = document.querySelectorAll("#ownBox [data-num]"); if (!rows.length) return;
  const marks = (v && v.marks) || {};
  rows.forEach(row => {
    const n = row.dataset.num, m = marks[n], slot = row.querySelector(".vrf");
    row.classList.toggle("vwrong", !!m && m.s === "wrong");
    slot.innerHTML = `${m ? `<span class="vst ${m.s}">${m.s === "ok" ? "✓ Verified correct" : "✗ Marked wrong"} · ${esc(m.by || "")} · ${esc(new Date(m.at).toLocaleString("en-ZA", { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" }))}</span>` : ""}
      <span class="vbtns"><button type="button" class="chip" data-v="ok">✓ Correct</button><button type="button" class="chip" data-v="wrong">✗ Wrong number</button>${m ? `<button type="button" class="linkb" data-v="clear">undo</button>` : ""}</span>`;
    slot.querySelectorAll("[data-v]").forEach(b => b.onclick = async () => {
      b.disabled = true;
      try {
        const s = b.dataset.v;
        await saveVerify(k, r, (cur, at) => { if (s === "clear") delete cur.marks[n]; else cur.marks[n] = { s, at, by: me.name, email: me.email }; cur.history.push({ n, s, at, by: me.name }); });
        toast(s === "ok" ? "Marked correct" : s === "wrong" ? "Marked as wrong number" : "Cleared");
        drawVerify(k, r);
      } catch (e) { toast("Could not save: " + e.message.slice(0, 80), 1); b.disabled = false; }
    });
  });
}
function drawOcc(k, r) {
  const box = $("#occBox"); if (!box) return;
  const pid = String(r[COLS.id]), o = occOf(k, pid), m = REG.occMarks && REG.occMarks[pid];
  const lbl = !o ? "No clue yet" : o[0] === "r" ? "Rented" : o[0] === "l" ? "Likely rented" : o[0] === "p" ? "Maybe rented" : o[0] === "o" ? "Owner lives there" : "Vacant";
  box.innerHTML = `<h3 style="margin:0 0 4px">Occupied by</h3><p style="margin:0 0 2px;font-weight:600">${occSq(o)}${esc(lbl)}</p>${o ? `<p class="audit" style="margin:0 0 8px">${esc(o[1])}</p>` : ""}
    <div class="vbtns">${["owner", "tenant", "vacant"].map(s => `<button type="button" class="chip${m && m.s === s ? " on" : ""}" data-oc="${s}">${OCC_TXT[s]}</button>`).join("")}${m ? `<button type="button" class="linkb" data-oc="clear">undo</button>` : ""}</div>`;
  box.querySelectorAll("[data-oc]").forEach(b => b.onclick = async () => {
    b.disabled = true;
    try {
      const idx = (await readJ(ODIR + "_index.json")) || {}, at = new Date().toISOString(), s = b.dataset.oc, prev = idx[pid];
      if (s === "clear") delete idx[pid]; else idx[pid] = { k, s, at, by: me.name, email: me.email, address: rLabel(r), h: [...((prev && prev.h) || []), { s, at, by: me.name }].slice(-10) };
      await writeJ(ODIR, "_index.json", idx); REG.occMarks = idx;
      toast(s === "clear" ? "Cleared" : "Saved: " + OCC_TXT[s]); drawOcc(k, r);
    } catch (e) { toast("Could not save: " + e.message.slice(0, 80), 1); b.disabled = false; }
  });
}
async function logOwnerView(k, r) {
  if (PREVIEW) return;
  try {
    const at = new Date().toISOString(), name = `${at.replace(/[:.]/g, "-")}_${(me.email || "user").replace(/[^\w.-]/g, "_")}_${r[COLS.id]}.json`;
    const body = JSON.stringify({ at, by: me.name, email: me.email, propertyId: r[COLS.id], suburb: subName(k), address: rLabel(r), erf: erfLabel(r) });
    await sp(`/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent((OWN_DIR + "Owner views log").replace(/'/g, "''"))}')/Files/add(url='${encodeURIComponent(name)}',overwrite=true)`, { body: new Blob([body], { type: "application/json" }) });
  } catch (e) { console.error("owner log", e); }
}
/* ---- register <-> listing intake ----
   applyReg: fill the listing from a register property (address, erf, deed, land size, zoning, and features
   from our last listing of it). regLookup: the "find it in the register" box in the intake. */
const FL_DIR = REG_DIR + "From listings/";
async function fromListings() { try { return (await readJ(FL_DIR + "_index.json")) || {}; } catch (e) { return {}; } }
async function latestFeat(pid) {
  const [fe, fl] = await Promise.all([regFeat(), fromListings()]);
  return [...((fl[String(pid)]) || []), ...(((fe || {})[String(pid)]) || [])].sort((x, y) => (y[0] || "").localeCompare(x[0] || ""));
}
async function applyReg(r, s, fresh) {
  if (fresh) { S = blank(); S.L.ListingType = "Sale"; }
  const L = S.L, p = S.X.p, f = moonFeatures(), set = (o, k, v) => { if (v !== undefined && v !== null && v !== "") o[k] = String(v); };
  set(L, "StreetNumber", r[COLS.stno]); set(L, "StreetName", r[COLS.street]);
  L.UnitNo = r[COLS.unit] || ""; L.Complex = r[COLS.unit] ? (r[COLS.scheme] || "") : (L.Complex || "");
  L.Suburb = SUBURBS.find(x => norm(x) === norm(s.name)) || SUBURBS.find(x => norm(x).replace(/ /g, "") === norm(s.name).replace(/ /g, "")) || s.name;
  L.ErfNumber = r[COLS.erf] + (r[COLS.ptn] ? "/" + r[COLS.ptn] : "");
  p.legal = `${erfLabel(r)} ${r[COLS.ext]}${r[COLS.unit] ? `, unit ${r[COLS.unit]} ${r[COLS.scheme] || ""}` : ""}`.trim(); p._legalDone = true;
  if (r[COLS.deed]) p.deed = r[COLS.deed];
  if (r[COLS.unit]) { p.own = "Sectional title"; p.scheme = r[COLS.scheme] || ""; } else if (!p.own) p.own = "Full title";
  const z = (r[COLS.zoning] || "").toLowerCase(); if (z) p.zone = /agric|farm/.test(z) ? "Farm / agricultural" : /business|commerc|industr|office/.test(z) ? "Commercial" : "Residential";
  if (r[COLS.size] && !r[COLS.unit] && !num(f.c.land)) { f.c.land = String(r[COLS.size]); f.c.landUnit = "m²"; }
  const FE = await latestFeat(r[COLS.id]), last = FE.find(x => x[3] || x[4] || x[12]);
  const filled = [];
  if (last) {
    [["bed", 3], ["bath", 4], ["lounge", 5], ["dining", 6], ["gar", 8], ["cov", 9], ["open", 10], ["flat", 11], ["floor", 12]].forEach(([k, i]) => { if (last[i] && !num(f.c[k])) { f.c[k] = String(last[i]); filled.push(k); } });
    if (last[7]) f.x["Pool"] = true;
    (last[18] || []).forEach(x => { if (FEATS.includes(x)) f.x[x] = true; });
  }
  S.X.reg = { k: s.k, pid: String(r[COLS.id]), addr: r[COLS.addr] || rLabel(r), erf: erfLabel(r), ext: r[COLS.ext], size: r[COLS.size], value: r[COLS.value], zoning: r[COLS.zoning], lastSale: r[COLS.lastSale], lastPrice: r[COLS.lastPrice], feat: last ? { date: last[0], from: last[15] || "", line: featLine(last) } : null, at: new Date().toISOString() };
  try { splitStreet(); } catch (e) {}
  S.dirty = true;
  return filled;
}
async function regToIntake(r, s) { await applyReg(r, s, true); toast("Started a listing with the register details"); intake(); }
function regNote() {
  const g = S.X.reg; if (!g) return "";
  return `<div class="note ok" style="margin:0 0 14px"><b>Linked to the property register:</b> ${esc(g.erf)}, ${esc(g.ext)}${g.size ? " · " + g.size.toLocaleString("en-ZA") + " m²" : ""}${g.zoning ? " · " + esc(g.zoning) : ""}${g.value ? " · municipal value " + R(g.value) : ""}${g.lastSale ? " · last sold " + esc(fmtD(g.lastSale)) + (g.lastPrice ? " for " + R(g.lastPrice) : "") : ""}.
    ${g.feat ? `<br>Features filled from our ${esc(g.feat.date.slice(0, 4))} listing: ${esc(g.feat.line)}. <b>Check every one with the seller</b>, things change.` : ""}</div>`;
}
function regLookup() {
  binders.push(() => {
    const q = $("#rlq"), box = $("#rlr"); if (!q) return; let h;
    q.oninput = () => { clearTimeout(h); h = setTimeout(async () => {
      const v = norm(q.value); if (v.length < 3) { box.innerHTML = ""; return; }
      box.innerHTML = `<p class="audit">Searching the register…</p>`;
      let hits; try { await regIndex(); hits = (await regQuery(q.value, 8)).hits; } catch (e) { box.innerHTML = `<p class="audit">The register isn't available right now (${esc(e.message === "NOACCESS" ? "no access" : "no signal")}). Fill in by hand.</p>`; return; }
      box.innerHTML = hits.length ? `<div class="suggest reg">${hits.map(r => `<button type="button" data-rl="${esc(r[0])}" data-k="${esc(r[1])}"><b>${esc(r[2].split(" · ")[0])}</b> <small>${esc(r[2].split(" · ").slice(1).join(" · "))} · ${esc(subName(r[1]))}</small></button>`).join("")}</div>` : `<p class="audit">Not found. Try only the number and street, e.g. "17 sysie", or "erf 918".</p>`;
      box.querySelectorAll("[data-rl]").forEach(b => b.onclick = async () => {
        box.innerHTML = `<p class="audit">Filling in…</p>`;
        try {
          const r = await regRow(b.dataset.k, b.dataset.rl), s = REG.idx.suburbs.find(x => x.k === b.dataset.k); if (!r) throw new Error("property not found");
          const filled = await applyReg(r, s, false);
          toast(filled.length ? "Filled from the register and our last listing – check with the seller" : "Filled from the register"); intake();
        } catch (e) { box.innerHTML = `<p class="err">Could not fill in: ${esc(e.message.slice(0, 80))}</p>`; }
      });
    }, 250); };
  });
  return `<div class="card" style="background:#faf8f2;margin:0 0 14px;padding:14px"><label class="f" style="margin:0">${S.X.reg ? "Linked to the register · pick another property" : "Find this property in the register"} <span class="h">fills in the address, erf, title deed, land size, zoning and the features from our last listing</span>
    <input id="rlq" type="search" placeholder="e.g. 17 sysie, erf 918, unit 5 villa primarius" autocomplete="off"></label><div id="rlr"></div></div>`;
}
async function regAfterActive(id) {
  // a listing made Active on MOON updates the register: its features become the latest "From our listings"
  const g = S.X.reg; if (!g || !g.pid) return;
  try {
    const f = moonFeatures(), c = f.c, rent = RENT(), price = rent ? rmoney().rent : money().p;
    const entry = [new Date().toISOString().slice(0, 10), rent ? "Listed for rent" : "Listed", S.L.PropertyType || "", num(c.bed) || null, num(c.bath) || null, num(c.lounge) || null, num(c.dining) || null, f.x["Pool"] ? 1 : null, num(c.gar) || null, num(c.cov) || null, num(c.open) || null, num(c.flat) || null, num(c.floor) || null, num(c.land) || null, price || null, S.agentName || "", num(S.X.m.levy) || null, num(S.X.m.rates) || null, [...FEATS.filter(k => f.x[k]), ...(f.custom || [])], "app:" + id];
    const idx = await fromListings(), l = (idx[g.pid] || []).filter(x => x[19] !== "app:" + id);
    idx[g.pid] = [entry, ...l].slice(0, 10);
    await writeJ(FL_DIR, "_index.json", idx);
  } catch (e) { console.error("register update", e); toast("Listing is Active, but the register couldn't be updated: " + e.message.slice(0, 60), 1); }
}
async function regSellerCheck(el) {
  // admins only: does the seller on the listing match the owner on the register?
  const g = S.X.reg; if (!el) return;
  if (!g) { el.innerHTML = `<div class="note">Not linked to the property register. The agent can link it under <b>3 · Property</b> → Find this property in the register.</div>`; return; }
  let d; try { d = await regOwners(g.k); } catch (e) { el.innerHTML = ""; return; }
  const o = d[g.pid]; if (!o) { el.innerHTML = `<div class="note">Register: ${esc(g.erf)}, ${esc(g.ext)} · no owner on record.</div>`; return; }
  const W = s => new Set(norm(s).split(" ").filter(w => w.length > 2 && !["pty", "ltd", "the", "trust", "and", "van", "der", "family", "familie"].includes(w)));
  const ow = W(o.o), sellers = S.L.SellerType === "Individual" ? owners().map(s => (s.FirstNames || "") + " " + (s.Surname || "")) : [S.X.jur && S.X.jur.name || S.X.est && ("estate late " + S.X.est.dec) || S.L.SellerName || ""];
  const ok = sellers.filter(s => s.trim()).length && sellers.every(s => { const sw = W(s); return [...sw].some(w => ow.has(w)); });
  el.innerHTML = ok ? `<div class="note ok"><b>✓ Seller matches the registered owner</b> (${esc(o.o)}${o.d ? ", transfer registered " + esc(fmtD(o.d)) : ""}).</div>`
    : `<div class="note"><b>⚠ Check the seller:</b> the register shows <b>${esc(o.o)}</b>${o.d ? " (LOOM transfer " + esc(fmtD(o.d)) + ")" : " (valuation roll)"} as the owner of ${esc(g.erf)}. The listing has ${esc(sellers.join(", ") || "no seller name yet")}. Confirm against the title deed before capturing.</div>`;
}

/* ---------------- My tenants: rental applications ---------------- */
// Stored in the vault list "Tenants" (agents see only their own; admins see all). Documents are attachments on the item.
const TDOCS = { Individual: ["ID document", "Payslips (last 3 months)", "Bank statements (last 3 months)"], Company: ["CIPC registration documents", "Resolution authorising the lease", "Director's ID (surety)", "Bank statements (last 3 months)", "Latest financial statements"] };
const TSTATUS = { Draft: "Draft", "Sent to tenant": "Sent to tenant", Cancelled: "Cancelled", Submitted: "With the Rental Administrator", "With landlord": "With the landlord", Approved: "Approved", Declined: "Declined", "Lease sent": "Lease sent", Signed: "Lease signed" };
let T = null; // application being captured
function tApplicant() { return { title: "Mr", first: "", surname: "", idno: "", marital: "Unmarried", cell: "", email: "", address: "", years: "", curLandlord: "", curLandlordTel: "", curRent: "", employer: "", position: "", empTel: "", empYears: "", gross: "", net: "", sig: null }; }
function tBlank(listing) { return { kind: "tenant", lid: "T" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), id: null, files: [], pending: false, submit: false, A: { type: "Individual", listingId: listing ? listing.ID : null, property: listing ? listing.Title : "", rent: listing ? String(listing.AskingPrice || "") : "", occupy: (listing && listing.occupy) || "", pre: !!(listing && listing.pre), lease: "12", adults: "1", children: "0", pets: "No", petsNote: "", vehicles: "", company: { name: "", kind: "Company (Pty) Ltd", reg: "", vat: "", business: "", address: "", tel: "", email: "", years: "", turnover: "", profit: "", occupant: "", occupantCell: "" }, docs: {}, notes: "" }, apps: [tApplicant()] }; }
const tName = r => { const a = (r.apps || [])[0] || {}; return r.A && r.A.type === "Company" && r.A.company.name ? r.A.company.name : `${a.first || ""} ${a.surname || ""}`.trim() || "New applicant"; };
const tIncome = r => (r.apps || []).reduce((t, a) => t + num(a.net), 0), tGross = r => (r.apps || []).reduce((t, a) => t + num(a.gross), 0);
const afford = r => { const rent = num(r.A.rent), g = r.A.type === "Company" ? num((r.A.company || {}).turnover) : tGross(r); return rent && g ? Math.round(100 * rent / g) : null; };
async function rentalListings() {
  const c = localStorage.getItem("rentalsCache"); let rows = c ? JSON.parse(c) : [];
  if (navigator.onLine && !PREVIEW) try { rows = await DB.query("Listings", `$select=ID,Title,Suburb,AskingPrice,ListingStatus&$filter=ListingType eq 'Rental' and (ListingStatus eq 'Active' or ListingStatus eq 'Awaiting checks')&$orderby=Title&$top=500`); localStorage.setItem("rentalsCache", JSON.stringify(rows)); } catch (e) {}
  if (PREVIEW) rows = DB.mem.Listings.filter(x => x.ListingType === "Rental").map(x => ({ ID: x.ID, Title: x.Title, Suburb: x.Suburb, AskingPrice: x.AskingPrice }));
  return rows;
}
async function myTenants() {
  view = "tenants"; cardBack = myTenants; $("#hSub").textContent = "My tenants"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack"><button class="btn wide" id="thome">← Home</button>
    <button class="btn acc big" id="tnew">+ New rental application</button>
    <div class="card"><h2 style="font-size:20px">Applications</h2><p class="lead" style="margin:4px 0 12px">Capture the application with the tenant, then submit it to the Rental Administrator, who sends it to the landlord and lets the tenant know.</p><div class="stack" id="tlist"><p class="audit">Loading…</p></div></div></div>`);
  $("#thome").onclick = home; $("#tnew").onclick = pickListing;
  const loc = (await Local.all().catch(() => [])).filter(r => r.kind === "tenant");
  let rows = [];
  if (navigator.onLine) try { rows = PREVIEW ? DB.mem.Tenants : await DB.query("Tenants", `$select=ID,Title,Property,AppStatus,Modified&$filter=AgentEmail eq '${me.email}'&$orderby=Modified desc&$top=200`); } catch (e) { console.error(e); }
  const ids = new Set(loc.map(r => r.id).filter(Boolean));
  const items = [...loc.map(r => `<div class="item" data-tl="${r.lid}"><div><b>${esc(tName(r))}</b><small>${esc(r.A.property || "")}</small></div><span class="pill ${r.pending ? "wait" : ""}">${r.submit ? "Submit waiting for signal" : r.pending ? "On phone · waiting" : "Draft"}</span></div>`),
    ...rows.filter(r => !ids.has(r.ID)).map(r => `<div class="item" data-ts="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Property || "")}</small></div><span class="pill ${r.AppStatus === "Approved" || r.AppStatus === "Signed" ? "ok" : r.AppStatus === "Declined" ? "bad" : "wait"}">${esc(TSTATUS[r.AppStatus] || r.AppStatus)}</span></div>`)];
  $("#tlist").innerHTML = items.join("") || `<p class="audit">No applications yet.</p>`;
  document.querySelectorAll("[data-tl]").forEach(el => el.onclick = async () => { const r = await Local.get(el.dataset.tl); if (r && !r.submit) { T = r; tenantForm(); } else toast("Submitted. It sends when there's signal."); });
  document.querySelectorAll("[data-ts]").forEach(el => el.onclick = () => { const r = rows.find(x => x.ID === +el.dataset.ts); r && r.AppStatus === "Sent to tenant" ? inviteView(r.ID) : reviewApp(+el.dataset.ts); });
}
const PREQ = amt => `Pre-qualification (rent up to ${R(num(amt))} pm)`;
async function pickListing() {
  const rows = await rentalListings();
  mount(`<div class="stack"><button class="btn wide" id="pback">← Back</button><div class="card"><h2 style="font-size:20px">Which property?</h2><p class="lead" style="margin:4px 0 12px">Search the rental listings first.</p>
    <input id="pfind" type="search" placeholder="Search address" autocomplete="off"><div class="stack" id="plist" style="margin-top:12px"></div>
    <div class="stack" style="margin-top:16px"><button class="btn wide" id="pother">Not listed: type the address</button>
    <button class="btn wide" id="ppre">Pre-qualification: no property yet</button></div></div></div>`);
  $("#pback").onclick = myTenants; $("#pother").onclick = typedProperty; $("#ppre").onclick = preQual;
  const draw = q => { const f = rows.filter(r => !q || (r.Title + " " + (r.Suburb || "")).toLowerCase().includes(q)); $("#plist").innerHTML = f.slice(0, 60).map(r => `<button type="button" class="item" data-pl="${r.ID}" style="text-align:left;width:100%"><div><b>${esc(r.Title)}</b><small>${esc(r.Suburb || "")}${r.AskingPrice ? " · " + R(r.AskingPrice) + " pm" : ""}</small></div></button>`).join("") || `<p class="audit">${rows.length ? "No match. Use “Not listed” below." : navigator.onLine ? "No rental listings yet. Use “Not listed” below." : "No signal: the list shows once you have had signal."}</p>`; document.querySelectorAll("[data-pl]").forEach(el => el.onclick = () => howApply(rows.find(r => r.ID === +el.dataset.pl))); };
  draw(""); $("#pfind").oninput = e => draw(e.target.value.trim().toLowerCase());
}
function typedProperty() {
  const v = { addr: "", rent: "", occupy: "" };
  mount(`<div class="stack"><button class="btn wide" id="yback">← Back</button><div class="card step"><h2>The property</h2><p class="lead">These go onto the application.</p>
    <div class="grid"><label class="f req full">Address <span class="h">unit, complex, street number and name, suburb</span><input data-yv="addr" autocomplete="off"></label>
    <label class="f req">Monthly rent (R)<input data-yv="rent" inputmode="numeric" autocomplete="off"></label>
    <label class="f req">Occupation date <span class="h">earliest is tomorrow</span><input data-yv="occupy" type="date" min="${tomorrowISO()}"></label></div>
    <button class="btn acc wide big" id="ygo" style="margin-top:12px">Next</button></div></div>`);
  document.querySelectorAll("[data-yv]").forEach(e => e.oninput = e.onchange = () => { v[e.dataset.yv] = e.value.trim(); });
  $("#yback").onclick = pickListing;
  $("#ygo").onclick = () => {
    const nm = markMissing($("#app")); if (nm) return toast(`${nm} field${nm > 1 ? "s are" : " is"} still empty (marked in red)`, 1);
    if (!num(v.rent)) return toast("Fill in the monthly rent", 1);
    if (v.occupy < tomorrowISO()) return toast("The occupation date can't be today or in the past. The earliest is tomorrow.", 1);
    howApply({ ID: null, Title: v.addr, AskingPrice: num(v.rent), occupy: v.occupy });
  };
}
function preQual() {
  const v = { rent: "" };
  mount(`<div class="stack"><button class="btn wide" id="qback">← Back</button><div class="card step"><h2>Pre-qualification</h2><p class="lead">No property yet. The Rental Administrator checks the tenant and says whether we will approve them, and up to which rent.</p>
    <div class="grid"><label class="f req">Rent to check (R per month) <span class="h">the most they want to pay</span><input data-qv="rent" inputmode="numeric" autocomplete="off"></label></div>
    <button class="btn acc wide big" id="qgo" style="margin-top:12px">Next</button></div></div>`);
  document.querySelector("[data-qv]").oninput = e => { v.rent = e.target.value.trim(); };
  $("#qback").onclick = pickListing;
  $("#qgo").onclick = () => { if (!num(v.rent)) { markMissing($("#app")); return toast("Fill in the rent to check", 1); } howApply({ ID: null, Title: PREQ(v.rent), AskingPrice: num(v.rent), pre: true }); };
}
function tenantForm() {
  view = "tform"; $("#hSub").textContent = "Rental application"; const A = T.A, co = A.type === "Company";
  A.company = { ...{ name: "", kind: "Company (Pty) Ltd", reg: "", vat: "", business: "", address: "", tel: "", email: "", years: "", turnover: "", profit: "", occupant: "", occupantCell: "" }, ...(A.company || {}) };
  if (co) T.apps.forEach(a => { if (!["Director", "Member (CC)", "Trustee"].includes(a.position)) a.position = "Director"; });
  const tf = (obj, k, label, o = {}) => F(obj, k, label, o);
  const q = { req: 1 }, appBlock = (a, i) => `<h3 style="margin:22px 0 8px">${co ? "Director / trustee (signs for the company / trust and as surety)" : i ? "Co-applicant / spouse" : "Applicant"}</h3><div class="grid">
    ${tf(a, "title", "Title", { req: 1, opts: ["Mr", "Mrs", "Ms", "Dr", "Adv", "Prof"] })}${tf(a, "first", "First names", q)}${tf(a, "surname", "Surname", q)}
    ${tf(a, "idno", "SA ID or passport number", { req: 1, num: 1, on: el => { const m = el.parentElement.querySelector(".idm"); if (!m) return; const er = /^\d{13}$/.test(el.value) ? idCheck(el.value) : ""; m.className = "idm " + (er ? "err" : "okt"); m.textContent = el.value ? (er || (/^\d{13}$/.test(el.value) ? "✓ " + idInfo(el.value) : "")) : ""; }, after: `<span class="idm"></span>` })}
    ${tf(a, "marital", "Marital status", { req: 1, opts: ["Unmarried", "Married in community of property", "Married out of community of property", "Divorced", "Widowed"] })}
    ${tf(a, "cell", "Cell", { req: 1, type: "tel" })}${tf(a, "email", "Email", { req: 1, type: "email" })}
    ${tf(a, "address", co ? "Residential address" : "Current address", { req: 1, full: 1 })}${tf(a, "years", "Years at this address", { req: 1, num: 1 })}
    ${co ? `${tf(a, "position", "Position", { req: 1, opts: ["Director", "Member (CC)", "Trustee"] })}${tf(a, "empYears", "Years as director / trustee", { req: 1, num: 1 })}
    ${tf(a, "gross", "Personal gross monthly income (R)", { req: 1, num: 1 })}${tf(a, "net", "Personal net monthly income (R)", { req: 1, num: 1 })}`
    : `${tf(a, "renting", "Renting at the moment?", { req: 1, opts: ["", "Yes", "No"], change: () => tenantForm() })}${a.renting === "Yes" ? `${tf(a, "curLandlord", "Current landlord / agent", q)}${tf(a, "curLandlordTel", "Their phone", { req: 1, type: "tel" })}${tf(a, "curRent", "Current rent (R)", { req: 1, num: 1 })}` : ""}
    ${tf(a, "employer", "Employer", { req: 1, h: "or own business" })}${tf(a, "position", "Position", q)}${tf(a, "empTel", "Employer phone", { req: 1, type: "tel" })}${tf(a, "empYears", "Years employed", { req: 1, num: 1 })}
    ${tf(a, "gross", "Gross monthly income (R)", { req: 1, num: 1, on: updAff })}${tf(a, "net", "Net monthly income (R)", { req: 1, num: 1 })}`}
  </div>
  <h4 style="margin:14px 0 6px">${esc((a.first || (co ? "Director" : i ? "Co-applicant" : "Applicant")))}: ${co ? "consent, credit check and surety" : "consent and signature"}</h4>${a.sig ? `<div class="note ok">Signed.</div>` : `<div class="sigbox"><canvas id="tsig${i}"></canvas><span class="ph">Sign here with a finger</span></div><div class="row" style="margin-top:8px"><button type="button" class="btn" id="tsig${i}c">Clear</button></div>`}`;
  const docs = TDOCS[co ? "Company" : "Individual"], af = afford(T);
  mount(() => { pushTBinders(); return `<div class="stack"><div class="card step">
  <h2>Rental application</h2><p class="lead">Fill it in with the tenant. Photos of the documents are filed with the application, which only you and the admins can open.</p>
  <h3 style="margin:18px 0 8px">${A.pre ? "Pre-qualification" : "The property"}</h3><div class="grid">
    ${A.pre ? `${tf(A, "rent", "Rent to check (R per month)", { req: 1, num: 1, on: v => { A.property = PREQ(A.rent); updAff(v); } })}` : `${tf(A, "property", "Property", { req: 1, full: 1 })}${tf(A, "rent", "Monthly rent (R)", { req: 1, num: 1, on: updAff })}${tf(A, "occupy", "Wants to move in on", { req: 1, type: "date" })}${tf(A, "lease", "Lease period", { req: 1, opts: ["6", "12", "24", "Month to month"], h: "months" })}`}
    ${tf(A, "adults", "Adults living there", { req: 1, num: 1 })}${tf(A, "children", "Children", { req: 1, num: 1, h: "0 if none" })}${tf(A, "pets", "Pets", { req: 1, opts: ["No", "Yes"], change: () => tenantForm() })}${A.pets === "Yes" ? tf(A, "petsNote", "Which pets", { req: 1, h: "number and type" }) : ""}${tf(A, "vehicles", "Vehicles", { req: 1, h: "make and registration, or None" })}
  </div>
  <h3 style="margin:18px 0 8px">Who is renting?</h3>
  <div class="seg">${[["Individual", "A person", "ID, payslips, bank statements"], ["Company", "Company or trust", "CIPC, resolution, financials"]].map(([k, a, h]) => `<button type="button" data-tt="${k}" aria-pressed="${A.type === k}"><b>${a}</b><span>${h}</span></button>`).join("")}</div>
  ${co ? `<h3 style="margin:22px 0 8px">Company / trust details</h3><div class="grid">${tf(A.company, "name", "Registered name", { req: 1, full: 1 })}${tf(A.company, "kind", "Type", { req: 1, opts: ["Company (Pty) Ltd", "Close corporation (CC)", "Trust", "Other"] })}${tf(A.company, "reg", "Registration / IT number", { req: 1 })}${tf(A.company, "vatReg", "VAT registered?", { req: 1, opts: ["", "Yes", "No"], change: () => tenantForm() })}${A.company.vatReg === "Yes" ? tf(A.company, "vat", "VAT number", { req: 1 }) : ""}${tf(A.company, "business", "Nature of business", { req: 1 })}${tf(A.company, "years", "Years trading", { req: 1, num: 1 })}
    ${tf(A.company, "address", "Business address", { req: 1, full: 1 })}${tf(A.company, "tel", "Company phone", { req: 1, type: "tel" })}${tf(A.company, "email", "Company email", { req: 1, type: "email" })}
    ${tf(A.company, "turnover", "Monthly turnover (R)", { req: 1, num: 1, on: updAff })}${tf(A.company, "profit", "Monthly net profit (R)", { req: 1, num: 1 })}
    ${tf(A.company, "occupant", "Who will live there", { req: 1, h: "name, e.g. an employee" })}${tf(A.company, "occupantCell", "Their cell", { req: 1, type: "tel" })}</div>` : ""}
  ${T.apps.map(appBlock).join("")}
  ${co ? "" : T.apps.length < 2 ? `<button type="button" class="btn wide" id="tco" style="margin-top:12px">+ Add a co-applicant or spouse</button>` : `<button type="button" class="linkb" id="tcor" style="margin-top:8px">Remove the co-applicant</button>`}
  <div class="calc" style="margin-top:16px"><div><small>Rent as % of ${co ? "turnover" : "gross income"}</small><b id="taff">${af == null ? "—" : af + "%"}</b></div></div>
  <p class="audit">Guideline: rent should be no more than about 30% of gross income. The Rental Administrator makes the final call with the credit check.</p>
  <h3 style="margin:18px 0 8px">Documents</h3><div class="disc">${docs.map(d => `<div class="q"><p><b>${esc(d)}</b></p><div class="row"><label class="btn cam">📷 ${A.docs[d] ? "Add page" : "Take photo"}<input type="file" accept="image/*" capture="environment" data-tdoc="${esc(d)}" hidden></label><label class="btn">📎 Upload<input type="file" accept="image/*,application/pdf" multiple data-tdoc="${esc(d)}" hidden></label></div>${A.docs[d] ? `<p class="okt" style="margin:8px 0 0">✓ ${A.docs[d]} page${A.docs[d] > 1 ? "s" : ""}</p>` : ""}</div>`).join("")}</div>
  <h3 style="margin:18px 0 8px">Consent</h3><div class="legal" style="margin-bottom:14px">${esc(co ? TCONSENT_CO : TCONSENT)}</div>
  <h3 style="margin:18px 0 6px">${esc(TC.commsTitle)} <span class="h">(ask the tenant)</span></h3><p class="audit" style="margin:0 0 8px">${esc(TC.commsQ)}</p>
  <div class="seg" id="tcommsSeg">${["Yes", "No"].map(k => `<button type="button" data-tcm="${k}" aria-pressed="${A.comms === k}"><b>${k === "Yes" ? "Yes, keep me informed" : "No, thank you"}</b></button>`).join("")}</div><div style="height:14px"></div>
  ${tf(A, "notes", "Notes for the Rental Administrator", { full: 1, area: 1 })}
  </div>
  <div class="row" style="gap:8px"><button class="btn" id="tback" style="flex:1">Back</button><button class="btn" id="tsave" style="flex:1">Save</button><button class="btn acc" id="tsub" style="flex:2">Submit to the Rental Administrator</button></div></div>`; });
  bind();
  function pushTBinders() {
  binders.push(() => {
    document.querySelectorAll("[data-tt]").forEach(b => b.onclick = () => { A.type = b.dataset.tt; tenantForm(); });
    T.apps.forEach((a, i) => { const cv = document.getElementById("tsig" + i); if (cv) sigPad(cv, a); });
    const add = $("#tco"); if (add) add.onclick = () => { T.apps.push(tApplicant()); tenantForm(); };
    const rem = $("#tcor"); if (rem) rem.onclick = () => { T.apps.splice(1); tenantForm(); };
    document.querySelectorAll("[data-tdoc]").forEach(inp => inp.onchange = async () => {
      const d = inp.dataset.tdoc, fs = [...inp.files]; if (!fs.length) return; toast("Preparing…"); let i = 0;
      for (const f of fs) { const name = `doc-${d.replace(/[^\w]+/g, "-").slice(0, 28).toLowerCase()}-${Date.now()}-${i++}`; let out = null;
        if (/^image\//.test(f.type)) { const sh = await shrink(f, i); if (sh) out = new File([sh], name + ".jpg", { type: "image/jpeg" }); } else out = new File([f], name + (f.name.match(/\.\w+$/) || [".pdf"])[0], { type: f.type || "application/pdf" });
        if (out) T.files.push({ doc: d, file: out }); }
      A.docs[d] = (A.docs[d] || 0) + fs.length; toast("Added. Tap Save."); tenantForm();
    });
    document.querySelectorAll("[data-tcm]").forEach(b => b.onclick = () => { A.comms = b.dataset.tcm; document.querySelectorAll("[data-tcm]").forEach(x => x.setAttribute("aria-pressed", x === b)); $("#tcommsSeg").classList.remove("miss"); });
    $("#tback").onclick = myTenants; $("#tsave").onclick = () => saveTenant(false); $("#tsub").onclick = () => saveTenant(true);
  });
  }
  function updAff() { const e = $("#taff"); if (e) { const v = afford(T); e.textContent = v == null ? "—" : v + "%"; } }
}
const TCONSENT_CO = window.TC.company;
const TCONSENT = window.TC.person;
async function saveTenant(submit) {
  const a = T.apps[0];
  if (!a.first || !a.surname) return toast("Fill in the applicant's name", 1);
  if (submit) {
    const nm = markMissing($("#app"));
    if (nm) return toast(`${nm} field${nm > 1 ? "s are" : " is"} still empty (marked in red)`, 1);
    if (T.apps.some(x => !x.email || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x.email))) return toast("Check the email address", 1);
    if (!T.A.comms) { $("#tcommsSeg").classList.add("miss"); $("#tcommsSeg").scrollIntoView({ block: "center" }); return toast("Ask the tenant about future property-related communication: Yes or No", 1); }
    if (/^\d{13}$/.test(a.idno) && idCheck(a.idno)) return toast(idCheck(a.idno), 1);
    if (!a.idno) return toast("ID or passport number needed", 1);
    if (!a.cell && !a.email) return toast("Add a cell number or email", 1);
    if (T.A.type === "Company") { const k = T.A.company || {}; if (!k.name || !k.reg) return toast("Fill in the company / trust name and registration number", 1); if (!num(k.turnover)) return toast("Fill in the company's monthly turnover", 1); }
    else if (!num(a.gross)) return toast("Fill in the income", 1);
    if (T.A.occupy && T.A.occupy < tomorrowISO()) return toast("Move-in can't be today or in the past. The earliest is tomorrow.", 1);
    if (T.apps.some(x => !x.sig)) return toast("Each applicant must sign the consent", 1);
    if (!confirm("Submit this application to the Rental Administrator?")) return;
    T.submit = true; T.mail = tSubmitMail();
  }
  T.pending = true; T.updated = Date.now();
  try { await Local.put(T); } catch (e) { return toast("Could not save on this phone: " + e.message, 1); }
  const ok = await sync();
  toast(submit ? (ok && navigator.onLine ? "Submitted to the Rental Administrator" : "Saved on this phone. It goes to the Rental Administrator when there's signal.") : (ok && navigator.onLine ? "Saved" : "Saved on this phone"));
  if (submit) myTenants();
}
function tFields(r) { const a = r.apps[0]; return { Title: tName(r), ListingId: r.A.listingId, Property: r.A.property, AgentName: me.name, AgentEmail: me.email, ApplicantCell: a.cell, ApplicantEmail: a.email, NetIncome: tIncome(r) || null, Rent: num(r.A.rent) || null, AppData: JSON.stringify({ A: r.A, apps: r.apps.map(({ sig, ...x }) => x), log: r.log || [] }) }; }
async function syncTenant(r) {
  const stamp = r.updated, f = tFields(r);
  if (!r.id) { const it = await DB.create("Tenants", { ...f, AppStatus: "Draft" }); r.id = it.ID || it.Id; await Local.put(r); } else await DB.update("Tenants", r.id, f);
  for (const [i, a] of r.apps.entries()) if (a.sig && !a.sigSaved) { await DB.attach("Tenants", r.id, dataUrlFile(a.sig, `sig-applicant${i + 1}-${Date.now()}.png`)); a.sigSaved = true; a.sigAt = a.sigAt || new Date().toISOString(); await Local.put(r); }
  for (const x of [...(r.files || [])]) { await DB.attach("Tenants", r.id, x.file); r.files = r.files.filter(y => y.file.name !== x.file.name); await Local.put(r); }
  if (r.submit) {
    await DB.update("Tenants", r.id, { AppStatus: "Submitted", AppData: JSON.stringify({ A: r.A, apps: r.apps.map(({ sig, ...x }) => x), log: [...(r.log || []), { status: "Submitted", by: me.name, at: new Date().toISOString() }] }) });
    if (r.mail && !r.mailSent) { try { await DB.create("Outbox", { ...r.mail, Kind: "Application submitted" }); } catch (e) { console.error(e); } r.mailSent = true; }
    if (!r.contactSaved) { for (const a of r.apps) await saveContact({ first: a.first, surname: a.surname, cell: a.cell, email: a.email, property: r.A.property, listingId: r.A.listingId, comms: r.A.comms === "Yes", source: "Rental application (with agent)" }); r.contactSaved = true; }
  }
  const latest = await Local.get(r.lid); if (latest && latest.updated !== stamp) return;
  if (r.submit) await Local.del(r.lid); else { r.pending = false; await Local.put(r); }
  if (T && T.lid === r.lid) { T.id = r.id; T.pending = false; T.files = r.files; T.apps.forEach((a, i) => { a.sigSaved = r.apps[i] && r.apps[i].sigSaved; }); }
}
function tSubmitMail() {
  const a = T.apps[0], af = afford(T);
  return { Title: `New rental application: ${tName(T)} for ${T.A.property || "a property"}`, To: C.team.rentals, Cc: [C.team.office, me.email].join(";"), ReplyTo: [me.email, C.team.rentals].join(";"),
    Body: mailWrap(`Good day,<br><br>${esc(me.name)} submitted a rental application. It is under <b>Applications</b> in the app, with the documents.`,
      [["Property", T.A.property], ["Applicant", tName(T)], ["Wants to move in", T.A.occupy ? fmtD(T.A.occupy) : "not given"], ["Rent", R(num(T.A.rent))], ["Rent vs income", af == null ? "income not given" : af + "% of gross"], ["Occupants", `${T.A.adults} adult(s), ${T.A.children} child(ren)`], ["Agent", me.name + " · " + me.email]]) };
}
/* admin: applications queue and review */
async function applications() {
  view = "apps"; cardBack = applications; $("#hSub").textContent = "Applications"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${adminTabs("apps")}<button class="btn wide" id="ahome2">← Home</button><div class="card"><h2 style="font-size:22px">Rental applications</h2><p class="lead" style="margin:4px 0 12px">Newest first. Open one to review, send it to the landlord and record the decision.</p><div class="stack" id="al2"><p class="audit">Loading…</p></div></div></div>`);
  bindTabs(); $("#ahome2").onclick = home;
  let rows = []; try { rows = PREVIEW ? DB.mem.Tenants.filter(x => x.AppStatus !== "Draft") : await DB.query("Tenants", `$select=ID,Title,Property,AppStatus,AgentName,Modified&$filter=AppStatus ne 'Draft'&$orderby=Modified desc&$top=300`); } catch (e) { $("#al2").innerHTML = `<p class="err">${/does not exist/i.test(e.message) ? "The Applications list is being set up. Open the app once more in a minute." : "Could not load: " + esc(e.message.slice(0, 120))}</p>`; return; }
  $("#al2").innerHTML = rows.map(r => `<div class="item" data-ap="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Property || "")} · ${esc(r.AgentName || "")}</small></div><span class="pill ${r.AppStatus === "Approved" ? "ok" : r.AppStatus === "Declined" ? "bad" : "wait"}">${esc(TSTATUS[r.AppStatus] || r.AppStatus)}</span></div>`).join("") || `<p class="audit">No applications yet.</p>`;
  document.querySelectorAll("[data-ap]").forEach(el => el.onclick = () => reviewApp(+el.dataset.ap));
}
function moveIn(A, deposit, type) {
  const rent = num(A.rent), st = A.start || A.occupy, d = st ? new Date(st + "T12:00:00") : null;
  let first = rent, pro = "";
  if (d && d.getDate() > 1) { const y = d.getFullYear(), yd = (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0 ? 366 : 365, dim = new Date(y, d.getMonth() + 1, 0).getDate(), days = dim - d.getDate() + 1; const daily = Math.round(rent * 12 / yd * 100) / 100; first = Math.round(daily * days * 100) / 100; pro = ` (pro rata: ${days} days at R${daily.toFixed(2).replace(".", ",")} a day)`; }
  const admin = type === "Company" ? 1550 : 1250;
  const nextM = d && d.getDate() > 15 ? new Date(d.getFullYear(), d.getMonth() + 1, 1) : null;
  const rows = [["Deposit", num(deposit) || rent], ["First month's rent" + pro, first], ...(nextM ? [[`Rent for ${nextM.toLocaleString("en-ZA", { month: "long" })} ${nextM.getFullYear()} (full month)`, rent]] : []), [`Admin fee (R${admin} + VAT)`, Math.round(admin * 1.15 * 100) / 100], ["Key deposit", FEES.keyDeposit], ["Xpello (first month)", FEES.xpello], ["Ingoing inspection", FEES.inspIn]];
  return { rows, total: rows.reduce((t, r) => t + r[1], 0) };
}
const tomorrowISO = () => { const d = new Date(); d.setDate(d.getDate() + 1); return d.toISOString().slice(0, 10); };
const Rc = n => "R " + (Math.round(n * 100) / 100).toFixed(2).replace(".", ",").replace(/\B(?=(\d{3})+(?!\d))/g, " ");
async function reviewApp(id) {
  if (!navigator.onLine) return toast("Needs signal", 1);
  toast("Opening…");
  let it, X, files = [], listing = null, owners = [];
  try {
    it = PREVIEW ? DB.mem.Tenants.find(x => x.ID === id) : await sp(L("Tenants") + `/items(${id})?$select=ID,Title,Property,ListingId,AppStatus,AgentName,AgentEmail,ApplicantEmail,ApplicantCell,AppData`);
    X = JSON.parse(it.AppData || "{}"); files = await DB.attachUrls("Tenants", id).catch(() => []);
    if (X.docFolder && !PREVIEW) files = files.concat(await sp(`/_api/web/GetFolderByServerRelativeUrl('${new URL(C.site).pathname}/TenantDocs/${id}')/Files?$select=Name,ServerRelativeUrl`).then(j => j.value.map(f => ({ name: f.Name, url: f.ServerRelativeUrl }))).catch(() => []));
    if (it.ListingId && !PREVIEW) listing = await sp(L("Listings") + `/items(${it.ListingId})?$select=ID,Title,SellerName,SellerEmail,SellerCell,IntakeData,AgentName,AgentEmail,StreetNumber,StreetName,Complex,UnitNo,Suburb,Town`).catch(() => null);
    if (it.ListingId && !PREVIEW) owners = await DB.query("Sellers", `$select=IDNumber,OwnerNo&$filter=ListingId eq ${it.ListingId}&$orderby=OwnerNo`).catch(() => []);
    if (PREVIEW && it.ListingId) listing = DB.mem.Listings.find(x => x.ID === it.ListingId) || null;
  } catch (e) { return toast("Could not open: " + e.message.slice(0, 100), 1); }
  let LX = {}; try { LX = JSON.parse((listing && listing.IntakeData) || "{}"); } catch (e) {}
  const A = X.A || {}, apps = X.apps || [], st = it.AppStatus, log = X.log || [], r = { A, apps }, af = afford(r);
  const dep = (LX.r && LX.r.deposit) || A.rent, mi = moveIn(A, dep, A.type);
  const llEmail = (listing && listing.SellerEmail || "").split("/")[0].trim();
  view = "app"; $("#hSub").textContent = it.Title; document.querySelector(".navbar")?.remove();
  const kv = rows => `<table class="kv"><tbody>${rows.map(([a, b]) => `<tr><th>${esc(a)}</th><td>${esc(b ?? "")}</td></tr>`).join("")}</tbody></table>`;
  mount(`<div class="stack"><button class="btn wide" id="rback">← Back</button>
  <div class="card step"><h2>${esc(it.Title)}</h2><p class="lead">${esc(it.Property || "")} · ${esc(TSTATUS[st] || st)} · agent ${esc(it.AgentName || "")}</p>
  ${X.remote ? `<div class="note ok">Filled in online by the applicant on ${new Date(X.remote.submittedAt).toLocaleString("en-ZA")}.${X.remote.cellVerified ? ` Cell ${esc(X.remote.cellVerified.to)} confirmed with an SMS code at ${new Date(X.remote.cellVerified.at).toLocaleTimeString("en-ZA", { hour: "2-digit", minute: "2-digit" })}.` : " Cell not confirmed by SMS."} Future property-related communication: <b>${X.consent && X.consent.comms ? "Yes" : "No"}</b>.</div>` : ""}
  ${A.pre ? kv([["Pre-qualification", "rent up to " + R(num(A.rent)) + " a month"], ...(A.preOk ? [["Approved up to", R(num(A.preOk))]] : []), ["Occupants", `${A.adults} adult(s), ${A.children} child(ren)`], ["Pets", A.pets === "Yes" ? "Yes: " + (A.petsNote || "") : "No"], ["Rent vs income", af == null ? "income not given" : af + "% of " + (A.type === "Company" ? "turnover" : "gross income")]]) : ""}
  ${A.pre ? "" : kv([["Rent", R(num(A.rent))], ["Wants to move in", A.occupy ? fmtD(A.occupy) : ""], ...(A.start ? [["Lease starts", fmtD(A.start)]] : []), ["Lease", A.lease + (/^\d+$/.test(A.lease) ? " months" : "")], ["Occupants", `${A.adults} adult(s), ${A.children} child(ren)`], ["Pets", A.pets === "Yes" ? "Yes: " + (A.petsNote || "") : "No"], ["Vehicles", A.vehicles], ["Rent vs income", af == null ? "income not given" : af + "% of " + (A.type === "Company" ? "turnover" : "gross income")]])}
  ${A.type === "Company" ? `<h3 class="sec">Company / trust</h3>${kv([["Name", A.company.name + (A.company.kind && !/\(pty\)|\bcc\b|trust/i.test(A.company.name) ? ` (${A.company.kind})` : "")], ["Registration", A.company.reg], ["VAT", A.company.vat], ["Business", [A.company.business, A.company.years && A.company.years + " yrs trading"].filter(Boolean).join(" · ")], ["Address", A.company.address], ["Contact", [A.company.tel, A.company.email].filter(Boolean).join(" · ")], ["Turnover / net profit", A.company.turnover ? `${R(num(A.company.turnover))} / ${R(num(A.company.profit))} a month` : ""], ["Occupant", [A.company.occupant, A.company.occupantCell].filter(Boolean).join(" · ")]])}` : ""}
  ${apps.map((a, i) => `<h3 class="sec">${A.type === "Company" ? "Director / trustee (surety)" : i ? "Co-applicant" : "Applicant"}</h3>${kv([["Name", `${a.title} ${a.first} ${a.surname}`], ["ID", a.idno], ["Marital status", a.marital], ["Cell", a.cell], ["Email", a.email], ["Address", a.address + (a.years ? ` (${a.years} yrs)` : "")], ...(A.type === "Company" ? [["Position", [a.position, a.empYears && a.empYears + " yrs"].filter(Boolean).join(" · ")]] : [["Current landlord", [a.curLandlord, a.curLandlordTel, a.curRent && R(num(a.curRent))].filter(Boolean).join(" · ")], ["Employer", [a.employer, a.position, a.empTel, a.empYears && a.empYears + " yrs"].filter(Boolean).join(" · ")]]), [A.type === "Company" ? "Personal gross / net income" : "Gross / net income", `${R(num(a.gross))} / ${R(num(a.net))}`]])}`).join("")}
  ${A.notes ? `<div class="note" style="margin-top:12px"><b>Agent's notes:</b> ${esc(A.notes)}</div>` : ""}
  <h3 class="sec">Documents</h3><div class="files" id="tdocs">${files.map((f, i) => `<div><button type="button" class="linkb" data-tf="${i}">${esc(f.name.replace(/^doc-|-\d{10,}.*$/g, "").replace(/-/g, " ").replace(/^sig /, "signature "))}</button></div>`).join("") || `<p class="audit">None.</p>`}</div>
  ${A.pre ? "" : `<h3 class="sec">Move-in costs</h3>`}${A.pre ? "" : A.start ? "" : `<p class="audit">Worked out from the date the applicant asked for. Set the lease start date below when the landlord approves.</p>`}${A.pre ? "" : `<div id="micost">${kv([...mi.rows.map(([a, b]) => [a, Rc(b)]), ["Total before keys", Rc(mi.total)]])}</div>`}
  ${log.length ? `<h3 class="sec">History</h3><div class="files">${log.map(l => `<div>${new Date(l.at).toLocaleString("en-ZA")} · ${esc(l.status)} · ${esc(l.by || "")}${l.note ? " · " + esc(l.note) : ""}</div>`).join("")}</div>` : ""}
  </div>
  ${isAdmin ? `<div class="card"><h2 style="font-size:20px">Next step</h2>
    ${A.pre && st === "Submitted" ? `<label class="f">Approved up to (R per month) <span class="h">change it if they qualify for less</span><input id="pamt" inputmode="numeric" value="${esc(String(num(A.rent) || ""))}"></label><label class="f" style="margin-top:12px">Note <span class="h">optional, for the history</span><input id="tnote"></label><div class="row" style="gap:8px;margin-top:10px"><button class="btn acc" id="papprove" style="flex:1">Pre-approve</button><button class="btn" id="tdecline" style="flex:1">Declined</button></div><p class="audit">Pre-approving emails the tenant the amount they qualify for. Declining sends a polite no.</p>` : ""}
    ${!A.pre && st === "Submitted" ? `<p class="lead" style="margin:0 0 4px">The office may approve the tenant. Set the lease start date and approve, or decline.</p>` : ""}
    ${!A.pre && (st === "Submitted" || st === "With landlord") ? `<label class="f" style="margin-top:12px">Lease start date <span class="h">needed to approve; earliest is tomorrow</span><input id="lstart" type="date" min="${tomorrowISO()}" value="${esc((A.start || A.occupy || "") >= tomorrowISO() ? (A.start || A.occupy) : "")}"></label><label class="f" style="margin-top:12px">Note <span class="h">optional, for the history</span><input id="tnote"></label><div class="row" style="gap:8px;margin-top:10px"><button class="btn acc" id="tapprove" style="flex:1">${st === "With landlord" ? "Landlord approved" : "Approve"}</button><button class="btn" id="tdecline" style="flex:1">Declined</button></div><p class="audit">Approving emails the tenant the good news and the move-in costs. Declining sends a polite no.</p>` : ""}
    ${!A.pre && st === "Submitted" ? `<details class="card" style="margin-top:16px;background:#faf8f2;padding:12px"><summary style="cursor:pointer;font-weight:700">Not sure? Send to the landlord for acceptance</summary><label class="f" style="margin-top:10px">Landlord's email<input id="llmail" type="email" value="${esc(llEmail)}"></label><button class="btn wide" id="tolandlord" style="margin-top:10px">Send the summary to the landlord</button><p class="audit">The landlord gets the applicant's name, work, income, occupants and the affordability figure, not the documents. When they answer, open this application again and approve or decline.</p></details>` : ""}
    ${!A.pre && ["Approved", "Lease sent", "Signed"].includes(st) ? `<div id="leasebox"></div>` : ""}
  </div>` : ""}</div>`);
  $("#rback").onclick = () => (cardBack || home)();
  document.querySelectorAll("[data-tf]").forEach(b => b.onclick = async () => { const f = files[+b.dataset.tf]; const rr = await fetch(C.site + `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(f.url.replace(/'/g, "''"))}')/$value`, { headers: { Authorization: "Bearer " + await token() } }); const u = URL.createObjectURL(await rr.blob()); const w = window.open(u, "_blank"); if (!w) { const l = document.createElement("a"); l.href = u; l.download = f.name; document.body.appendChild(l); l.click(); l.remove(); } });
  const setStatus = async (status, extra, mail) => {
    X.log = [...log, { status, by: me.name, at: new Date().toISOString(), note: ($("#tnote") || {}).value || "" }];
    await DB.update("Tenants", id, { AppStatus: status, AppData: JSON.stringify(X), ...(extra || {}) });
    if (mail) await DB.create("Outbox", mail);
  };
  const tenantTo = apps.map(a => a.email).filter(Boolean).join(";");
  const cc = [C.team.rentals, it.AgentEmail].filter(Boolean).join(";");
  const b1 = $("#tolandlord"); if (b1) b1.onclick = async () => {
    const to = $("#llmail").value.trim(); if (!/@/.test(to)) return toast("Fill in the landlord's email", 1);
    try { await setStatus("With landlord", null, { Title: `Rental application for ${it.Property}`, Kind: "Application to landlord", ListingId: it.ListingId || null, To: to, Cc: cc, ReplyTo: [C.team.rentals, it.AgentEmail].filter(Boolean).join(";"),
      Body: mailWrap(`Good day${listing && listing.SellerName ? " " + esc(listing.SellerName.split(/\s|&/)[0]) : ""},<br><br>We have an application to rent <b>${esc(it.Property)}</b>. A summary is below. Please reply to this email to approve or decline it, or phone our Rental Administrator on 014 592 1629.`,
        [["Applicant", it.Title + (A.type === "Company" ? " (company / trust)" : "")], ...(A.type === "Company" ? [["Business", [A.company.business, A.company.years && A.company.years + " yrs trading"].filter(Boolean).join(" · ")], ["Signing as surety", apps.map(a => `${a.first} ${a.surname} (${a.position || "Director"})`).join("; ")], ["Occupant", A.company.occupant || ""], ["Rent vs turnover", af == null ? "" : af + "%"]] : [["Occupation / business", apps.map(a => [a.position, a.employer].filter(Boolean).join(" at ")).filter(Boolean).join("; ")], ["Years employed", apps.map(a => a.empYears).filter(Boolean).join(" / ")], ["Rent vs income", af == null ? "" : af + "% of gross"]]), ["Occupants", `${A.adults} adult(s), ${A.children} child(ren)`], ["Pets", A.pets === "Yes" ? A.petsNote || "Yes" : "None"], ["Wants to move in", A.occupy ? fmtD(A.occupy) : "to confirm"], ["Lease", A.lease + (/^\d+$/.test(A.lease) ? " months" : "")]],
        `<p>The applicant consented to this summary being shared with you. A credit check is part of our process.</p>`, 1) }); toast("Sent to the landlord"); reviewApp(id); } catch (e) { toast("Could not send: " + e.message.slice(0, 100), 1); }
  };
  const ls = $("#lstart"); if (ls) ls.onchange = () => { const m2 = moveIn({ ...A, start: ls.value }, dep, A.type); $("#micost").innerHTML = kv([...m2.rows.map(([a, b]) => [a, Rc(b)]), ["Total before keys", Rc(m2.total)]]); };
  const b2 = $("#tapprove"); if (b2) b2.onclick = async () => {
    const sd = ls ? ls.value : ""; if (!sd) return toast("Set the lease start date first", 1); if (sd < tomorrowISO()) return toast("The lease can't start today or in the past. The earliest is tomorrow.", 1);
    A.start = sd; X.A = A; Object.assign(mi, moveIn(A, dep, A.type));
    const byLL = st === "With landlord";
    if (!confirm(byLL ? "Record that the landlord approved, and email the tenant the good news with the move-in costs?" : "Approve this tenant, and email them the good news with the move-in costs?")) return;
    if (!$("#tnote").value) $("#tnote").value = byLL ? "Approved by the landlord" : "Approved by the office";
    try { await setStatus("Approved", null, tenantTo ? { Title: `Good news: your application for ${it.Property} is approved`, Kind: "Application approved", ListingId: it.ListingId || null, To: tenantTo, Cc: cc, ReplyTo: [C.team.rentals, it.AgentEmail].filter(Boolean).join(";"),
      Body: mailWrap(`Good day ${esc((apps[0] || {}).first || "")},<br><br><b>Great news!</b> ${byLL ? "The landlord has approved your" : "We have approved your"} application to rent <b>${esc(it.Property)}</b>${A.start ? `. The lease starts on <b>${esc(fmtD(A.start))}</b>` : ""}.<br><br>These are the amounts payable before you get the keys:`,
        [...mi.rows.map(([a, b]) => [a, Rc(b)]), ["Total", Rc(mi.total)]],
        `<p>Our Rental Administrator will send you the lease to sign and the payment details for our FNB trust account. Please only pay into the account she gives you, and phone the office on 014 592 1629 to confirm the account details before you pay. We will never change our banking details by email.</p>`, 1) } : null); toast(tenantTo ? "Approved · tenant emailed" : "Approved · no tenant email on file"); reviewApp(id); } catch (e) { toast("Could not update: " + e.message.slice(0, 100), 1); }
  };
  const b4 = $("#papprove"); if (b4) b4.onclick = async () => {
    const amt = num($("#pamt").value); if (!amt) return toast("Fill in the amount they qualify for", 1);
    if (!confirm(`Record that the tenant pre-qualifies for rent up to ${R(amt)} a month, and email them?`)) return;
    A.preOk = amt; X.A = A;
    try { await setStatus("Approved", null, tenantTo ? { Title: "Good news: you pre-qualify to rent through CENTURY 21 Rustenburg", Kind: "Pre-qualification approved", To: tenantTo, Cc: cc, ReplyTo: [C.team.rentals, it.AgentEmail].filter(Boolean).join(";"),
      Body: mailWrap(`Good day ${esc((apps[0] || {}).first || "")},<br><br><b>Good news!</b> You pre-qualify to rent a property at up to <b>${esc(R(amt))}</b> a month.<br><br>${esc(it.AgentName || "Your agent")} will help you find a property. When you have found one, the landlord still has to approve the application, and the move-in costs will be confirmed then.`, [], `<p>Please don't pay anything until we send you an approved application and our payment details.</p>`, 1) } : null); toast(tenantTo ? "Pre-approved · tenant emailed" : "Pre-approved · no tenant email on file"); reviewApp(id); } catch (e) { toast("Could not update: " + e.message.slice(0, 100), 1); }
  };
  const b3 = $("#tdecline"); if (b3) b3.onclick = async () => {
    if (!confirm("Record the application as declined, and email the tenant a polite no?")) return;
    try { await setStatus("Declined", null, tenantTo ? { Title: A.pre ? "Your rental pre-qualification" : `Your application for ${it.Property}`, Kind: "Application declined", ListingId: it.ListingId || null, To: tenantTo, Cc: cc, ReplyTo: [C.team.rentals, it.AgentEmail].filter(Boolean).join(";"),
      Body: mailWrap(`Good day ${esc((apps[0] || {}).first || "")},<br><br>${A.pre ? `Thank you for applying to pre-qualify for a rental. Unfortunately we can't pre-approve you at <b>${esc(R(num(A.rent)))}</b> a month at this time.` : `Thank you for applying to rent <b>${esc(it.Property)}</b>. Unfortunately the application was not successful this time.`} ${esc(it.AgentName || "Your agent")} will gladly help you find another property.`, [], "", 1) } : null); toast("Declined"); reviewApp(id); } catch (e) { toast("Could not update: " + e.message.slice(0, 100), 1); }
  };
  if (isAdmin && !A.pre) leaseBox({ id, it, X, A, apps, st, listing, LX, owners, llEmail });
}


/* ---------------- send the application to the tenant (online form, no login) ---------------- */
const b64url = a => btoa(String.fromCharCode(...a)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
async function sha256hex(t) { const d = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(t)); return [...new Uint8Array(d)].map(b => b.toString(16).padStart(2, "0")).join(""); }
async function newInvite() { const secret = b64url(crypto.getRandomValues(new Uint8Array(24))), exp = new Date(Date.now() + 14 * 864e5).toISOString(); return { secret, inv: { hash: await sha256hex(secret), exp, sentAt: new Date().toISOString(), by: me.name } }; }
const applyLink = (id, secret) => `${location.origin}${location.pathname.replace(/[^/]*$/, "")}apply.html#a=${id}.${secret}`;
const intlCell = c => { const d = String(c || "").replace(/\D/g, ""); return d.startsWith("0") ? "27" + d.slice(1) : d; };
let MYUID = null;
async function myUid() { if (MYUID === null) try { MYUID = (await sp("/_api/web/currentuser?$select=Id")).Id || 0; } catch (e) { MYUID = 0; } return MYUID; }
// writes into the vault's master Contacts list (existing columns only); finds the person by cell, then email
async function saveContact(c) {
  if (PREVIEW) { (DB.mem.Contacts = DB.mem.Contacts || []).push(c); return; }
  try {
    const cell = String(c.cell || "").replace(/\D/g, "").replace(/^27/, "0"), email = String(c.email || "").trim(), q = v => String(v).replace(/'/g, "''");
    const sel = "$select=ID,ContactRole,ContactNotes,Cell,Email,LinkedAgentsId&$top=1";
    let hit = cell ? (await DB.query("Contacts", `${sel}&$filter=Cell eq '${q(cell)}'`))[0] : null;
    if (!hit && email) hit = (await DB.query("Contacts", `${sel}&$filter=Email eq '${q(email)}'`))[0];
    const uid = await myUid(), day = new Date().toISOString().slice(0, 10);
    const note = `${day}: ${c.source || "Rental application"}${c.property ? " for " + c.property : ""} (agent ${me.name})${c.comms == null ? "" : `; future property-related communication: ${c.comms ? "yes" : "no"}`}`;
    const MS = "Collection(Edm.String)", MI = "Collection(Edm.Int32)";
    if (hit) {
      const f = { "ContactRole@odata.type": MS, ContactRole: [...new Set([...(hit.ContactRole || []), "Tenant"])], ContactNotes: [hit.ContactNotes, note].filter(Boolean).join("\n") };
      if (!hit.Cell && cell) f.Cell = cell; if (!hit.Email && email) f.Email = email;
      if (c.comms != null) f.MarketingOptIn = !!c.comms;
      if (uid && !(hit.LinkedAgentsId || []).includes(uid)) Object.assign(f, { "LinkedAgentsId@odata.type": MI, LinkedAgentsId: [...(hit.LinkedAgentsId || []), uid] });
      await DB.update("Contacts", hit.ID, f);
    } else await DB.create("Contacts", { Title: `${c.first || ""} ${c.surname || ""}`.trim() || "Contact", "ContactRole@odata.type": MS, ContactRole: ["Tenant"], EntityType: "Individual", Cell: cell, Email: email, LeadSource: "Rental application", MarketingOptIn: !!c.comms, ContactNotes: note, ...(uid ? { "LinkedAgentsId@odata.type": MI, LinkedAgentsId: [uid] } : {}) });
  } catch (e) { console.error("contact", e); }
}
function howApply(listing) {
  const prop = listing ? listing.Title : "";
  mount(`<div class="stack"><button class="btn wide" id="hback">← Back</button><div class="card"><h2 style="font-size:20px">How should the tenant apply?</h2>
    ${prop ? `<p class="lead" style="margin:4px 0 12px"><b>${esc(prop)}</b>${listing.AskingPrice && !listing.pre ? " · " + R(listing.AskingPrice) + " pm" : ""}${listing.occupy ? " · from " + fmtD(listing.occupy) : ""}</p>` : ""}
    <div class="stack"><button class="btn acc big" id="hsend">📨 Send it to the tenant<br><small style="font-weight:400">They fill it in on their phone, add documents and sign</small></button>
    <button class="btn big" id="hnow">✍️ Fill it in with the tenant now</button></div></div></div>`);
  $("#hback").onclick = () => listing && listing.pre ? preQual() : listing && !listing.ID ? typedProperty() : pickListing(); $("#hnow").onclick = () => { T = tBlank(listing); if (listing && listing.reg) T.A.reg = listing.reg; tenantForm(); }; $("#hsend").onclick = () => sendInvite(listing);
}
function sendInvite(listing) {
  if (!C.applyApi) return toast("Sending to tenants switches on once Alex has finished the setup. Fill it in with the tenant for now.", 1);
  const pre = !!(listing && listing.pre), v = { property: listing ? listing.Title : "", rent: listing ? String(listing.AskingPrice || "") : "", type: "Individual", first: "", surname: "", cell: "", email: "" };
  const inp = (k, lab, o = {}) => `<label class="f">${esc(lab)}${o.h ? ` <span class="h">${esc(o.h)}</span>` : ""}<input data-iv="${k}" type="${o.t || "text"}" ${o.num ? 'inputmode="decimal"' : ""} value="${esc(v[k])}" ${o.ro ? "readonly" : ""}></label>`;
  mount(`<div class="stack"><button class="btn wide" id="iback">← Back</button><div class="card step"><h2>Send the application</h2><p class="lead">The tenant gets a private link by email and WhatsApp. The link works for 14 days and only for this application.</p>
    ${pre ? `<h3 class="sec">Pre-qualification</h3><div class="grid">${inp("rent", "Rent to check (R per month)", { num: 1 })}</div>` : `<h3 class="sec">Property</h3><div class="grid">${inp("property", "Property address", { ro: !!listing, h: listing ? "" : "unit, complex, street number and name, suburb" })}${inp("rent", "Monthly rent (R)", { num: 1 })}</div>${listing && listing.occupy ? `<p class="audit">Occupation date: ${esc(fmtD(listing.occupy))}</p>` : ""}`}
    <h3 class="sec">Tenant</h3><div class="seg">${[["Individual", "A person"], ["Company", "Company or trust"]].map(([k, a]) => `<button type="button" data-it="${k}" aria-pressed="${v.type === k}"><b>${a}</b></button>`).join("")}</div>
    <div class="grid" style="margin-top:12px">${inp("first", "First name", { h: "contact person for a company" })}${inp("surname", "Surname")}${inp("cell", "Cell", { t: "tel" })}${inp("email", "Email", { t: "email" })}</div>
    <p class="audit">Name, cell and email are also kept in the office contacts.</p>
    <button class="btn acc wide big" id="igo" style="margin-top:12px">Send the link</button></div></div>`);
  document.querySelectorAll("[data-iv]").forEach(e => e.oninput = () => { v[e.dataset.iv] = e.value.trim(); });
  document.querySelectorAll("[data-it]").forEach(b => b.onclick = () => { v.type = b.dataset.it; document.querySelectorAll("[data-it]").forEach(x => x.setAttribute("aria-pressed", x === b)); });
  $("#iback").onclick = () => howApply(listing);
  $("#igo").onclick = async () => {
    if (pre) v.property = PREQ(v.rent);
    const miss = [["property", "property address"], ["first", "first name"], ["surname", "surname"]].filter(([k]) => !v[k]).map(x => x[1]);
    if (!num(v.rent)) miss.unshift(pre ? "rent to check" : "monthly rent");
    if (!v.cell) miss.push("cell (the SMS code goes there)"); if (!v.email) miss.push("email"); if (miss.length) return toast("Still needed: " + miss.join(", "), 1);
    const cell = v.cell.replace(/\D/g, ""); if (cell && !/^(0\d{9}|27\d{9})$/.test(cell)) return toast("The cell number should be 10 digits, e.g. 0821234567", 1);
    if (v.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v.email)) return toast("Check the email address", 1);
    if (!navigator.onLine && !PREVIEW) return toast("Needs signal to send", 1);
    const btn = $("#igo"); btn.disabled = true; btn.textContent = "Sending…";
    try {
      const { secret, inv } = await newInvite(), A = { ...tBlank(listing).A, type: v.type, property: v.property, rent: v.rent, ...(listing && listing.reg ? { reg: listing.reg } : {}) };
      const X = { A, apps: [{ first: v.first, surname: v.surname, cell: v.cell, email: v.email }], agentUid: await myUid(), invite: inv, log: [{ status: "Sent to tenant", by: me.name, at: inv.sentAt }] };
      const it = await DB.create("Tenants", { Title: `${v.first} ${v.surname}`, ListingId: A.listingId, Property: v.property, AgentName: me.name, AgentEmail: me.email, ApplicantCell: v.cell, ApplicantEmail: v.email, Rent: num(v.rent) || null, AppStatus: "Sent to tenant", AppData: JSON.stringify(X) });
      const id = it.ID || it.Id, link = applyLink(id, secret);
      await saveContact({ ...v, listingId: A.listingId, comms: null, source: "Rental application link sent" });
      v.pre = pre; if (v.email) await inviteMail(id, v, link);
      if (PREVIEW) window.__lastLink = link;
      shareInvite(id, v, link, !!v.email);
    } catch (e) { console.error(e); btn.disabled = false; btn.textContent = "Send the link"; toast("Could not send: " + e.message.slice(0, 100), 1); }
  };
}
async function inviteMail(id, v, link) {
  await DB.create("Outbox", { Title: v.pre ? "Your rental pre-qualification application" : `Your rental application for ${v.property}`, Kind: "Application link", To: v.email, Cc: me.email, ReplyTo: [me.email, C.team.rentals].join(";"),
    Body: mailWrap(`Good day ${esc(v.first)},<br><br>${v.pre ? `Thank you for your interest in renting through us. Please fill in the application online so we can check whether you pre-qualify for a rent of up to <b>${esc(R(num(v.rent)))}</b> a month.` : `Thank you for your interest in <b>${esc(v.property)}</b>. Please fill in the rental application online.`} It takes about 10 minutes. Have your ID${v.type === "Company" ? ", the company documents" : ", 3 months' payslips and 3 months' bank statements"} ready; you can take photos or upload files.`, [],
      `<p style="margin:18px 0"><a href="${link}" style="background:#BEAF87;color:#252526;padding:12px 18px;text-decoration:none;font-weight:bold">Fill in the application</a></p><p style="color:#727273;font-size:12px">This link is for you only and works for 14 days. If the button doesn't work, copy this into your browser:<br>${esc(link)}</p><p>Your agent is ${esc(me.name)}. Reply to this email or phone the office on 014 592 1629 with any questions.</p>`, 1) });
}
function shareInvite(id, v, link, mailed) {
  const msg = `Good day ${v.first}, this is ${me.name} from CENTURY 21 Rustenburg. Please fill in the ${v.pre ? "rental pre-qualification application" : "rental application for " + v.property} here (about 10 minutes, have your ID${v.type === "Company" ? " and company documents" : ", payslips and bank statements"} ready): ${link}`;
  mount(`<div class="stack"><div class="card step"><h2>Link ready</h2><p class="lead">${mailed ? `Emailed to <b>${esc(v.email)}</b>. ` : ""}Also send it on WhatsApp so the tenant sees it straight away.</p>
    <div class="stack">${v.cell ? `<a class="btn acc wide big" style="text-align:center;text-decoration:none" href="https://wa.me/${intlCell(v.cell)}?text=${encodeURIComponent(msg)}" target="_blank" rel="noopener">💬 Send on WhatsApp</a>
    <a class="btn wide" style="text-align:center;text-decoration:none" href="sms:${v.cell.replace(/\s/g, "")}?body=${encodeURIComponent(msg)}">✉️ Send as SMS</a>` : ""}
    <button class="btn wide" id="icopy">📋 Copy the link</button><button class="btn wide" id="idone">Done</button></div>
    <p class="audit" style="margin-top:12px">You'll see it under My tenants as "Sent to tenant". When they submit, it goes to the Rental Administrator and you both get an email.</p></div></div>`);
  $("#icopy").onclick = async () => { try { await navigator.clipboard.writeText(link); toast("Link copied"); } catch (e) { prompt("Copy the link:", link); } };
  $("#idone").onclick = myTenants;
}
async function inviteView(id) {
  if (!navigator.onLine && !PREVIEW) return toast("Needs signal", 1);
  let it; try { it = PREVIEW ? DB.mem.Tenants.find(x => x.ID === id) : await sp(L("Tenants") + `/items(${id})?$select=ID,Title,Property,AppStatus,AppData`); } catch (e) { return toast("Could not open: " + e.message.slice(0, 90), 1); }
  const X = JSON.parse(it.AppData || "{}"), inv = X.invite || {}, a = (X.apps || [])[0] || {}, expired = inv.exp && new Date(inv.exp) < new Date();
  mount(`<div class="stack"><button class="btn wide" id="vback">← My tenants</button><div class="card step"><h2>${esc(it.Title)}</h2><p class="lead">${esc(it.Property || "")}</p>
    <div class="files"><div>Link sent ${inv.sentAt ? new Date(inv.sentAt).toLocaleString("en-ZA") : ""} by ${esc(inv.by || "")}</div><div>${expired ? "⚠️ The link has expired" : "Works until " + (inv.exp ? new Date(inv.exp).toLocaleDateString("en-ZA") : "?")}</div><div>${esc([a.cell, a.email].filter(Boolean).join(" · "))}</div></div>
    <p class="audit">For safety the app doesn't keep a copy of the link. To remind the tenant, send a new one; the old link stops working.</p>
    <div class="stack" style="margin-top:12px"><button class="btn acc wide" id="vnew">Send a new link</button><button class="btn wide" id="vnow">Fill it in with the tenant instead</button><button class="linkb" id="vcancel">Cancel this application</button></div></div></div>`);
  $("#vback").onclick = myTenants;
  $("#vnew").onclick = async () => {
    try { const { secret, inv: n } = await newInvite(); X.invite = n; X.log = [...(X.log || []), { status: "New link sent", by: me.name, at: n.sentAt }];
      await DB.update("Tenants", id, { AppData: JSON.stringify(X) }); const link = applyLink(id, secret), v = { ...a, property: it.Property, type: (X.A || {}).type };
      if (a.email) await inviteMail(id, v, link); if (PREVIEW) window.__lastLink = link; shareInvite(id, v, link, !!a.email);
    } catch (e) { toast("Could not send: " + e.message.slice(0, 90), 1); }
  };
  $("#vnow").onclick = async () => {
    X.invite = { ...inv, hash: null }; await DB.update("Tenants", id, { AppStatus: "Draft", AppData: JSON.stringify(X) }).catch(() => {});
    T = { ...tBlank(null), id, A: { ...tBlank(null).A, ...(X.A || {}) }, apps: [{ ...tApplicant(), ...a }] }; await Local.put(T); tenantForm();
  };
  $("#vcancel").onclick = async () => { if (!confirm("Cancel this application? The link stops working.")) return; X.invite = { ...inv, hash: null }; X.log = [...(X.log || []), { status: "Cancelled", by: me.name, at: new Date().toISOString() }];
    await DB.update("Tenants", id, { AppStatus: "Cancelled", AppData: JSON.stringify(X) }); toast("Cancelled"); myTenants(); };
}
/* ---------------- lease: prepare, tenant signs, landlord signs ---------------- */
const LCACHE = window.LCACHE = {}; // preview / same-session copies of the signed PDFs
const XPELLO_T = "The Premises are registered with Xpello SA (Pty) Ltd, a breach management and eviction solution, for the full period of this Lease Agreement and any renewal. The Tenant pays the Xpello fee of R250.00 per month together with, and in addition to, the monthly Rental. This fee is compulsory and is not part of the Deposit.";
const isoAdd = (iso, m) => { if (!iso) return ""; const d = new Date(iso + "T12:00:00"); const e = new Date(d.getFullYear(), d.getMonth() + m, d.getDate() - 1, 12); return e.toISOString().slice(0, 10); };
const nice = n => (Math.round(num(n) * 100) / 100).toFixed(2).replace(/\B(?=(\d{3})+(?!\.))/g, " ");
function leaseDefaults(c) {
  const { A, apps, listing: Lg, LX, owners } = c, r = LX.r || {}, months = /^\d+$/.test(A.lease || "") ? A.lease : "12", co = A.type === "Company", a0 = apps[0] || {};
  const v = { landlord: (Lg && Lg.SellerName) || "", landlord_id: (owners || []).map(s => s.IDNumber).filter(Boolean).join(" / "), landlord_vat: "",
    unit: (Lg && Lg.UnitNo) || "", complex: (Lg && Lg.Complex) || "", streetno: (Lg && Lg.StreetNumber) || "", street: (Lg && Lg.StreetName) || "", suburb: (Lg && Lg.Suburb) || "", city: (Lg && Lg.Town) || "Rustenburg", province: "North West", postal: "",
    parking: "No", parking_no: "", store: "No", store_no: "", smoking: "No", pets: A.pets === "Yes" ? "Yes" : "No", pets_details: A.petsNote || "",
    rent: String(num(A.rent) || ""), deposit: String(num(r.deposit) || num(A.rent) || ""), disclosure: "Yes", escalation: "8",
    tb_holder: "", tb_bank: "", tb_branch: "", tb_code: "", tb_acc: "",
    agency_ref: [(a0.surname || (co && A.company.name) || "").toUpperCase(), (Lg && Lg.UnitNo) ? "U" + Lg.UnitNo : (Lg && Lg.StreetNumber) || ""].filter(Boolean).join(" "),
    t_phys: (co ? A.company.address : a0.address) || "", t_postal: "", t_home: "", t_work: (co ? A.company.tel : a0.empTel) || "", t_cell: a0.cell || "", t_email: a0.email || "", t_nok: "", t_nok_cell: "",
    pp_cell: "", pp_email: C.team.rentals, months, effective: A.start || A.occupy || "", termination: isoAdd(A.start || A.occupy, +months), key_time: "12:00",
    max_occ: String((+A.adults || 0) + (+A.children || 0) || ""), vehicles: A.vehicles || "", occupants: "", occupant_ids: "",
    water: r.water || "", elec: r.elec || "", extra: "" };
  if (co) Object.assign(v, { t1_name: A.company.name, t1_id: A.company.reg, t1_vat: A.company.vat });
  else apps.slice(0, 3).forEach((p, i) => { v[`t${i + 1}_name`] = `${p.title || ""} ${p.first} ${p.surname}`.trim(); v[`t${i + 1}_id`] = p.idno; v[`t${i + 1}_vat`] = ""; });
  return v;
}
function leaseSigners(c) { const { A, apps } = c; return A.type === "Company" ? [{ slot: "t1", name: `${apps[0].first} ${apps[0].surname} for ${A.company.name}` }] : apps.slice(0, 3).map((p, i) => ({ slot: "t" + (i + 1), name: `${p.first} ${p.surname}`.trim() })); }
function leasePdfVals(v, c) {
  const co = c.A.type === "Company", admin = co ? 1550 : 1250, mi = moveIn({ ...c.A, rent: v.rent, start: v.effective }, v.deposit, c.A.type);
  const util = (w, x) => !x ? `${w}: to be confirmed in writing by the Property Practitioner.` : /Included/.test(x) ? `${w} is included in the Rental.` : /Prepaid/.test(x) ? `${w} is supplied by a prepaid meter. The Tenant buys and pays for all ${w.toLowerCase()} used.` : `${w} is billed as per the municipal account for the Premises. The Tenant pays the amount billed, as recovered by the Landlord or the Property Practitioner, every month together with the Rental.`;
  const annex = [
    ["Amounts payable before occupation", `Before the keys are handed over, the Tenant pays in cleared funds into the Property Practitioner's trust account in item 1.19: ${mi.rows.map(([a, b]) => `${a.replace(/ \((pro rata|full month).*\)/, m => m.includes("pro rata") ? " " + m : "")} ${Rc(b)}`).join("; ")}. Total ${Rc(mi.total)}.`],
    ...(() => { const sd = v.effective ? new Date(v.effective + "T12:00:00") : null; if (!sd || sd.getDate() === 1) return []; const nm = new Date(sd.getFullYear(), sd.getMonth() + 1, 1), mn = nm.toLocaleString("en-ZA", { month: "long" }) + " " + nm.getFullYear();
      return [["Rent for the first month", sd.getDate() > 15 ? `The lease starts after the 15th of the month, so the Tenant pays the pro rata rent for the rest of the first month and the full rent for ${mn} before occupation. From then on the rent is payable monthly in advance, on or before the 1st day of each month.` : `The Tenant pays the pro rata rent for the rest of the first month before occupation, and the full rent for ${mn} on or before 1 ${mn}. From then on the rent is payable monthly in advance, on or before the 1st day of each month.`]]; })(),
    ["Key deposit (item 1.12)", `The key deposit is R1 500.00. It is held in the Property Practitioner's trust account and refunded when all keys, remotes and access tags are returned in good order at the end of the lease.`],
    ["Administration fee (item 1.13)", `The lease administration fee is R${admin === 1550 ? "1 550" : "1 250"}.00 plus VAT, payable once by the Tenant before occupation.`],
    ["Inspection fees (item 1.15)", `An ingoing inspection and an outgoing inspection are done at R${FEES.inspIn}.00 each, payable by the Tenant. Mid-term (interim) inspections are for the Landlord's account.`],
    ["Xpello (compulsory)", XPELLO_T],
    ["Water and electricity", util("Water", v.water) + " " + util("Electricity", v.elec)],
    ...(v.pets === "Yes" ? [["Pets", `The following pet(s) are allowed: ${v.pets_details || "as approved in writing by the Landlord"}. The Tenant is liable for any damage caused by them and keeps the Premises free of pet waste and odours.`]] : []),
    ...(v.escalation ? [["Rental escalation (item 1.16)", `If the lease is renewed or continues after the Initial Period, the Rental increases by ${v.escalation}% on each anniversary of the Effective Date, unless agreed otherwise in writing.`]] : []),
    ...String(v.extra || "").split(/\n+/).map(s => s.trim()).filter(Boolean).map(s => ["Further condition", s])
  ];
  const ld = iso => iso ? longDate(iso) : "";
  const ticks = [v.disclosure === "Yes" ? "disc_yes" : "disc_no", v.parking === "Yes" ? "parking_yes" : "parking_no", v.store === "Yes" ? "store_yes" : "store_no", v.smoking === "Yes" ? "smoke_yes" : "smoke_no", v.pets === "Yes" ? "pets_yes" : "pets_no"];
  const premisesLine = [v.unit && "Unit " + v.unit, v.complex, `${v.streetno} ${v.street}`.trim(), v.suburb].filter(Boolean).join(", ");
  return { ...v, rent: nice(v.rent), deposit: nice(v.deposit), key_deposit: "R 1 500.00", admin_fee: `R ${admin === 1550 ? "1 550" : "1 250"}.00 plus VAT`, insp_in: `R ${FEES.inspIn}.00`, insp_out: `R ${FEES.inspOut}.00`, escalation: v.escalation ? `${v.escalation} % (Percentage)` : "",
    tb_ref: "", effective: ld(v.effective), termination: ld(v.termination), key_return: v.termination ? `${ld(v.termination)} at ${v.key_time || "12:00"}` : "",
    spec1: "Further special conditions: see the attached Annexure (from page 20), which forms part of this Lease.", ticks, premisesLine, annex };
}
async function leaseBase(c) { return Lease.fill(window.PDFLib, await (await fetch("lease-np.pdf")).arrayBuffer(), leasePdfVals(c.X.lease.v, c)); }
function openPdf(bytes, name) {
  const ext = ((name || "").match(/\.(\w+)$/) || [, "pdf"])[1].toLowerCase(), u = URL.createObjectURL(new Blob([bytes], { type: ext === "pdf" ? "application/pdf" : "image/" + (ext === "jpg" ? "jpeg" : ext) })), w = window.open(u, "_blank");
  if (!w) { const a = document.createElement("a"); a.href = u; a.download = name || "lease.pdf"; document.body.appendChild(a); a.click(); a.remove(); }
  setTimeout(() => URL.revokeObjectURL(u), 120000);
}
async function trimSig(dataUrl) {
  if (!dataUrl) return null;
  const img = await createImageBitmap(dataUrlFile(dataUrl, "s.png")), c = document.createElement("canvas"); c.width = img.width; c.height = img.height;
  const x = c.getContext("2d"); x.drawImage(img, 0, 0); const d = x.getImageData(0, 0, c.width, c.height).data; let x0 = c.width, y0 = c.height, x1 = -1, y1 = -1;
  for (let y = 0; y < c.height; y += 2) for (let i = 0; i < c.width; i += 2) if (d[(y * c.width + i) * 4 + 3] > 20) { if (i < x0) x0 = i; if (i > x1) x1 = i; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 < 0) return null; const p = 6; x0 = Math.max(0, x0 - p); y0 = Math.max(0, y0 - p); x1 = Math.min(c.width - 1, x1 + p); y1 = Math.min(c.height - 1, y1 + p);
  const o = document.createElement("canvas"); o.width = x1 - x0 + 1; o.height = y1 - y0 + 1; o.getContext("2d").drawImage(c, x0, y0, o.width, o.height, 0, 0, o.width, o.height);
  return new Uint8Array(await (await new Promise(r => o.toBlob(r, "image/png"))).arrayBuffer());
}
async function leaseFile(c, name) {
  if (LCACHE[c.id + name]) return LCACHE[c.id + name];
  const b = await attBlob("Tenants", c.id, name).catch(() => null); return b ? new Uint8Array(await b.arrayBuffer()) : null;
}
async function saveLeaseX(c, status, logNote) {
  if (status) c.X.log = [...(c.X.log || []), { status, by: me.name, at: new Date().toISOString(), note: logNote || "" }];
  await DB.update("Tenants", c.id, { AppData: JSON.stringify(c.X), ...(status ? { AppStatus: status } : {}) });
}
function leaseBox(c) {
  const el = $("#leasebox"); if (!el) return; const L = c.X.lease, st = c.st;
  el.innerHTML = `<h3 class="sec">Lease</h3>${!L ? `<p class="audit">Fill in the lease details once. The app puts them on the TPN lease, adds the annexure (key deposit, admin fee, inspections, Xpello, water and electricity) and gets it signed.</p><button class="btn acc wide" id="lprep">Prepare the lease</button>`
    : `<div class="files"><div>${esc(L.v.months)} months from ${esc(L.v.effective ? fmtD(L.v.effective) : "?")} · rent ${esc(R(num(L.v.rent)))}</div>${(L.signed || []).map(s => `<div>✓ ${esc(s.name)} signed ${new Date(s.at).toLocaleString("en-ZA")}</div>`).join("")}</div>
      <div class="stack" style="margin-top:10px">
      ${st === "Approved" ? `<button class="btn wide" id="ledit">Edit the lease details</button><button class="btn wide" id="lprev">📄 Open the lease (unsigned, to read or print)</button><button class="btn acc wide" id="lsignT">Tenant${leaseSigners(c).length > 1 ? "s" : ""} sign now</button>` : ""}
      ${st === "Lease sent" ? `<button class="btn wide" id="lopenT">📄 Open the lease signed by the tenant</button><button class="btn acc wide" id="lsignL">Landlord signs now</button>` : ""}
      ${st === "Signed" ? `<button class="btn acc wide" id="lopenS">📄 Open the signed lease</button>` : ""}</div>
      `}${st !== "Signed" ? `<label class="btn wide" style="margin-top:10px;display:block;text-align:center">📎 Upload a lease signed on paper<input type="file" id="lpaper" accept="application/pdf,image/*" hidden></label><p class="audit">Paper instead? Open the unsigned lease, print it, get it signed and upload the signed copy here. That marks the lease as signed.</p>` : ""}`;
  const on = (k, f) => { const b = $("#" + k); if (b) b.onclick = f; };
  on("lprep", () => leaseForm(c)); on("ledit", () => leaseForm(c));
  on("lprev", async () => { try { toast("Preparing the lease…"); openPdf(await leaseBase(c), "lease-unsigned.pdf"); } catch (e) { console.error(e); toast("Could not build the lease: " + e.message.slice(0, 90), 1); } });
  const pf = $("#lpaper"); if (pf) pf.onchange = async () => {
    const f = pf.files[0]; if (!f) return; if (!navigator.onLine && !PREVIEW) return toast("Needs signal", 1);
    if (!confirm("File this as the signed lease and mark the lease as signed?")) return;
    try { const name = `lease-paper-signed-${Date.now()}.${(f.name.split(".").pop() || "pdf").toLowerCase()}`; await DB.attach("Tenants", c.id, new File([f], name, { type: f.type }));
      c.X.lease = { ...(c.X.lease || { v: leaseDefaults(c) }), signedFile: name, paper: true }; if (!PREVIEW) LCACHE[c.id + name] = null; else LCACHE[c.id + name] = new Uint8Array(await f.arrayBuffer());
      await saveLeaseX(c, "Signed", "Signed on paper; copy uploaded"); toast("Signed lease filed"); reviewApp(c.id); } catch (e) { toast("Could not upload: " + e.message.slice(0, 100), 1); }
  };
  on("lsignT", () => leaseSign(c, "tenants")); on("lsignL", () => leaseSign(c, "landlord"));
  on("lopenT", async () => { const b = await leaseFile(c, L.tenantFile); b ? openPdf(b, L.tenantFile) : toast("Open it again when you have signal", 1); });
  on("lopenS", async () => { const b = await leaseFile(c, L.signedFile); b ? openPdf(b, L.signedFile)  : toast("Open it again when you have signal", 1); });
}
function leaseForm(c) {
  const v = { ...(c.X.lease ? c.X.lease.v : leaseDefaults(c)) }; view = "leaseform"; $("#hSub").textContent = "Lease details";
  const inp = (k, lab, o = {}) => `<label class="f">${esc(lab)}${o.h ? ` <span class="h">${esc(o.h)}</span>` : ""}${o.opts ? `<select data-lv="${k}">${o.opts.map(x => `<option${x === v[k] ? " selected" : ""}>${esc(x)}</option>`).join("")}</select>` : o.area ? `<textarea data-lv="${k}" rows="3">${esc(v[k] || "")}</textarea>` : `<input data-lv="${k}" type="${o.t || "text"}" ${o.t === "number" ? 'inputmode="decimal"' : ""} value="${esc(v[k] || "")}">`}</label>`;
  const YN = ["No", "Yes"], two = (a, b) => `<div class="row" style="gap:8px"><div style="flex:1">${a}</div><div style="flex:1">${b}</div></div>`;
  const tn = c.A.type === "Company" ? [1] : leaseSigners(c).map((s, i) => i + 1);
  mount(`<div class="stack"><button class="btn wide" id="lfback">← Back</button><div class="card step"><h2>Lease details</h2><p class="lead">Filled in from the application and the listing. Check every line; this is what goes on the lease.</p>
  <h3 class="sec">Landlord</h3>${inp("landlord", "Landlord (as on the title deed)")}${two(inp("landlord_id", "ID / registration number"), inp("landlord_vat", "VAT number", { h: "if registered" }))}${inp("disclosure", "Mandatory disclosure form signed and attached", { opts: YN.slice().reverse() })}
  <h3 class="sec">Tenant${tn.length > 1 ? "s" : ""}</h3>${tn.map(n => two(inp(`t${n}_name`, c.A.type === "Company" ? "Company / trust" : `Tenant ${n}`), inp(`t${n}_id`, c.A.type === "Company" ? "Registration number" : "ID / passport"))).join("")}
  ${two(inp("t_cell", "Cell"), inp("t_email", "Email", { t: "email" }))}${inp("t_phys", "Current physical address")}${two(inp("t_work", "Work telephone"), inp("t_home", "Home telephone"))}${two(inp("t_nok", "Next of kin"), inp("t_nok_cell", "Next of kin cell"))}
  <h3 class="sec">Premises</h3>${two(inp("unit", "Unit / door no."), inp("complex", "Complex / building"))}${two(inp("streetno", "Street no."), inp("street", "Street name"))}${two(inp("suburb", "Suburb"), inp("city", "City"))}${two(inp("province", "Province"), inp("postal", "Postal code"))}
  ${two(inp("parking", "Parking bay(s)", { opts: YN }), inp("parking_no", "Bay number(s)"))}${two(inp("store", "Storeroom(s)", { opts: YN }), inp("store_no", "Storeroom number(s)"))}${two(inp("smoking", "Smoking allowed", { opts: YN }), inp("pets", "Pets allowed", { opts: YN }))}${inp("pets_details", "Pet details", { h: "number and type" })}
  <h3 class="sec">Money and dates</h3>${two(inp("rent", "Monthly rent (R)", { t: "number" }), inp("deposit", "Deposit (R)", { t: "number" }))}${inp("escalation", "Rental escalation %", { t: "number", h: "on renewal" })}
  ${two(inp("effective", "Lease starts", { t: "date" }), inp("months", "Months", { t: "number" }))}${two(inp("termination", "Lease ends", { t: "date" }), inp("key_time", "Keys back by", { t: "time" }))}
  ${two(inp("water", "Water", { opts: UTIL }), inp("elec", "Electricity", { opts: UTIL }))}
  <p class="audit">Fixed by the office and printed on the lease: key deposit R1 500, admin fee R${c.A.type === "Company" ? "1 550" : "1 250"} + VAT, inspections R250 in and R250 out, Xpello R250 a month.</p>
  <h3 class="sec">Occupants</h3>${two(inp("max_occ", "Maximum occupants", { t: "number" }), inp("vehicles", "Permanent vehicles"))}${inp("occupants", "Names of other occupants")}${inp("occupant_ids", "Their ID numbers")}
  <h3 class="sec">Tenant's bank account <span class="h">for the deposit refund, optional</span></h3>${two(inp("tb_holder", "Account holder"), inp("tb_bank", "Bank", { opts: ["", "FNB", "Standard Bank", "Absa", "Nedbank", "Capitec", "Investec", "TymeBank", "Discovery Bank", "African Bank", "Other"] }))}${two(inp("tb_code", "Branch code"), inp("tb_acc", "Account number"))}
  <h3 class="sec">Reference and extra conditions</h3>${inp("agency_ref", "Payment reference", { h: "tenant uses this when paying" })}${inp("extra", "Extra special conditions", { area: 1, h: "one per line, optional" })}
  <div class="row" style="gap:8px;margin-top:14px"><button class="btn" id="lfprev" style="flex:1">📄 Preview</button><button class="btn acc" id="lfsave" style="flex:2">Save the lease details</button></div></div></div>`);
  const read = () => document.querySelectorAll("[data-lv]").forEach(e => { v[e.dataset.lv] = e.value.trim(); });
  document.querySelector('[data-lv="effective"]').onchange = document.querySelector('[data-lv="months"]').onchange = () => { read(); if (v.effective && +v.months) { document.querySelector('[data-lv="termination"]').value = isoAdd(v.effective, +v.months); } };
  $("#lfback").onclick = () => reviewApp(c.id);
  $("#lfprev").onclick = async () => { read(); try { toast("Preparing the lease…"); openPdf(await Lease.fill(window.PDFLib, await (await fetch("lease-np.pdf")).arrayBuffer(), leasePdfVals(v, c)), "lease-preview.pdf"); } catch (e) { console.error(e); toast("Could not build: " + e.message.slice(0, 90), 1); } };
  $("#lfsave").onclick = async () => {
    read(); const miss = [["landlord", "landlord"], ["t1_name", "tenant"], ["streetno", "street number"], ["street", "street name"], ["rent", "rent"], ["deposit", "deposit"], ["effective", "start date"], ["termination", "end date"], ["water", "water"], ["elec", "electricity"]].filter(([k]) => !v[k]).map(x => x[1]);
    if (miss.length) return toast("Still needed: " + miss.join(", "), 1);
    if (v.effective !== c.A.start && v.effective < tomorrowISO()) return toast("The lease can't start today or in the past. The earliest is tomorrow.", 1);
    if (v.effective !== c.A.start) { c.A.start = v.effective; c.X.A = c.A; }
    c.X.lease = { ...(c.X.lease || {}), v, preparedBy: me.name, preparedAt: new Date().toISOString() };
    try { await saveLeaseX(c); toast("Lease details saved"); reviewApp(c.id); } catch (e) { toast("Could not save: " + e.message.slice(0, 100), 1); }
  };
}
function leaseSign(c, who) {
  const L = c.X.lease, signers = who === "tenants" ? leaseSigners(c) : [{ slot: "landlord", name: L.v.landlord }];
  view = "leasesign"; $("#hSub").textContent = "Sign the lease"; const pads = signers.map(() => ({ sig: null, ini: null }));
  const pad = (id, small) => `<div class="sigbox${small ? " ini" : ""}"><canvas id="${id}"></canvas><span class="ph">${small ? "Initials here" : "Sign here with a finger"}</span></div><div class="row" style="margin-top:6px"><button type="button" class="btn" id="${id}c">Clear</button></div>`;
  mount(`<div class="stack"><button class="btn wide" id="lsback">← Back</button><div class="card step"><h2>${who === "tenants" ? "Tenant signs the lease" : "Landlord signs the lease"}</h2>
  <p class="lead">Hand the phone to ${esc(signers.map(s => s.name).join(" and "))}. ${who === "tenants" ? "Ask them to read the lease first, including the annexure on page 20." : "The tenant has already signed. Ask the landlord to read the lease and the annexure on page 20."}</p>
  <button class="btn wide" id="lsread">📄 Read the lease</button>
  <label class="f" style="margin-top:12px">Signed at (place)<input id="lsplace" value="Rustenburg"></label>
  ${signers.map((s, i) => `<h3 class="sec">${esc(s.name)}</h3><b style="display:block;margin:6px 0">Full signature</b>${pad("lsg" + i)}<b style="display:block;margin:10px 0 6px">Initials <span class="h">(go on every page)</span></b>${pad("lin" + i, 1)}`).join("")}
  <label class="chip" style="margin-top:14px;font-weight:400"><input type="checkbox" id="lsagree"> ${who === "tenants" ? "I/we have read and accept this lease, including the annexure" : "I have read and accept this lease, including the annexure"}, and agree to sign it electronically.</label>
  <button class="btn acc wide" id="lsgo" style="margin-top:12px">Sign the lease</button></div></div>`);
  signers.forEach((s, i) => { const a = { sig: null }, b = { sig: null }; pads[i] = { a, b }; sigPad($("#lsg" + i), a); sigPad($("#lin" + i), b); });
  $("#lsback").onclick = () => reviewApp(c.id);
  $("#lsread").onclick = async () => { toast("Opening…"); const b = who === "tenants" ? await leaseBase(c) : await leaseFile(c, L.tenantFile); b ? openPdf(b) : toast("Needs signal", 1); };
  $("#lsgo").onclick = async () => {
    if (!$("#lsagree").checked) return toast("Tick the box to accept the lease first", 1);
    if (pads.some(p => !p.a.sig || !p.b.sig)) return toast("Each person signs and initials", 1);
    if (!navigator.onLine && !PREVIEW) return toast("Needs signal to file the lease", 1);
    const btn = $("#lsgo"); btn.disabled = true; btn.textContent = "Signing…";
    try {
      let bytes = who === "tenants" ? await leaseBase(c) : await leaseFile(c, L.tenantFile);
      if (!bytes) throw new Error("could not load the tenant-signed lease");
      const now = new Date(), place = $("#lsplace").value.trim() || "Rustenburg";
      for (const [i, s] of signers.entries()) bytes = await Lease.sign(window.PDFLib, bytes, s.slot, await trimSig(pads[i].a.sig), await trimSig(pads[i].b.sig), { place, date: now,
        record: `${s.slot === "landlord" ? "Landlord" : "Tenant " + s.slot.slice(1)}: ${s.name} signed and initialled at ${place} on ${now.toLocaleString("en-ZA")}, on ${me.name}'s device (office app), after ticking acceptance.` });
      const name = `lease-${who === "tenants" ? "tenant-signed" : "signed"}-${Date.now()}.pdf`;
      LCACHE[c.id + name] = bytes;
      await DB.attach("Tenants", c.id, new File([bytes], name, { type: "application/pdf" }));
      L.signed = [...(L.signed || []), ...signers.map(s => ({ name: s.name, slot: s.slot, at: now.toISOString(), by: me.name, place }))];
      if (who === "tenants") { L.tenantFile = name; await saveLeaseX(c, "Lease sent", "Tenant signed; waiting for the landlord"); }
      else {
        L.signedFile = name; await saveLeaseX(c, "Signed", "Landlord signed");
        const to = [c.apps.map(a => a.email).filter(Boolean).join(";"), c.llEmail].filter(Boolean).join(";");
        if (to) await DB.create("Outbox", { Title: `Lease signed: ${c.it.Property}`, Kind: "Lease signed", ListingId: c.it.ListingId || null, To: to, Cc: [C.team.rentals, c.it.AgentEmail].filter(Boolean).join(";"), ReplyTo: [C.team.rentals, c.it.AgentEmail].filter(Boolean).join(";"),
          Body: mailWrap(`Good day,<br><br>The lease for <b>${esc(c.it.Property)}</b> is now signed by the tenant and the landlord. Our Rental Administrator will send each of you a copy of the signed lease.`, [["Lease", `${L.v.months} months from ${fmtD(L.v.effective)}`], ["Rent", R(num(L.v.rent))]], `<p>Please keep it with your records. Payments go only into our FNB trust account as given by our Rental Administrator; phone 014 592 1629 to confirm before paying.</p>`, 1) });
      }
      toast(who === "tenants" ? "Signed · the landlord signs next" : "Lease signed by everyone"); reviewApp(c.id);
    } catch (e) { console.error(e); btn.disabled = false; btn.textContent = "Sign the lease"; toast("Could not sign: " + e.message.slice(0, 100), 1); }
  };
}

/* ---------------- buyers, matching and the offer to purchase ----------------
   Buyers list: contact, wish list and finance (no ID numbers). Offers list: the offer form, the generated OTP and the signed upload.
   Buyer ID, tax and address details are captured on the offer itself, because that is when they are needed. */
const BSTAT = ["Active", "Offer made", "Bought", "Inactive"];
const BSRC = ["Property24", "Private Property", "CENTURY 21 website", "Facebook", "Board / show day", "Walk-in or phone", "Referral", "Own database", "Other"];
const BTYPES = [["Individual", "One person", "Buys in their own name"], ["Couple", "Two people", "Spouses or partners buying together"], ["Company", "Company or CC", "Registered company or close corporation"], ["Trust", "Trust", "Buys in the name of a trust"]];
const OSTAT = ["Draft", "Printed", "Offer made", "Accepted", "Declined", "Lapsed"];
const MARB = [["unmarried", "Unmarried"], ["icop", "Married in community of property"], ["anc", "Married with antenuptial contract"], ["customary", "Customary marriage"], ["muslim", "Muslim marriage"], ["foreign", "Foreign marriage"]];
const RESB = [["citizen", "SA citizen"], ["pr", "Permanent resident"], ["abroad", "SA citizen / PR working abroad"], ["temporary", "Temporary resident"], ["asylum", "Asylum seeker / refugee"], ["foreigner", "Foreigner"]];
const bq = async (list, q, mf) => PREVIEW ? DB.mem[list].filter(mf || (() => true)) : DB.query(list, q);
const bData = r => { try { return JSON.parse(r.BuyerData || "{}"); } catch (e) { return {}; } };
const oData = r => { try { return JSON.parse(r.OfferData || "{}"); } catch (e) { return {}; } };
const bName = B => B.type === "Company" || B.type === "Trust" ? (B.ent.name || "New buyer") : B.people.slice(0, B.type === "Couple" ? 2 : 1).map(p => [p.first, p.sur].filter(Boolean).join(" ")).filter(Boolean).join(" & ") || "New buyer";
const person = () => ({ first: "", sur: "", cell: "", email: "" });
function newBuyer() { return { type: "Individual", people: [person(), person()], ent: { name: "", reg: "", sign: "" }, want: { subs: "", types: [], beds: "", min: "", max: "" }, fin: { mode: "Bond", pre: "", approved: "No", broker: "", subjectSale: "No" }, source: "Walk-in or phone", consent: { ok: false, at: null }, notes: "", log: [] }; }
let BUY = null; // buyer being edited: { id, B, it }

async function myBuyers() {
  view = "buyers"; cardBack = myBuyers; $("#hSub").textContent = "My buyers"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack"><button class="btn wide" id="bhome">← Home</button>
    <button class="btn acc big" id="bnew">+ New buyer</button>
    <div class="card"><h2 style="font-size:20px">My buyers</h2><p class="lead" style="margin:4px 0 12px">Tap a buyer to see matching listings, refer them to a colleague or make an offer.</p>
      <input id="bfind" type="search" placeholder="Search name, cell or area" autocomplete="off"><div class="stack" id="blist" style="margin-top:12px"><p class="audit">Loading…</p></div></div>
    <div class="card" id="poolc" hidden><h2 style="font-size:20px">Office pool</h2><p class="lead" style="margin:4px 0 12px">Enquiries not linked to an agent yet. Take one and it becomes yours.</p><div class="stack" id="bpool"></div></div></div>`);
  $("#bhome").onclick = home; $("#bnew").onclick = () => { BUY = { id: null, B: newBuyer() }; buyerForm(); };
  if (!navigator.onLine) { $("#blist").innerHTML = `<p class="audit">Buyers need signal. Open this again when you're online.</p>`; return; }
  let mine = [], pool = [];
  try {
    const sel = "$select=ID,Title,BuyerCell,BuyerEmail,LeadSource,BuyerStatus,MaxPrice,BuyerData,AgentName,AgentEmail,Modified";
    mine = await bq("Buyers", `${sel}&$filter=AgentEmail eq '${me.email}'&$orderby=Modified desc&$top=500`, x => x.AgentEmail === me.email);
    pool = await bq("Buyers", `${sel}&$filter=AgentEmail eq null and BuyerStatus eq 'Active'&$orderby=Created desc&$top=100`, x => !x.AgentEmail);
    mine = mine.filter(r => !bData(r).commercial); pool = pool.filter(r => !bData(r).commercial);
  } catch (e) { console.error(e); $("#blist").innerHTML = `<p class="audit">Could not load buyers: ${esc(e.message.slice(0, 120))}</p>`; return; }
  const row = r => { const B = bData(r), w = B.want || {}; return `<div class="item" data-b="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc([r.BuyerCell, w.subs, w.max && "up to " + R(num(w.max))].filter(Boolean).join(" · "))}</small></div><span class="pills">${r.LeadSource ? `<span class="pill">${esc(r.LeadSource)}</span>` : ""}<span class="pill ${r.BuyerStatus === "Active" ? "ok" : r.BuyerStatus === "Offer made" ? "wait" : ""}">${esc(r.BuyerStatus || "Active")}</span></span></div>`; };
  const draw = q => { const f = mine.filter(r => !q || (r.Title + " " + (r.BuyerCell || "") + " " + (bData(r).want || {}).subs).toLowerCase().includes(q)); $("#blist").innerHTML = f.map(row).join("") || `<p class="audit">${q ? "No buyer matches that." : "No buyers yet. Add your first one above."}</p>`; bindRows(); };
  const bindRows = () => document.querySelectorAll("[data-b]").forEach(el => el.onclick = () => buyerCard(+el.dataset.b));
  draw(""); $("#bfind").oninput = e => draw(e.target.value.trim().toLowerCase());
  if (pool.length) {
    $("#poolc").hidden = false;
    $("#bpool").innerHTML = pool.map(r => `<div class="item ro"><div><b>${esc(r.Title)}</b><small>${esc([r.LeadSource, bData(r).enquiry, fmtD(r.Modified)].filter(Boolean).join(" · "))}</small></div><button class="btn cp" data-take="${r.ID}">Take</button></div>`).join("");
    document.querySelectorAll("[data-take]").forEach(b => b.onclick = async () => { b.disabled = true; try { const r = pool.find(x => x.ID === +b.dataset.take), B = bData(r); B.log = [...(B.log || []), { at: new Date().toISOString(), by: me.name, what: "Taken from the office pool" }]; await DB.update("Buyers", r.ID, { AgentName: me.name, AgentEmail: me.email, BuyerData: JSON.stringify(B) }); toast("The buyer is yours now"); buyerCard(r.ID); } catch (e) { b.disabled = false; toast("Could not take: " + e.message.slice(0, 80), 1); } });
  }
}

// wish-list price steps: R250 000 apart, up to R10 million
const PSTEPS = Array.from({ length: 40 }, (_, i) => R((i + 1) * 250000));
const pStep = v => { const n = num(v); if (!n) return ""; return R(Math.min(10e6, Math.ceil(n / 250000) * 250000)); };
function buyerForm() {
  const B = BUY.B, P = B.people, w = B.want;
  const f = B.fin, co = B.type === "Company" || B.type === "Trust";
  w.min = pStep(w.min) || "Any"; w.max = pStep(w.max);
  view = "buyerForm"; $("#hSub").textContent = BUY.id ? "Edit buyer" : "New buyer";
  mount(() => `<div class="stack"><button class="btn wide" id="bfback">← ${BUY.id ? "Back to the buyer" : "My buyers"}</button>
  <div class="card step"><h2>Who is buying?</h2>
    <div class="seg">${BTYPES.map(([k, b, t]) => `<button type="button" data-bt="${k}" aria-pressed="${B.type === k}"><b>${b}</b><span>${t}</span></button>`).join("")}</div>
    ${co ? `<div class="grid" style="margin-top:14px">${F(B.ent, "name", B.type === "Trust" ? "Trust name" : "Registered name", { req: 1, full: 1 })}${F(B.ent, "sign", "Person who signs for it", { req: 1, h: "the contact person" })}</div>` : ""}
    ${[0, 1].slice(0, B.type === "Couple" ? 2 : 1).map(i => `<h3 style="margin:18px 0 8px">${co ? "Contact person" : B.type === "Couple" ? "Buyer " + (i + 1) : "The buyer"}</h3><div class="grid">
      ${co ? "" : F(P[i], "first", "First names", { req: 1 }) + F(P[i], "sur", "Surname", { req: 1 })}
      ${F(P[i], "cell", "Cell number", { req: i === 0, type: "tel", after: i === 0 ? `<button type="button" class="btn cp" id="bpick" style="margin-top:6px">Pick from my phone contacts</button>` : "" })}${F(P[i], "email", "Email", { type: "email" })}</div>`).join("")}
  </div>
  <div class="card step"><h2>What are they looking for?</h2><div class="grid">
    ${F(w, "subs", "Areas / suburbs", { h: "separate with commas", full: 1, ph: "e.g. Safari Gardens, Cashan, Protea Park" })}
    ${F(w, "min", "Price from", { opts: ["Any", ...PSTEPS] })}${F(w, "max", "Price up to", { opts: ["", ...PSTEPS], req: 1 })}${F(w, "beds", "Bedrooms, at least", { opts: ["", "1", "2", "3", "4", "5"] })}</div>
    <div class="chips" style="margin-top:12px">${PTYPES.map(t => `<label class="chip"><input type="checkbox" data-bty="${esc(t)}" ${w.types.includes(t) ? "checked" : ""}>${esc(t)}</label>`).join("")}</div></div>
  <div class="card step"><h2>Finance</h2><div class="grid">
    ${F(f, "mode", "How will they pay?", { opts: ["Bond", "Cash", "Bond and cash"], change: () => buyerForm() })}
    ${f.mode !== "Cash" ? F(f, "approved", "Pre-approved?", { opts: ["No", "Yes", "Busy with it"] }) + F(f, "pre", "Pre-approved / qualifying amount (R)", { num: 1 }) + F(f, "broker", "Bond originator or bank", { ph: "e.g. BetterBond, ooba, FNB" }) : ""}
    ${F(f, "subjectSale", "Must they sell a property first?", { opts: ["No", "Yes"] })}</div></div>
  <div class="card step"><h2>Where the enquiry came from</h2><div class="grid">${F(B, "source", "Lead source", { opts: BSRC })}${F(B, "notes", "Notes", { area: 1, full: 1, h: "what they liked, timing, anything useful" })}</div>
    <div class="chips" style="margin-top:12px"><label class="chip"><input type="checkbox" id="bcons" ${B.consent.ok ? "checked" : ""}>The buyer agreed that we keep their details and contact them about properties (POPIA)</label></div>
    ${B.consent.at ? `<p class="audit">Consent recorded ${esc(new Date(B.consent.at).toLocaleString("en-ZA"))}${B.consent.by ? " by " + esc(B.consent.by) : ""}</p>` : ""}
    <button class="btn acc wide big" id="bsave" style="margin-top:14px">Save buyer</button></div></div>`);
  bind();
  $("#bfback").onclick = () => BUY.id ? buyerCard(BUY.id) : myBuyers();
  document.querySelectorAll("[data-bt]").forEach(b => b.onclick = () => { B.type = b.dataset.bt; buyerForm(); });
  document.querySelectorAll("[data-bty]").forEach(c => c.onchange = () => { const t = c.dataset.bty; w.types = c.checked ? [...new Set([...w.types, t])] : w.types.filter(x => x !== t); });
  const pk = $("#bpick");
  if (pk) { if (!("contacts" in navigator && navigator.contacts.select)) pk.remove(); else pk.onclick = async () => {
    try { const props = await navigator.contacts.getProperties(); const c = (await navigator.contacts.select(props.filter(p => ["name", "tel", "email"].includes(p)), { multiple: false }))[0]; if (!c) return;
      const nm = ((c.name || []).find(Boolean) || "").trim().split(/\s+/), tel = (c.tel || []).find(Boolean) || "", em = (c.email || []).find(Boolean) || "";
      if (!co && nm.length && nm[0]) { P[0].sur = P[0].sur || (nm.length > 1 ? nm.pop() : ""); P[0].first = P[0].first || nm.join(" "); }
      if (tel) P[0].cell = tel.replace(/\s+/g, " "); if (em) P[0].email = em; buyerForm(); toast("Filled in from your contacts");
    } catch (e) { toast("Could not read the contact: " + e.message.slice(0, 60), 1); } }; }
  $("#bcons").onchange = e => { B.consent = e.target.checked ? { ok: true, at: new Date().toISOString(), by: me.name } : { ok: false, at: null }; };
  $("#bsave").onclick = async () => {
    const nm = markMissing($("#app")); if (nm) return toast(`${nm} field${nm > 1 ? "s are" : " is"} still empty (marked in red)`, 1);
    if (!B.consent.ok) return toast("Tick the POPIA consent first. Without it we may not keep the buyer's details.", 1);
    if (!navigator.onLine) return toast("No signal. Buyers save when you're online.", 1);
    const btn = $("#bsave"); btn.disabled = true;
    const p0 = P[0], f = { Title: bName(B), BuyerCell: p0.cell || "", BuyerEmail: p0.email || "", LeadSource: B.source, MaxPrice: num(w.max) || null, BuyerData: JSON.stringify(B) };
    try {
      if (BUY.id) await DB.update("Buyers", BUY.id, f);
      else { B.log = [{ at: new Date().toISOString(), by: me.name, what: "Captured" }]; f.BuyerData = JSON.stringify(B); const it = await DB.create("Buyers", { ...f, BuyerStatus: "Active", AgentName: me.name, AgentEmail: me.email }); BUY.id = it.ID || it.Id; }
      toast("Buyer saved"); buyerCard(BUY.id);
    } catch (e) { console.error(e); btn.disabled = false; toast("Could not save: " + e.message.slice(0, 100), 1); }
  };
}

async function buyerCard(id) {
  view = "buyer"; $("#hSub").textContent = "Buyer";
  mount(`<div class="stack"><p class="audit">Loading…</p></div>`);
  let it;
  try { it = PREVIEW ? DB.mem.Buyers.find(x => x.ID === id) : await sp(L("Buyers") + `/items(${id})?$select=ID,Title,BuyerCell,BuyerEmail,LeadSource,BuyerStatus,MaxPrice,BuyerData,AgentName,AgentEmail,ReferredBy,Created`); }
  catch (e) { toast("Could not open the buyer", 1); return myBuyers(); }
  const B = { ...newBuyer(), ...bData(it) }, w = B.want, f = B.fin, mineB = it.AgentEmail === me.email || isAdmin;
  BUY = { id, B, it };
  const offers = await bq("Offers", `$select=ID,Title,ListingId,OfferStatus,OfferPrice,Modified&$filter=BuyerId eq ${id}&$orderby=Modified desc`, x => x.BuyerId === id).catch(() => []);
  const kv = rows => `<table class="kv">${rows.filter(r => r[1]).map(([a, b]) => `<tr><th>${esc(a)}</th><td>${esc(b)}</td></tr>`).join("")}</table>`;
  mount(`<div class="stack"><button class="btn wide" id="bcback">← My buyers</button>
    <div class="card"><h2 style="font-size:22px">${esc(it.Title)}</h2><p class="lead" style="margin:4px 0 10px"><span class="pill ${it.BuyerStatus === "Active" ? "ok" : "wait"}">${esc(it.BuyerStatus || "Active")}</span> ${esc(B.type)} · ${esc(it.LeadSource || "")} · agent ${esc(it.AgentName || "office pool")}</p>
      ${kv([["Cell", B.people.slice(0, B.type === "Couple" ? 2 : 1).map(p => p.cell).filter(Boolean).join(" / ")], ["Email", B.people.slice(0, B.type === "Couple" ? 2 : 1).map(p => p.email).filter(Boolean).join(" / ")], ["Areas", w.subs], ["Price", [w.min && R(num(w.min)), w.max && R(num(w.max))].filter(Boolean).join(" to ")], ["Type", w.types.join(", ")], ["Bedrooms", w.beds && w.beds + "+"], ["Finance", [f.mode, f.mode !== "Cash" && f.approved === "Yes" ? "pre-approved " + (f.pre ? R(num(f.pre)) : "") : f.mode !== "Cash" ? "not pre-approved yet" : "", f.broker].filter(Boolean).join(" · ")], ["Must sell first", f.subjectSale === "Yes" ? "Yes" : ""], ["Buyer referral", B.ref ? `${B.ref.from} → ${B.ref.to}, ${fmtD(B.ref.at)} (${B.ref.pct || 10}%)${B.ref.note ? ": " + B.ref.note : ""}` : ""], ["Seller referral", B.sref ? `${B.sref.from} → ${B.sref.to}, ${fmtD(B.sref.at)} (${B.sref.pct}%): ${B.sref.prop}` : ""], ["Notes", B.notes]])}
      <p class="audit">POPIA consent: ${B.consent.ok ? "yes, " + esc(new Date(B.consent.at).toLocaleDateString("en-ZA")) : "not recorded"}</p>
      ${mineB ? `<div class="stack" style="margin-top:12px"><button class="btn acc wide big" id="boffer">Make an offer (OTP)</button>
        <div class="newrow"><button class="btn wide" id="bmatch">Matching listings</button><button class="btn wide" id="bedit">Edit</button></div>
        <div class="newrow"><button class="btn wide" id="bref">Refer to a colleague</button><button class="btn wide" id="bstat">Change status</button></div></div>` : `<p class="note">This buyer belongs to ${esc(it.AgentName || "the office pool")}.</p>`}</div>
    <div class="card" id="bmc" hidden><h2 style="font-size:20px">Matching listings</h2><div class="stack" id="bml"></div></div>
    <div class="card"><h2 style="font-size:20px">Offers</h2><div class="stack">${offers.map(o => `<div class="item" data-of="${o.ID}"><div><b>${esc(o.Title)}</b><small>${esc(R(o.OfferPrice))} · ${esc(fmtD(o.Modified))}</small></div><span class="pill ${o.OfferStatus === "Accepted" ? "ok" : o.OfferStatus === "Declined" || o.OfferStatus === "Lapsed" ? "bad" : "wait"}">${esc(o.OfferStatus)}</span></div>`).join("") || `<p class="audit">No offers yet.</p>`}</div></div>
    ${(B.log || []).length ? `<details class="card"><summary style="cursor:pointer"><b>History</b></summary>${(B.log || []).map(l => `<p class="audit">${esc(new Date(l.at).toLocaleString("en-ZA"))} · ${esc(l.by)}: ${esc(l.what)}</p>`).join("")}</details>` : ""}</div>`);
  $("#bcback").onclick = myBuyers;
  document.querySelectorAll("[data-of]").forEach(el => el.onclick = () => offerCard(+el.dataset.of));
  if (!mineB) return;
  $("#bedit").onclick = () => { BUY.B = JSON.parse(JSON.stringify(B)); buyerForm(); };
  $("#boffer").onclick = () => pickOfferListing(B);
  $("#bmatch").onclick = async () => { $("#bmc").hidden = false; $("#bml").innerHTML = `<p class="audit">Looking…</p>`; const m = await matchListings(B); $("#bml").innerHTML = m.slice(0, 25).map(x => lstRow(x, "data-mo")).join("") || `<p class="audit">No active listing fits the wish list right now.</p>`; document.querySelectorAll("[data-mo]").forEach(el => el.onclick = () => { cardBack = () => buyerCard(id); listingCard(+el.dataset.mo); }); $("#bmc").scrollIntoView({ behavior: "smooth" }); };
  $("#bstat").onclick = () => {
    const s = prompt("New status: " + BSTAT.join(", "), it.BuyerStatus || "Active"); if (!s) return; const v = BSTAT.find(x => x.toLowerCase() === s.trim().toLowerCase()); if (!v) return toast("Use one of: " + BSTAT.join(", "), 1);
    B.log = [...(B.log || []), { at: new Date().toISOString(), by: me.name, what: "Status: " + v }];
    DB.update("Buyers", id, { BuyerStatus: v, BuyerData: JSON.stringify(B) }).then(() => buyerCard(id)).catch(e => toast(e.message.slice(0, 80), 1));
  };
  $("#bref").onclick = () => referBuyer(id, it, B);
}

// active sale listings, with the bits matching needs
let LST = null;
async function saleListings() {
  if (LST && Date.now() - LST.at < 300000) return LST.rows;
  const rows = await bq("Listings", `$select=ID,Title,Suburb,Town,PropertyType,AskingPrice,AgentName,AgentEmail,ListingStatus,IntakeData${hasLT ? ",ListingType" : ""}&$filter=ListingStatus eq 'Active'&$top=1000`, x => x.ListingStatus === "Active");
  const out = rows.filter(r => typeOf(r) === "Sale").map(r => { let X = {}; try { X = JSON.parse(r.IntakeData || "{}"); } catch (e) {} const c = (X.f && X.f.c) || {}; return { ID: r.ID, Title: r.Title, Suburb: r.Suburb || "", Town: r.Town || "", PropertyType: r.PropertyType || "", price: num(r.AskingPrice), beds: num(c.bed), baths: num(c.bath), AgentName: r.AgentName, AgentEmail: r.AgentEmail }; });
  LST = { at: Date.now(), rows: out }; return out;
}
const lstRow = (x, attr) => `<button type="button" class="item" ${attr}="${x.ID}" style="text-align:left;width:100%"><div><b>${esc(x.Title)}</b><small>${esc([x.Suburb, x.PropertyType, x.beds && x.beds + " bed", x.baths && x.baths + " bath", x.AgentName].filter(Boolean).join(" · "))}</small></div><span class="pill">${esc(R(x.price))}</span></button>`;
async function matchListings(B) {
  const w = B.want, rows = await saleListings(), lo = num(w.min) * 0.9, hi = num(w.max) * 1.1 || 1e12;
  const subs = String(w.subs || "").toLowerCase().split(",").map(s => s.trim()).filter(Boolean);
  return rows.filter(x => x.price && x.price >= lo && x.price <= hi && (!subs.length || subs.some(s => (x.Suburb + " " + x.Town).toLowerCase().includes(s))) && (!w.types.length || w.types.includes(x.PropertyType)) && (!num(w.beds) || !x.beds || x.beds >= num(w.beds)))
    .sort((a, b) => Math.abs(a.price - num(w.max)) - Math.abs(b.price - num(w.max)));
}

async function referBuyer(id, it, B) {
  let kind = "buyer";
  mount(`<div class="stack"><button class="btn wide" id="rfback">← Back to the buyer</button><div class="card step"><h2>Refer ${esc(it.Title)}</h2>
    <h3 style="margin:4px 0 8px">What are you referring?</h3>
    <div class="seg"><button type="button" data-rk="buyer" aria-pressed="true"><b>Buyer referral</b><span>your colleague helps them buy; the buyer moves to them</span></button>
      <button type="button" data-rk="seller" aria-pressed="false"><b>Seller referral</b><span>they have a property to sell; your colleague lists it, the buyer stays with you</span></button></div>
    <p class="lead" id="rflead" style="margin-top:12px"></p>
    <div class="grid"><label class="f req full">Colleague<select id="rfto"><option value="">Loading…</option></select></label>
    <label class="f req full" id="rfpropl" hidden>Address of the property to sell<input id="rfprop" autocomplete="off" value="${esc((B.sub && B.sub.addr) || "")}"></label>
    <label class="f">Your referral share (% of the total commission)<input id="rfpct" value="10" inputmode="numeric"><span class="h">office rule: 10% unless you agreed more</span></label>
    <label class="f full">Note to your colleague<textarea id="rfnote"></textarea></label></div>
    <button class="btn acc wide big" id="rfgo" style="margin-top:12px"></button></div></div>`);
  const setK = k => { kind = k; document.querySelectorAll("[data-rk]").forEach(x => x.setAttribute("aria-pressed", x.dataset.rk === k));
    $("#rflead").textContent = k === "buyer" ? "The buyer moves to your colleague. The buyer referral is logged and goes onto the accepted-offer email to the Sales Administrator, so your share is remembered." : "Your colleague gets the seller's details to list their property. The seller referral is logged on this buyer and on the listing, so your share is remembered at the offer stage.";
    $("#rfpropl").hidden = k !== "seller"; $("#rfpropl").classList.toggle("req", k === "seller");
    $("#rfnote").placeholder = k === "buyer" ? "e.g. wants 3 bedrooms in Cashan, pre-approved, call after 5pm" : "e.g. must sell before buying, wants a valuation this week";
    $("#rfgo").textContent = k === "buyer" ? "Refer the buyer" : "Refer the seller"; };
  document.querySelectorAll("[data-rk]").forEach(b => b.onclick = () => setK(b.dataset.rk)); setK("buyer");
  $("#rfback").onclick = () => buyerCard(id);
  let users = [];
  try { users = PREVIEW ? [{ Title: "Test Colleague", Email: "colleague@century21.co.za" }] : (await sp("/_api/web/siteusers?$select=Title,Email,PrincipalType&$filter=PrincipalType eq 1&$top=500")).value; } catch (e) { console.error(e); }
  try { const known = new Set(users.map(u => String(u.Email || "").toLowerCase())); for (const r of await roster()) if (r.Email && !known.has(String(r.Email).toLowerCase())) users.push({ Title: r.Title, Email: r.Email }); } catch (e) { console.warn("roster", e); }
  users = users.filter(u => u.Email && /@/.test(u.Email) && u.Email.toLowerCase() !== me.email && !/admin@|^rustenburg@/i.test(u.Email)).sort((a, b) => a.Title.localeCompare(b.Title));
  $("#rfto").innerHTML = `<option value="">Choose…</option>` + users.map(u => `<option value="${esc(u.Email.toLowerCase())}">${esc(u.Title)}</option>`).join("");
  $("#rfgo").onclick = async () => {
    const to = $("#rfto").value; if (!to) return toast("Choose the colleague", 1);
    const prop = $("#rfprop").value.trim(); if (kind === "seller" && !prop) return toast("Fill in the address of the property to sell", 1);
    const u = users.find(x => x.Email.toLowerCase() === to), note = $("#rfnote").value.trim(), pct = num($("#rfpct").value) || 10, now = new Date().toISOString();
    const r = { kind, from: me.name, fromEmail: me.email, to: u.Title, toEmail: to, at: now, note, pct, ...(kind === "seller" ? { prop } : {}) };
    if (kind === "buyer") B.ref = r; else B.sref = r;
    B.log = [...(B.log || []), { at: now, by: me.name, what: `${kind === "buyer" ? "Buyer" : "Seller"} referral to ${u.Title}${kind === "seller" ? " (" + prop + ")" : ""} – ${pct}%` }];
    try {
      await DB.update("Buyers", id, kind === "buyer" ? { AgentName: u.Title, AgentEmail: to, ReferredBy: me.name, BuyerData: JSON.stringify(B) } : { BuyerData: JSON.stringify(B) });
      const p = B.people[0] || {};
      await DB.create("Outbox", { Title: `${kind === "buyer" ? "Buyer" : "Seller"} referral: ${it.Title}`, Kind: kind === "buyer" ? "Buyer referral" : "Seller referral", To: to, Cc: me.email, ReplyTo: me.email,
        Body: mailWrap(`Hi ${esc(u.Title.split(" ")[0])},<br><br>${esc(me.name)} has sent you a <b>${kind === "buyer" ? "buyer" : "seller"} referral</b>. ${kind === "buyer" ? "The buyer is now under <b>My buyers</b> in the office app." : `They want to sell their property. When you capture the listing, fill in <b>Seller referral: ${esc(me.name)} (${pct}%)</b> on the mandate step.`}`,
          [["Referral type", kind === "buyer" ? "Buyer referral" : "Seller referral"], ["Client", it.Title], ["Cell", p.cell || ""], ["Email", p.email || ""], kind === "buyer" ? ["Looking for", [B.want.subs, B.want.max && "up to " + R(num(B.want.max))].filter(Boolean).join(", ")] : ["Property to sell", prop], ["Note", note], ["Referral share", `${pct}% of the total commission to ${me.name}`]]) });
      toast(`${kind === "buyer" ? "Buyer" : "Seller"} referral sent to ${u.Title}`); kind === "buyer" ? myBuyers() : buyerCard(id);
    } catch (e) { console.error(e); toast("Could not refer: " + e.message.slice(0, 90), 1); }
  };
}
/* ---- the offer ---- */
let OF = null; // { id, buyerId, listingId, B, lst: {it, X, sellers}, v }
async function pickOfferListing(B) {
  mount(`<div class="stack"><button class="btn wide" id="poback">← Back to the buyer</button><div class="card"><h2 style="font-size:20px">Which property?</h2><p class="lead" style="margin:4px 0 12px">Active sales listings of the office. Matches for this buyer are on top.</p>
    <input id="pofind" type="search" placeholder="Search address or suburb" autocomplete="off"><div class="stack" id="polist" style="margin-top:12px"><p class="audit">Loading…</p></div></div></div>`);
  $("#poback").onclick = () => buyerCard(BUY.id);
  let rows = [], m = [];
  try { rows = await saleListings(); m = await matchListings(B); } catch (e) { $("#polist").innerHTML = `<p class="audit">Could not load listings: ${esc(e.message.slice(0, 100))}</p>`; return; }
  const ids = new Set(m.map(x => x.ID)), all = [...m, ...rows.filter(x => !ids.has(x.ID)).sort((a, b) => a.Title.localeCompare(b.Title))];
  const draw = q => { $("#polist").innerHTML = all.filter(x => !q || (x.Title + " " + x.Suburb).toLowerCase().includes(q)).slice(0, 80).map(x => lstRow(x, "data-pol")).join("") || `<p class="audit">Nothing found.</p>`; document.querySelectorAll("[data-pol]").forEach(el => el.onclick = () => startOffer(+el.dataset.pol)); };
  draw(""); $("#pofind").oninput = e => draw(e.target.value.trim().toLowerCase());
}
async function loadOfferListing(lid) {
  const it = PREVIEW ? DB.mem.Listings.find(x => x.ID === lid) : await sp(L("Listings") + `/items(${lid})?$select=ID,Title,StreetNumber,StreetName,Complex,UnitNo,Suburb,Town,ErfNumber,PropertyType,SellerName,SellerType,SellerCell,SellerEmail,SellerDetails,MoonRef,IntakeData,AgentName,AgentEmail,ListingStatus,AskingPrice`).catch(async e => { if (!/400/.test(e.message)) throw e; return sp(L("Listings") + `/items(${lid})`); });
  let X = {}; try { X = JSON.parse(it.IntakeData || "{}"); } catch (e) {}
  let sellers = [];
  try { sellers = await bq("Sellers", `$select=OwnerNo,FirstNames,Surname,IDNumber,MaritalStatus,Cell,Email,ResidentialAddress,BondAccount,PrivateData&$filter=ListingId eq ${lid}&$orderby=OwnerNo`, x => x.ListingId === lid); } catch (e) { console.warn("sellers", e); }
  if (X.owners) sellers = sellers.slice(0, Math.max(+X.owners, 1));
  return { it, X, sellers };
}
const addDaysISO = n => { const d = new Date(); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); };
async function saveOffer(status, what) {
  const it = OF.lst.it, d = { B: OF.B, v: OF.v, files: OF.files || [], log: [...(OF.log || []), { at: new Date().toISOString(), by: me.name, what }] };
  OF.log = d.log;
  const f = { Title: `${it.Title}${it.Suburb ? ", " + it.Suburb : ""} – ${bName(OF.B)}`, ListingId: OF.listingId, BuyerId: OF.buyerId, OfferPrice: num(OF.v.price), OfferStatus: status, OfferData: JSON.stringify(d) };
  if (OF.id) await DB.update("Offers", OF.id, f);
  else { const r = await DB.create("Offers", { ...f, AgentName: me.name, AgentEmail: me.email }); OF.id = r.ID || r.Id; }
  OF.status = status;
}
// South African ID: 13 digits, valid date, Luhn check digit; DOB (yyyy-mm-dd) must match when given
function saIdOk(id, dob) {
  id = String(id).replace(/\s/g, ""); if (!/^\d{13}$/.test(id)) return false;
  let sum = 0; for (let i = 0; i < 13; i++) { let d = +id[12 - i]; if (i % 2) { d *= 2; if (d > 9) d -= 9; } sum += d; }
  if (sum % 10) return false;
  const mm = +id.slice(2, 4), dd = +id.slice(4, 6); if (mm < 1 || mm > 12 || dd < 1 || dd > 31) return false;
  return !dob || dob.slice(2, 4) + dob.slice(5, 7) + dob.slice(8, 10) === id.slice(0, 6);
}
const dLong = s => s ? new Date(s + "T12:00:00").toLocaleDateString("en-ZA", { day: "numeric", month: "long", year: "numeric" }) : "";
const rands = n => num(n) ? "R " + num(n).toLocaleString("en-ZA", { minimumFractionDigits: 2, maximumFractionDigits: 2 }).replace(/,/g, ".").replace(/ /g, " ") : "";
// conveyancers the office works with (vault: 6 App data/conveyancers.json) and agent PPRA numbers (AgentProfiles list)
let CONV = null;
async function conveyancers() {
  if (CONV) return CONV;
  try { CONV = (await regFile(REG_DIR + "conveyancers.json")).firms || []; localStorage.setItem("conv", JSON.stringify(CONV)); }
  catch (e) { try { CONV = JSON.parse(localStorage.getItem("conv") || "[]"); } catch (x) { CONV = []; } }
  return CONV;
}
async function myPpra() {
  const loc = VA ? "" : localStorage.getItem("ppra"); if (loc) return loc;
  if (PREVIEW) return "";
  try { const r = await DB.query("AgentProfiles", `$select=ID,PPRA&$filter=Email eq '${me.email}'&$top=1`); if (r[0] && r[0].PPRA) { localStorage.setItem("ppra", r[0].PPRA); return r[0].PPRA; } } catch (e) {}
  return "";
}
async function savePpra(n) {
  n = String(n || "").trim(); if (!n || (!VA && localStorage.getItem("ppra") === n)) return; if (!VA) localStorage.setItem("ppra", n);
  if (PREVIEW) return;
  try { const r = await DB.query("AgentProfiles", `$select=ID&$filter=Email eq '${me.email}'&$top=1`); if (r[0]) await DB.update("AgentProfiles", r[0].ID, { PPRA: n }); else await DB.create("AgentProfiles", { Title: me.name, Email: me.email, PPRA: n }); } catch (e) { console.warn("ppra", e); }
}
// date of birth from a South African ID number (yyyy-mm-dd), or "" if it isn't one
function dobFromId(id) {
  id = String(id || "").replace(/\s/g, ""); if (!/^\d{13}$/.test(id)) return "";
  const yy = +id.slice(0, 2), mm = id.slice(2, 4), dd = id.slice(4, 6), cy = new Date().getFullYear() % 100;
  if (+mm < 1 || +mm > 12 || +dd < 1 || +dd > 31) return "";
  return (yy > cy ? "19" : "20") + id.slice(0, 2) + "-" + mm + "-" + dd;
}
const NA = [["solar", "11.2 Solar installation and SSEG registration", ["Solar"]], ["gas", "11.3 Gas certificate", ["Gas"]], ["efence", "11.4 Electric fence certificate", ["Electric Fencing", "Electric fence"]], ["borehole", "11.5 Borehole compliance", ["Borehole"]]];
// MOON listings keep their sellers as text: "Name, email, +27…  Name, email, +27…"
function parseSellerDetails(t) {
  const out = [], seen = new Set(); let cur = null;
  const done = () => { if (cur && cur.name && !/^(n\/?a|none|null|-)$/i.test(cur.name) && !seen.has(cur.name.toLowerCase())) { seen.add(cur.name.toLowerCase()); out.push(cur); } cur = null; };
  for (let part of String(t || "").split(/\s*,\s*/)) {
    part = part.trim(); if (!part) continue;
    const ph = /^(\+?\d[\d ]*\d|\d)(?:\s+(.*))?$/.exec(part);
    if (ph) { const d = ph[1].replace(/\D/g, "").replace(/^27(?=\d{9}$)/, "0"); if (cur && /^0\d{9}$/.test(d) && !/^0(\d)\1{8}$/.test(d)) cur.cell = d; done(); if (ph[2]) cur = { name: ph[2].trim(), email: "", cell: "" }; continue; }
    if (/@/.test(part)) { if (cur && !/^(no@reply|none@provided)/i.test(part)) cur.email = part; continue; }
    if (cur && cur.name && cur.name !== part) done();
    if (!cur) cur = { name: part, email: "", cell: "" };
  }
  done(); return out.slice(0, 6).map(x => ({ ...x, name: x.name === x.name.toUpperCase() ? x.name.toLowerCase().replace(/(^|[\s'-])\S/g, c => c.toUpperCase()) : x.name }));
}
const MARS = s => /in community/i.test(s || "") ? "icop" : /out of community|antenuptial/i.test(s || "") ? "anc" : "unmarried";
function offerDefaults(lst, B) {
  const X = lst.X, m = X.m || {}, p = X.p || {}, it = lst.it, fx = (X.f && X.f.x) || {}, cust = ((X.f && X.f.custom) || []).join(" ");
  const estate = /Deceased/i.test(it.SellerType || ""), jur = estate || /Company|Trust|CC/i.test(it.SellerType || ""), J = X.jur || {}, E = X.est || {};
  const has = keys => keys.some(k => fx[k] || new RegExp(k, "i").test(cust));
  // seller: the listing's seller records; old listings only have a name, cell and email
  const split = n => { const w = String(n || "").trim().split(/\s+/); return { first: w.length > 1 ? w.slice(0, -1).join(" ") : w[0] || "", sur: w.length > 1 ? w[w.length - 1] : "" }; };
  let sellers = lst.sellers.map(x => ({ first: x.FirstNames || "", sur: x.Surname || "", id: x.IDNumber || "", cell: x.Cell || "", email: x.Email || "", addr: x.ResidentialAddress || "", marital: MARS(x.MaritalStatus), bondAcc: x.BondAccount || "" }));
  if (!sellers.length && !jur) {
    const md = parseSellerDetails(it.SellerDetails);
    if (md.length) sellers = md.map(x => ({ ...split(x.name), id: "", cell: x.cell, email: x.email, addr: "", marital: "unmarried", bondAcc: "", src: "MOON" }));
    else {
      const names = String(it.SellerName || "").split(/\s*(?:&|\band\b|\/|;)\s*/i).filter(Boolean).slice(0, 4), cells = String(it.SellerCell || "").split(/\s*\/\s*/), ems = String(it.SellerEmail || "").split(/\s*\/\s*/);
      sellers = names.map((n, i) => ({ ...split(n), id: "", cell: cells[i] || "", email: ems[i] || "", addr: "", marital: "unmarried", bondAcc: "" }));
    }
  }
  return {
    price: String(num(it.AskingPrice) || ""), deposit: "", depDays: "7", vat: m.vat === "Yes" ? "inc" : "na", bond: "", bondAuto: true, fin: B.fin.mode, broker: B.fin.broker || "",
    subj: B.fin.subjectSale === "Yes" ? "Yes" : "No", subOn: "registration", sub: { erf: "", town: "", addr: "", unit: "", scheme: "" }, subDate1: "", subDate2: "",
    occ: "reg", occDate: "", occRent: "", specLevies: "None", removed: "", included: "", plans: "", special: "",
    na: Object.fromEntries(NA.map(([k, , keys]) => [k, !has(keys)])),
    tenant: p.tenant === "Yes" ? (p.tenantName || "") : "", leaseExp: "", leaseRent: "",
    conv: "", convFirm: m.atty || "", convEmail: "", convTel: "", other: "", otherSplit: "", accDate: addDaysISO(3), accTime: "17:00", ppra: localStorage.getItem("ppra") || "",
    layout: C.otpAdaptive ? "adaptive" : "classic",
    comm: String(m.comm || "7.5"), commDisc: false, commMode: "pct", commNew: "", commAmt: "", commVat: "plus", commOk: false,
    sellers, regOwn: null,
    sjur: estate ? { kind: "estate", name: E.dec ? "Estate Late " + E.dec : it.SellerName || "", reg: E.estno || E.master || "", sign: E.exec || "", signId: "", cap: "Executor", res: E.letters || "", auth: E.type || "Letters of executorship", add: addSig() }
      : jur ? { kind: /Trust/i.test(it.SellerType || "") ? "trust" : "company", name: J.name || it.SellerName || "", reg: J.reg || "", sign: J.sign || "", signId: "", cap: /Trust/i.test(it.SellerType || "") ? "Trustee" : "Director", res: "", auth: "Resolution", add: addSig() } : null,
    buyers: B.type === "Company" || B.type === "Trust" ? [{ first: B.ent.sign || "", sur: "", id: "", dob: "", tax: "", email: B.people[0].email, cell: B.people[0].cell, marital: "", res: "citizen", addr: "" }]
      : B.people.slice(0, B.type === "Couple" ? 2 : 1).map(x => ({ first: x.first, sur: x.sur, id: "", dob: "", tax: "", email: x.email, cell: x.cell, marital: "unmarried", res: "citizen", addr: "" })),
    ent: { ...B.ent, tax: "", cap: B.type === "Trust" ? "Trustee" : "Director", res: "", add: addSig() } };
}
// additional signatory: the family member who signs with the executor of a deceased estate, or a second director / trustee
function addSig() { return { name: "", id: "", rel: "", relOther: "", cap: "" }; }
const RELS = ["", "Son", "Daughter", "Husband", "Wife", "Spouse", "Brother", "Sister", "Father", "Mother", "Other"];
function addSigCap(a, estate) {
  if (!a || !String(a.name || "").trim()) return "";
  if (estate) { const r = a.rel === "Other" ? String(a.relOther || "").trim() : a.rel; return (r ? r + " of the deceased / heir" : "Heir / family member"); }
  return String(a.cap || "").trim() || "Duly authorised";
}
function addSigForm(a, estate, ids) {
  return estate ? `<h3 style="margin:16px 0 4px">Additional signatory (family member)</h3><p class="audit" style="margin:0 0 8px">Usually the executor and one family member sign (e.g. a son, daughter, spouse or sister of the deceased). Optional.</p>
      <div class="grid">${F(a, "name", "Full names")}${ids ? F(a, "id", "ID number") : ""}${F(a, "rel", "Relationship to the deceased", { opts: RELS })}${F(a, "relOther", "If other: relationship", { ph: "e.g. nephew, grandson" })}</div>`
    : `<h3 style="margin:16px 0 4px">Second signatory (optional)</h3><p class="audit" style="margin:0 0 8px">A second director, member or trustee who also signs.</p>
      <div class="grid">${F(a, "name", "Full names")}${ids ? F(a, "id", "ID number") : ""}${F(a, "cap", "Capacity", { ph: "e.g. Director, duly authorised" })}</div>`;
}
// the registered owners (title deed) from the property register: Alex, Catherine and admins only
async function offerRegOwners(lst) {
  try {
    await regIndex();
    const it = lst.it, g = lst.X.reg; let k = g && g.k, pid = g && g.pid, label = g && (g.addr || g.erf);
    if (!pid) {
      const t = String(it.Title || "").replace(/,?\s*South Africa\s*$/i, ""), um = /^\(Unit\s*([^,]*),\s*([^)]*)\)\s*(.*)$/i.exec(t);
      const unit = (um ? um[1] : it.UnitNo || "").trim(), scheme = (um ? um[2] : it.Complex || "").trim(), rest = um ? um[3] : t;
      const street = (it.StreetNumber ? it.StreetNumber + " " + (it.StreetName || "") : rest.split(",")[0]).trim(), sub = norm(it.Suburb || rest.split(",")[1] || "");
      const tries = [unit && unit !== "0" && scheme ? scheme + " " + unit : "", street].filter(Boolean);
      for (const q of tries) { const r = await regQuery(q, 12); const hits = r.hits.filter(h => !sub || norm(subName(h[1])).includes(sub.split(" ")[0]) || sub.includes(norm(subName(h[1])).split(" ")[0]));
        const h = hits.length === 1 ? hits[0] : hits.find(x => norm(x[2]).startsWith(norm(q))) || (hits.length && r.hits.length <= 3 ? hits[0] : null);
        if (h) { k = h[1]; pid = String(h[0]); label = h[2].split(" · ")[0] + ", " + subName(k); break; } }
    }
    if (!pid) return { found: false };
    // agents without owner access: the office service gives this one listing's owners and ID numbers (and logs the lookup)
    if (!(await canSeeOwners())) {
      if (!C.applyApi || PREVIEW) return { found: false };
      const j = await regApiGet(`/api/offer/sellers?listing=${encodeURIComponent(it.ID || OF.listingId)}&k=${encodeURIComponent(k)}&id=${encodeURIComponent(pid)}`);
      return { found: true, k, pid, label, owners: j.owners || [], ids: j.ids || [], src: j.src || "valuation roll" };
    }
    const d = await regOwners(k), o = d[pid], ov = ((await ownerUpdates())[pid]) || null, who = ov ? ov.o : o && o.o;
    // owners' ID numbers from the original valuation roll (restricted file, read only when an offer is made, not kept on the phone)
    let ids = [];
    if (!(o && o.d) && !ov) try { if (!OWN_IDS) OWN_IDS = await regFile(OWN_DIR + "own-ids.json"); ids = OWN_IDS[pid] || []; } catch (e) { console.warn("owner ids", e); }
    return { found: true, k, pid, label, owners: who ? who.split(";").map(x => x.trim()).filter(Boolean) : [], ids, src: ov ? "updated by the office" : o && o.d ? "LOOM transfer " + fmtD(o.d) : "valuation roll" };
  } catch (e) { console.warn("register owners", e); return null; }
}
let OWN_IDS = null;
// put the title-deed ID numbers on the sellers whose names match (surname plus a first name)
function applyIds(v, ids) {
  if (!ids || !ids.length) return 0; let n = 0; const W = s => norm(s).split(" ").filter(t => t.length > 1);
  for (const s of v.sellers) { if (s.id) continue; const sw = W(s.first + " " + s.sur);
    const hit = ids.find(([nm]) => { const iw = W(nm); return iw.length && sw.filter(t => iw.includes(t)).length >= Math.min(2, sw.length); }) || (ids.length === 1 && v.sellers.length === 1 && !ids[0][0] ? ids[0] : null);
    if (hit) { s.id = hit[1]; s.idSrc = "valuation roll"; n++; } }
  return n;
}
const tcase = s => String(s || "").toLowerCase().replace(/(^|[\s'-])\S/g, c => c.toUpperCase());
async function startOffer(lid) {
  toast("Preparing the offer…");
  try {
    const lst = await loadOfferListing(lid), B = BUY.B, v = offerDefaults(lst, B);
    if (!v.ppra) v.ppra = await myPpra();
    OF = { id: null, buyerId: BUY.id, listingId: lid, B, lst, v, status: "Draft" };
    offerForm();
  } catch (e) { console.error(e); toast("Could not open the listing: " + e.message.slice(0, 90), 1); }
}
async function offerCard(oid) {
  try {
    const it = PREVIEW ? DB.mem.Offers.find(x => x.ID === oid) : await sp(L("Offers") + `/items(${oid})?$select=ID,Title,ListingId,BuyerId,OfferStatus,OfferData,AgentName,AgentEmail`);
    const d = oData(it), lst = await loadOfferListing(it.ListingId), v = { ...offerDefaults(lst, d.B), ...d.v };
    OF = { id: oid, buyerId: it.BuyerId, listingId: it.ListingId, B: d.B, lst, v, status: it.OfferStatus, files: d.files || [], log: d.log || [], agentEmail: it.AgentEmail };
    offerForm();
  } catch (e) { console.error(e); toast("Could not open the offer: " + e.message.slice(0, 90), 1); }
}
const offerComm = v => +(v.commDisc && v.commMode !== "amt" && num(v.commNew) ? num(v.commNew) : num(v.comm) || 7.5);
// brokerage including VAT: a percentage plus VAT, or an agreed rand amount (plus or including VAT)
const offerBrok = v => { const p = num(v.price); if (v.commDisc && v.commMode === "amt" && num(v.commAmt)) return Math.round(num(v.commAmt) * (v.commVat === "incl" ? 100 : 115)) / 100; return Math.round(p * offerComm(v) / 100 * 115) / 100; };
const commText = v => v.commDisc && v.commMode === "amt" && num(v.commAmt) ? `agreed amount ${R(num(v.commAmt))} ${v.commVat === "incl" ? "including" : "plus"} VAT = ${R(offerBrok(v))} incl. VAT` : `${offerComm(v)}% + VAT = ${R(offerBrok(v))}`;
function offerForm() {
  const v = OF.v, it = OF.lst.it, co = OF.B.type === "Company" || OF.B.type === "Trust", done = ["Offer made", "Accepted"].includes(OF.status);
  const price = num(v.price), dep = num(v.deposit), comm = offerComm(v), seesIds = true; // the OTP needs the sellers' ID numbers, whoever makes the offer
  if (v.bondAuto && v.fin !== "Cash" && price) v.bond = String(Math.max(0, price - dep));
  $("#hSub").textContent = "Offer to purchase"; view = "offer";
  const seg = (k, opts) => `<div class="seg">${opts.map(([val, b, t]) => `<button type="button" data-ov="${k}" data-val="${val}" aria-pressed="${v[k] === val}"><b>${b}</b>${t ? `<span>${t}</span>` : ""}</button>`).join("")}</div>`;
  const person = (b, i, kind) => `<div class="grid">${F(b, "first", "First names", { req: 1 })}${F(b, "sur", "Surname", { req: 1 })}
      ${kind === "seller" && !seesIds ? `<label class="f">ID number<input value="Seller fills it in on the printed offer" disabled></label>` : F(b, "id", "ID or passport number", { req: kind !== "seller", h: b.idSrc ? "from the title deed (valuation roll) · check against the seller's ID" : kind === "seller" ? "" : "date of birth fills in from a South African ID" })}
      ${kind === "seller" ? "" : F(b, "dob", "Date of birth", { type: "date" }) + F(b, "tax", "Income tax number", { h: num(v.price) >= 2e6 ? "required: price R2 million or more" : "" })}
      ${F(b, "cell", "Mobile", { type: "tel" })}${F(b, "email", "Email", { type: "email" })}
      ${kind === "sig" ? "" : `<label class="f">Marital status<select data-m="${kind}:${i}">${MARB.map(([k, l]) => `<option value="${k}" ${b.marital === k ? "selected" : ""}>${esc(l)}</option>`).join("")}</select></label>`}
      ${kind === "seller" ? "" : `<label class="f">Residency<select data-r="${kind}:${i}">${RESB.map(([k, l]) => `<option value="${k}" ${b.res === k ? "selected" : ""}>${esc(l)}</option>`).join("")}</select></label>`}
      ${F(b, "addr", "Residential address", { full: 1 })}</div>`;
  mount(() => `<div class="stack"><button class="btn wide" id="ofback">← Back to the buyer</button>
  ${done ? `<div class="note ok"><b>${esc(OF.status)}.</b> The signed offer is filed. Changes now go through the Sales Administrator.</div>` : ""}
  <div class="card step"><h2>${esc(it.Title)}</h2><p class="lead">${esc([it.Suburb, it.ErfNumber, "listed at " + R(num(it.AskingPrice)), "listing agent " + (it.AgentName || "")].filter(Boolean).join(" · "))}</p>
    <p class="audit">Buyer: ${esc(bName(OF.B))}. Property and the seller's disclosure (Annexure A) come from the listing.</p></div>
  <div class="card step"><h2>Price and deposit</h2><div class="grid">
    ${F(v, "price", "Offer price (R)", { num: 1, req: 1 })}${F(v, "deposit", "Deposit (R)", { num: 1, h: "0 if none" })}${F(v, "depDays", "Deposit paid within (days)", { num: 1 })}
    ${F(v, "vat", "VAT", { opts: ["na", "inc", "exc"], h: "na = not applicable, inc = inclusive, exc = exclusive" })}</div>
    <p class="audit" id="ofbal"></p></div>
  <div class="card step"><h2>Finance</h2>${seg("fin", [["Cash", "Cash", ""], ["Bond", "Bond", ""], ["Bond and cash", "Bond and cash", ""]])}
    ${v.fin !== "Cash" ? `<div class="grid" style="margin-top:12px">${F(v, "bond", "Bond amount (R)", { num: 1, req: 1, h: "price less deposit; change it if the bond is different" })}${F(v, "broker", "Bond originator / bank")}</div>` : ""}
    <h3 style="margin:18px 0 8px">Subject to the sale of the buyer's property?</h3>${seg("subj", [["No", "No", ""], ["Yes", "Yes", ""]])}
    ${v.subj === "Yes" ? `<div class="grid" style="margin-top:12px">${F(v.sub, "addr", "Address of the buyer's property", { req: 1, full: 1 })}${F(v.sub, "erf", "Erf number")}${F(v.sub, "town", "Township")}${F(v.sub, "unit", "Unit (sectional title)")}${F(v.sub, "scheme", "Scheme name")}</div>
      <h3 style="margin:14px 0 8px">Condition is met upon</h3>${seg("subOn", [["sale", "Sale", "an offer on their property"], ["registration", "Registration", "their property transfers"]])}
      <p class="audit">The other option is struck through on the offer, with initial blocks next to it.</p>
      <div class="grid" style="margin-top:12px">${F(v, "subDate1", "Offer on their property by", { type: "date" })}${F(v, "subDate2", "Its conditions fulfilled by", { type: "date" })}</div>` : ""}</div>
  <div class="card step"><h2>Occupation</h2>${seg("occ", [["reg", "On registration", "of transfer"], ["date", "On a date", "before registration"]])}
    <div class="grid" style="margin-top:12px">${v.occ === "date" ? F(v, "occDate", "Occupation date", { type: "date", req: 1 }) : ""}${F(v, "occRent", "Occupational interest per month (R)", { num: 1, h: v.occ === "date" ? "paid by the buyer until registration" : "if the seller stays on after registration" })}</div>
    <div class="grid" style="margin-top:12px">${F(v, "tenant", "Existing tenant (if any)")}${v.tenant ? F(v, "leaseExp", "Lease expiry") + F(v, "leaseRent", "Monthly rental (R)", { num: 1 }) : ""}</div></div>
  <div class="card step"><h2>Items and conditions</h2><div class="grid">
    ${F(v, "included", "Movable items included in the sale", { area: 1, full: 1 })}${F(v, "removed", "Items the seller will remove", { area: 1, full: 1 })}
    ${F(v, "plans", "Structures without approved plans", { area: 1, full: 1, h: "as told by the seller; empty if none known" })}
    ${F(v, "specLevies", "Special levies (sectional title / estate)")}
    ${F(v, "special", "Special conditions", { area: 1, full: 1, h: "one per line; a continuation page is added if it is long" })}</div>
    <h3 style="margin:18px 0 8px">Clauses that don't apply</h3><p class="audit" style="margin:0 0 8px">Ticked clauses are struck through on the offer, with initial blocks next to them for the buyer and seller. Pre-ticked from the listing's features.</p>
    <div class="chips">${NA.map(([k, l]) => `<label class="chip"><input type="checkbox" data-na="${k}" ${v.na[k] ? "checked" : ""}>${esc(l)} – not applicable</label>`).join("")}</div></div>
  <div class="card step"><h2>The seller</h2><p class="audit" style="margin:0 0 8px">From the listing. Check and complete before printing.</p>
    <div id="ofreg"></div>
    ${v.sjur ? `<div class="grid">${F(v.sjur, "name", v.sjur.kind === "estate" ? "Estate name" : v.sjur.kind === "trust" ? "Trust name" : "Registered name", { req: 1, full: 1 })}${F(v.sjur, "reg", v.sjur.kind === "estate" ? "Estate number (Master's reference)" : v.sjur.kind === "trust" ? "Master's reference (IT number)" : "Registration number")}</div>
      <h3 style="margin:16px 0 8px">Represented and authorised by</h3><div class="grid">${F(v.sjur, "sign", v.sjur.kind === "estate" ? "Executor (full names)" : "Signatory (full names)", { req: 1 })}${seesIds ? F(v.sjur, "signId", "ID number") : ""}${F(v.sjur, "cap", "Capacity", { opts: ["Director", "Member", "Trustee", "Executor", "Authorised representative"] })}${F(v.sjur, "auth", "Authority", { opts: ["Resolution", "Letters of executorship", "Letters of authority (Section 18(3))", "Letters of authority (trust)", "Power of attorney"] })}${F(v.sjur, "res", "Authority dated", { type: "date" })}</div>${addSigForm(v.sjur.add || (v.sjur.add = addSig()), v.sjur.kind === "estate", seesIds)}`
    : v.sellers.map((s, i) => `<h3 style="margin:${i ? 16 : 0}px 0 8px">Seller ${i + 1}</h3>${person(s, i, "seller")}`).join("") + (v.sellers.length < 2 ? `<button class="btn wide" id="ofsadd" style="margin-top:12px">+ Add a second seller / spouse</button>` : "")}</div>
  <div class="card step"><h2>The ${co ? "buyer" : OF.v.buyers.length > 1 ? "buyers" : "buyer"}</h2>
    ${co ? `<div class="grid">${F(v.ent, "name", OF.B.type === "Trust" ? "Trust name" : "Registered name", { req: 1, full: 1 })}${F(v.ent, "reg", OF.B.type === "Trust" ? "Master's reference (IT number)" : "Registration number", { req: 1 })}${F(v.ent, "tax", "Income tax number")}</div>
      <h3 style="margin:16px 0 8px">Represented and authorised by</h3><div class="grid">${F(v.ent, "cap", "Capacity", { opts: ["Director", "Member", "Trustee", "Authorised representative"] })}${F(v.ent, "res", "Resolution dated", { type: "date", h: "resolution authorising the purchase and the signatory" })}</div>` : ""}
    ${v.buyers.map((b, i) => `<h3 style="margin:16px 0 8px">${co ? "Signatory" : "Buyer " + (i + 1)}</h3>${person(b, i, co ? "sig" : "buyer")}`).join("")}
    ${co ? addSigForm(v.ent.add || (v.ent.add = addSig()), false, true) : ""}
    ${!co && v.buyers.length < 2 ? `<button class="btn wide" id="ofadd" style="margin-top:12px">+ Add a second buyer / spouse</button>` : ""}</div>
  <div class="card step"><h2>Commission</h2>
    <p class="lead" style="margin:0 0 10px">Mandate: <b>${esc(v.comm)}% + VAT</b>${price ? " = " + esc(R(price * num(v.comm) / 100 * 1.15)) : ""}</p>
    <label class="chip"><input type="checkbox" id="ofdisc" ${v.commDisc ? "checked" : ""}>I gave the seller a commission discount</label>
    ${v.commDisc ? `<div style="margin-top:12px">${seg("commMode", [["pct", "New percentage", "e.g. 6% plus VAT"], ["amt", "Agreed amount", "e.g. R200 000 flat"]])}</div>
      <div class="grid" style="margin-top:12px">${v.commMode === "amt" ? F(v, "commAmt", "Agreed commission (R)", { num: 1, req: 1 }) + F(v, "commVat", "VAT", { opts: ["plus", "incl"], h: "plus = VAT added on top; incl = amount already includes VAT" }) : F(v, "commNew", "New commission (%)", { num: 1, req: 1, h: "plus VAT" })}</div>` : ""}
    <label class="chip" style="margin-top:12px"><input type="checkbox" id="ofcok" ${v.commOk ? "checked" : ""}><span id="ofcomm"></span></label></div>
  <div class="card step"><h2>Conveyancer, agencies and deadline</h2>
    <div class="grid"><label class="f full">Conveyancing firm<select id="ofconv"><option value="">Choose from the firms we work with…</option></select><span class="h">fills in the firm's details; the instruction goes to the firm</span></label>
</div>
    <div class="grid" style="margin-top:12px">${F(v, "convFirm", "Firm", { h: "the seller's choice" })}${F(v, "convTel", "Firm phone", { type: "tel" })}${F(v, "convEmail", "Firm email", { type: "email", h: "the firm's general address, not a staff member" })}${F(v, "conv", "Conveyancer (name)", { h: "optional" })}
    ${F(v, "other", "Other agency sharing the commission", { h: "empty if only CENTURY 21 Rustenburg" })}${F(v, "otherSplit", "Other agency's split (%)", { num: 1, h: "e.g. 50" })}<label class="f">CENTURY 21 Rustenburg split (%)<input id="ofc21" disabled></label>
    ${F(v, "accDate", "Offer open for acceptance until", { type: "date", req: 1 })}${F(v, "accTime", "Time", { type: "time", req: 1 })}
    ${F(v, "ppra", "Your PPRA registration number", { req: 1, h: "fills in by itself once saved; printed in the header of every page" })}</div></div>
  <div class="card step"><h2>Print and sign</h2>
    <h3 style="margin:0 0 8px">OTP layout</h3>${seg("layout", [["adaptive", "Adaptive (new)", "shows only the parties on this offer"], ["classic", "Classic", "the fixed form, all boxes"]])}
    <p class="lead" style="margin-top:12px">Download the offer, print it and have it signed in wet ink. Then upload the signed copy here: a PDF, or photos of each page (they're turned into one PDF).</p>
    <div class="stack"><button class="btn acc wide big" id="ofpdf">Download the offer (PDF)</button>
    ${OF.id ? `<button class="btn pri wide big" id="ofup">Upload the signed offer</button>` : ""}
    ${(OF.files || []).map(f => `<p class="audit">Filed: ${esc(f.name)} · ${esc(f.who)} · ${esc(new Date(f.at).toLocaleString("en-ZA"))}</p>`).join("")}</div></div></div>`);
  bind();
  const fieldOf = lbl => [...document.querySelectorAll("#app label.f")].find(l => l.textContent.trim().startsWith(lbl));
  const upd = () => {
    const p = num(v.price), d = num(v.deposit), c = offerComm(v);
    if (v.bondAuto && v.fin !== "Cash") { v.bond = p ? String(Math.max(0, p - d)) : ""; const bl = fieldOf("Bond amount"); const bi = bl && bl.querySelector("input"); if (bi && document.activeElement !== bi) bi.value = v.bond; }
    const c21 = $("#ofc21"); if (c21) c21.value = v.other || num(v.otherSplit) ? String(100 - (num(v.otherSplit) || 50)) + "%" : "100%";
    const b = $("#ofbal"); if (b) b.textContent = `Balance: ${R(p - d)}${v.fin !== "Cash" ? " · Bond " + R(num(v.bond)) : ""}`;
    const cm = $("#ofcomm"); if (cm) cm.textContent = `I confirm the commission: ${commText(v)}${v.commDisc ? " (discount given)" : ""}`;
  };
  upd();
  document.querySelectorAll("#app input").forEach(i => i.addEventListener("input", upd));
  const bl = fieldOf("Bond amount"); if (bl) bl.querySelector("input").addEventListener("input", () => { v.bondAuto = false; });
  // date of birth from the ID number
  document.querySelectorAll("#app label.f").forEach(l => { if (!/^ID or passport/.test(l.textContent.trim())) return; const idIn = l.querySelector("input"), dobL = l.nextElementSibling, dobIn = dobL && dobL.querySelector("input[type=date]"); if (!idIn || !dobIn) return;
    idIn.addEventListener("input", () => { const d = dobFromId(idIn.value); if (d) { dobIn.value = d; dobIn.dispatchEvent(new Event("input")); } }); });
  $("#ofback").onclick = () => buyerCard(OF.buyerId);
  document.querySelectorAll("[data-ov]").forEach(b => b.onclick = () => { v[b.dataset.ov] = b.dataset.val; if (b.dataset.ov === "commMode") v.commOk = false; offerForm(); });
  document.querySelectorAll("#app input, #app select").forEach(i => i.addEventListener("change", () => { if (/^Agreed commission|^New commission|^VAT$/.test((i.closest("label") || {}).textContent || "")) { v.commOk = false; const c = $("#ofcok"); if (c) c.checked = false; } }));
  document.querySelectorAll("[data-m]").forEach(s => s.onchange = () => { const [k, i] = s.dataset.m.split(":"); (k === "seller" ? v.sellers : v.buyers)[+i].marital = s.value; });
  document.querySelectorAll("[data-r]").forEach(s => s.onchange = () => { const [, i] = s.dataset.r.split(":"); v.buyers[+i].res = s.value; });
  document.querySelectorAll("[data-na]").forEach(c => c.onchange = () => { v.na[c.dataset.na] = c.checked; });
  $("#ofdisc").onchange = e => { v.commDisc = e.target.checked; v.commOk = false; offerForm(); };
  $("#ofcok").onchange = e => { v.commOk = e.target.checked; };
  const add = $("#ofadd"); if (add) add.onclick = () => { v.buyers.push({ first: "", sur: "", id: "", dob: "", tax: "", email: "", cell: "", marital: v.buyers[0].marital, res: "citizen", addr: v.buyers[0].addr }); offerForm(); };
  const sadd = $("#ofsadd"); if (sadd) sadd.onclick = () => { v.sellers.push({ first: "", sur: "", id: "", cell: "", email: "", addr: v.sellers[0] ? v.sellers[0].addr : "", marital: v.sellers[0] ? v.sellers[0].marital : "unmarried", bondAcc: "" }); offerForm(); };
  // conveyancer picker: the instruction goes to the firm, so this fills the firm's details only
  conveyancers().then(list => {
    const sel = $("#ofconv"); if (!sel) return;
    sel.innerHTML += list.map((f, i) => `<option value="${i}" ${v.convFirm && v.convFirm === f.firm ? "selected" : ""}>${esc(f.firm)}${f.deals ? ` (${f.deals} deals)` : ""}</option>`).join("");
    const setF = (k, val) => { v[k] = val || ""; const l = fieldOf({ conv: "Conveyancer (name)", convFirm: "Firm", convEmail: "Firm email", convTel: "Firm phone" }[k]); if (l) l.querySelector("input").value = v[k]; };
    sel.onchange = () => { const f = list[+sel.value]; if (!f) return; setF("convFirm", f.firm); setF("convTel", f.tel); setF("convEmail", f.email || ""); setF("conv", (f.conveyancers || []).length === 1 ? f.conveyancers[0] : ""); };
  });
  // registered owners (title deed) against the sellers on the offer
  const regNote = () => { const el = $("#ofreg"), g = v.regOwn; if (!el || !g || g.none) return;
    if (!g.found) { el.innerHTML = `<div class="note" style="margin-bottom:12px">Couldn't find this property in the register to check the registered owners. Check the title deed.</div>`; return; }
    const names = v.sjur ? 1 : v.sellers.filter(x => (x.first + x.sur).trim()).length, n = g.owners.length;
    el.innerHTML = `<div class="note ${n && n <= names ? "ok" : ""}" style="margin-bottom:12px"><b>Title deed (register):</b> ${g.owners.map(esc).join("; ") || "no owner on record"} <span class="audit">· ${esc(g.label || "")} · ${esc(g.src)}</span>
      ${n > names && !v.sjur ? `<br><b>⚠ ${n} registered owners, ${names} seller${names === 1 ? "" : "s"} on the offer.</b> Every registered owner must sign. <button type="button" class="btn cp" id="ofregadd">Add the registered owners</button>` : n && n <= names ? "<br>✓ Every registered owner is on the offer." : ""}</div>`;
    const b = $("#ofregadd"); if (b) b.onclick = () => { const have = v.sellers.filter(x => (x.first + x.sur).trim()), haveN = have.map(x => norm(x.first + " " + x.sur));
      for (const o of g.owners) { const w = tcase(o).split(/\s+/); if (haveN.some(h => norm(o).split(" ").filter(t => t.length > 2).some(t => h.includes(t)))) continue; have.push({ first: w.slice(1).join(" "), sur: w[0] || "", id: "", cell: "", email: "", addr: "", marital: "unmarried", bondAcc: "", src: "register" }); }
      v.sellers = have.length ? have : v.sellers; if (seesIds) applyIds(v, g.ids); offerForm(); toast("Registered owners added. Check the name order (the roll lists the surname first)."); }; };
  if (v.regOwn === null || v.regOwn === undefined) offerRegOwners(OF.lst).then(r => { v.regOwn = r || { none: 1 }; if (!r || !r.found) return regNote();
    if (r && r.found && !v.sjur && !v.sellers.some(x => (x.first + x.sur).trim()) && r.owners.length) v.sellers = r.owners.map(o => { const w = tcase(o).split(/\s+/); return { first: w.slice(1).join(" "), sur: w[0] || "", id: "", cell: "", email: "", addr: "", marital: "unmarried", bondAcc: "", src: "register" }; });
    const n = r && r.found && !v.sjur && seesIds ? applyIds(v, r.ids) : 0;
    if (n) toast(`${n} ID number${n > 1 ? "s" : ""} filled in from the title deed (valuation roll). Check against the seller's ID.`);
    if (view === "offer") offerForm(); });
  else regNote();
  $("#ofpdf").onclick = async () => {
    const nm = markMissing($("#app")); if (nm) return toast(`${nm} field${nm > 1 ? "s are" : " is"} still empty (marked in red)`, 1);
    if (num(v.deposit) > num(v.price)) return toast("The deposit is more than the price", 1);
    if (num(v.otherSplit) && !v.other.trim()) return toast("Fill in the name of the other agency, or clear its split", 1);
    if (!v.commOk) { $("#ofcok").closest(".card").scrollIntoView({ behavior: "smooth", block: "center" }); return toast("Confirm the commission first", 1); }
    const badId = v.buyers.find(b => b.id && /^\d+$/.test(b.id.replace(/\s/g, "")) && !saIdOk(b.id, b.dob));
    if (badId && !confirm(`The ID number for ${badId.first} ${badId.sur} doesn't pass the South African ID check${badId.dob ? " or doesn't match the date of birth" : ""}. Download anyway?`)) return;
    savePpra(v.ppra);
    const btn = $("#ofpdf"); btn.disabled = true; btn.textContent = "Preparing…";
    try {
      const r = await buildOtp();
      await saveOffer(OF.status === "Draft" ? "Printed" : OF.status, "Offer PDF downloaded");
      openPdf(r.bytes, `OTP ${it.Title.replace(/[^\w ]+/g, " ").trim()}.pdf`);
      if (r.over.length) toast("Some long entries were shortened to fit. Check the PDF.", 1);
      offerForm();
    } catch (e) { console.error(e); btn.disabled = false; btn.textContent = "Download the offer (PDF)"; toast("Could not build the offer: " + e.message.slice(0, 100), 1); }
  };
  const up = $("#ofup"); if (up) up.onclick = signedUpload;
}
async function buildOtp() {
  if (!window.PDFLib || !window.OTP) throw new Error("the PDF tools did not load. Open the app once with signal");
  const v = OF.v, it = OF.lst.it, X = OF.lst.X, m = X.m || {}, p = X.p || {}, f = (X.f && X.f.c) || {}, ss = v.sellers || [], J = v.sjur;
  const price = num(v.price), dep = num(v.deposit), bond = v.fin === "Cash" ? 0 : (num(v.bond) || price - dep), comm = offerComm(v), brok = offerBrok(v);
  const seesIds = true; // seller ID numbers belong on the OTP, whoever makes the offer (Alex, 7 Dec 2026)
  const addr = [it.UnitNo && "Unit " + it.UnitNo, it.Complex, [it.StreetNumber, it.StreetName].filter(Boolean).join(" ")].filter(Boolean).join(", ");
  const full = [addr, it.Suburb, it.Town].filter(Boolean).join(", "), sect = /sectional/i.test(p.own || "") || !!it.UnitNo;
  const co = OF.B.type === "Company" || OF.B.type === "Trust";
  const pn = x => [x.first, x.sur].filter(Boolean).join(" ");
  const sig = v.buyers[0] || {};
  const vals = {
    s1_name: J ? "" : ss[0] ? pn(ss[0]) : it.SellerName, s1_id: !J && seesIds && ss[0] ? ss[0].id : "",
    s2_name: !J && ss[1] ? pn(ss[1]) : "", s2_id: !J && seesIds && ss[1] ? ss[1].id : "",
    sj_name: J ? J.name : "", sj_reg: J ? J.reg : "",
    rep_seller: J && J.sign ? `Represented by ${J.sign}, ${J.cap || "Director"}, duly authorised – see the seller information sheet (page 15)` : "",
    p1_name: co ? "" : pn(v.buyers[0]), p1_id: co ? "" : v.buyers[0].id, p1_tax: co ? "" : v.buyers[0].tax,
    p2_name: !co && v.buyers[1] ? pn(v.buyers[1]) : "", p2_id: !co && v.buyers[1] ? v.buyers[1].id : "", p2_tax: !co && v.buyers[1] ? v.buyers[1].tax : "",
    pj_name: co ? v.ent.name : "", pj_reg: co ? v.ent.reg : "", pj_tax: co ? v.ent.tax : "",
    rep_buyer: co ? `Represented by ${pn(sig)}, ${v.ent.cap || "Director"}, duly authorised – see the purchaser information sheet (page 14)` : "",
    erf: p.legal || it.ErfNumber, township: it.Suburb, address: [addr, it.Town].filter(Boolean).join(", "), size: f.land ? f.land + " " + (f.landUnit || "m²") : "",
    rates: m.rates ? rands(m.rates) : "", hoa: !sect && m.levy ? rands(m.levy) : "", unit: sect ? it.UnitNo : "", scheme: sect ? (p.scheme || it.Complex) : "", levies: sect && m.levy ? rands(m.levy) : "",
    price: rands(price), price_w: OTP.words(price), dep: dep ? rands(dep) : "R 0.00", dep_w: dep ? OTP.words(dep) : "Nil", bal: rands(price - dep), bal_w: OTP.words(price - dep),
    bond: bond ? rands(bond) : "N/A", bond_w: bond ? OTP.words(bond) : "", dep_days: dep ? v.depDays : "",
    sub_erf: v.subj === "Yes" ? v.sub.erf : "", sub_town: v.subj === "Yes" ? v.sub.town : "", sub_addr: v.subj === "Yes" ? v.sub.addr : "", sub_unit: v.subj === "Yes" ? v.sub.unit : "", sub_scheme: v.subj === "Yes" ? v.sub.scheme : "",
    cond_date1: v.subj === "Yes" ? dLong(v.subDate1) : "", cond_date2: v.subj === "Yes" ? dLong(v.subDate2) : "",
    occ_date: v.occ === "date" ? dLong(v.occDate) : "On registration of transfer", occ_rent: num(v.occRent) ? rands(v.occRent) + " per month" : "",
    levies_special: sect ? v.specLevies : "", removed: v.removed, included: v.included, plans: v.plans, special: v.special,
    lease_tenant: v.tenant, lease_exp: v.tenant ? v.leaseExp : "", lease_rent: v.tenant && num(v.leaseRent) ? rands(v.leaseRent) : "",
    brokerage: brok.toLocaleString("en-ZA", { minimumFractionDigits: 2 }).replace(/,/g, ".") + (v.commDisc && v.commMode === "amt" ? " (agreed, incl. VAT)" : ` (${comm}% + VAT)`),
    split_c21: v.other ? String(100 - (num(v.otherSplit) || 50)) : "100", agency2: v.other, split_2: v.other ? String(num(v.otherSplit) || 50) : "",
    acc_date: dLong(v.accDate), acc_time: v.accTime,
    fin_name: v.fin !== "Cash" ? v.broker : "", conv_name: v.conv, conv_firm: v.convFirm, conv_email: v.convEmail, conv_tel: v.convTel,
    bh_bank: m.bank && m.bank !== "No bond" ? m.bank : "", bh_acc: (isAdmin || (it.AgentEmail || "").toLowerCase() === me.email) && ss[0] ? ss[0].bondAcc || "" : "",
    annexA_prop: [p.legal || it.ErfNumber, full].filter(Boolean).join(", "), disc_notes: X.dNotes || "",
    b_seller1: J ? J.name : ss[0] ? pn(ss[0]) : it.SellerName, b_seller2: !J && ss[1] ? pn(ss[1]) : "", b_prop: full,
    b_price: rands(price).replace("R ", ""), b_brok: rands(brok).replace("R ", ""), b_nett: rands(price - brok).replace("R ", "")
  };
  const marks = ["vat_" + v.vat, v.occ === "date" ? "occ_before" : "occ_reg"];
  if (v.subj === "Yes") marks.push(v.subOn === "sale" ? "strike_registration" : "strike_sale", "init_subj");
  NA.forEach(([k]) => { if (v.na && v.na[k]) marks.push("na_" + k); });
  v.buyers.slice(0, 2).forEach((b, i) => { const k = "b" + (i + 1);
    Object.assign(vals, { [k + "_first"]: b.first, [k + "_sur"]: b.sur, [k + "_dob"]: b.dob ? b.dob.split("-").reverse().join("/") : "", [k + "_id"]: b.id, [k + "_tax"]: b.tax, [k + "_email"]: b.email, [k + "_cell"]: b.cell, [k + "_addr"]: b.addr });
    if (!co && b.marital) marks.push(`${k}_m_${b.marital}`); if (b.res) marks.push(`${k}_r_${b.res}`); });
  if (J) { const w = String(J.sign || "").trim().split(/\s+/); Object.assign(vals, { v1_first: w.length > 1 ? w.slice(0, -1).join(" ") : J.sign, v1_sur: w.length > 1 ? w[w.length - 1] : "", v1_id: seesIds ? J.signId : "", v1_dob: seesIds && dobFromId(J.signId) ? dobFromId(J.signId).split("-").reverse().join("/") : "" }); }
  else ss.slice(0, 2).forEach((x, i) => { const k = "v" + (i + 1);
    Object.assign(vals, { [k + "_first"]: x.first, [k + "_sur"]: x.sur, [k + "_id"]: seesIds ? x.id : "", [k + "_dob"]: seesIds && dobFromId(x.id) ? dobFromId(x.id).split("-").reverse().join("/") : "", [k + "_email"]: x.email, [k + "_cell"]: x.cell, [k + "_addr"]: x.addr });
    if (x.marital) marks.push(`${k}_m_${x.marital}`); });
  DISC.forEach((d, i) => { const a = (X.d || {})[i]; if (a) marks.push(`d${i}_${a}`); });
  for (const k of Object.keys(vals)) if (vals[k] == null) vals[k] = "";
  const sAdd = J ? addSigCap(J.add, J.kind === "estate") : "", bAdd = co ? addSigCap(v.ent.add, false) : "";
  if (sAdd && vals.rep_seller) vals.rep_seller = vals.rep_seller.replace(", duly authorised", `, duly authorised, with ${J.add.name} (${sAdd})`);
  if (bAdd && vals.rep_buyer) vals.rep_buyer = vals.rep_buyer.replace(", duly authorised", `, duly authorised, with ${v.ent.add.name} (${bAdd})`);
  const blocks = {};
  if (J) blocks[15] = { title: J.kind === "estate" ? "DECEASED ESTATE – REPRESENTED AND AUTHORISED BY:" : (J.kind === "trust" ? "TRUST" : "COMPANY / CC") + " – REPRESENTED AND AUTHORISED BY:", rows: [[J.kind === "estate" ? "ESTATE" : "ENTITY NAME", J.name], [J.kind === "estate" ? "ESTATE NO. / MASTER" : J.kind === "trust" ? "MASTER'S REF (IT)" : "REGISTRATION NO.", J.reg], [J.kind === "estate" ? "EXECUTOR" : "SIGNATORY", J.sign], ["ID NUMBER", seesIds ? J.signId : ""], ["CAPACITY", J.cap], ["AUTHORITY", [J.auth, J.res && "dated " + dLong(J.res)].filter(Boolean).join(" ")]].concat(sAdd ? [[J.kind === "estate" ? "HEIR / FAMILY MEMBER" : "2ND SIGNATORY", J.add.name + " – " + sAdd], ["ID NUMBER", seesIds ? J.add.id : ""]] : []) };
  if (co) blocks[14] = { title: (OF.B.type === "Trust" ? "TRUST" : "COMPANY / CC") + " – REPRESENTED AND AUTHORISED BY:", rows: [["ENTITY NAME", v.ent.name], [OF.B.type === "Trust" ? "MASTER'S REF (IT)" : "REGISTRATION NO.", v.ent.reg], ["SIGNATORY", pn(sig)], ["ID NUMBER", sig.id], ["CAPACITY", v.ent.cap], ["AUTHORITY", ["Resolution", v.ent.res && "dated " + dLong(v.ent.res)].filter(Boolean).join(" ")]].concat(bAdd ? [["2ND SIGNATORY", v.ent.add.name + " – " + bAdd], ["ID NUMBER", v.ent.add.id]] : []) };
  // adaptive layout (new): page 1 and the information sheets show only the parties on this offer
  let layout = null;
  if (v.layout === "adaptive") {
    const auth = (a, d) => [String(a || "Resolution").replace(/^\w/, c => c.toLowerCase()), d && "dated " + dLong(d)].filter(Boolean).join(" ");
    layout = {
      sellers: J ? { entity: { kind: J.kind || "company", name: J.kind === "estate" ? String(J.name || "").replace(/^estate (late )?/i, "") : J.name, reg: J.reg, tax: "", rep: J.sign, repId: seesIds ? J.signId : "", cap: `${J.cap || "Director"}, duly authorised by ${auth(J.auth, J.res)}`, add: sAdd ? { name: J.add.name, id: seesIds ? J.add.id : "", cap: sAdd } : null } }
        : { people: ss.filter(x => (x.first + x.sur).trim()).map(x => ({ name: pn(x), id: seesIds ? x.id : "", tax: "" })) },
      buyers: co ? { entity: { kind: OF.B.type === "Trust" ? "trust" : "company", name: v.ent.name, reg: v.ent.reg, tax: v.ent.tax, rep: pn(sig), repId: sig.id, cap: `${v.ent.cap || "Director"}, duly authorised by ${auth("Resolution", v.ent.res)}`, add: bAdd ? { name: v.ent.add.name, id: v.ent.add.id, cap: bAdd } : null } }
        : { people: v.buyers.map(b => ({ name: pn(b), id: b.id, tax: b.tax })) } };
  }
  const base = await (await fetch("otp-2026.pdf")).arrayBuffer();
  return OTP.fill(window.PDFLib, base, vals, marks, { agent: { name: me.name, ppra: v.ppra }, title: it.Title, blocks, layout });
}

// photos (one per page) or a PDF → one PDF, attached to the offer
async function imgToJpeg(file) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => no(new Error("could not read " + file.name)); i.src = url; });
    const s = Math.min(1, 1800 / Math.max(img.naturalWidth, img.naturalHeight)), c = document.createElement("canvas");
    c.width = Math.round(img.naturalWidth * s); c.height = Math.round(img.naturalHeight * s); c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
    return { bytes: new Uint8Array(await (await new Promise(r => c.toBlob(r, "image/jpeg", 0.8))).arrayBuffer()), w: c.width, h: c.height };
  } finally { URL.revokeObjectURL(url); }
}
async function pagesToPdf(files) {
  const { PDFDocument } = window.PDFLib, doc = await PDFDocument.create();
  for (const f of files) {
    if (/pdf$/i.test(f.type) || /\.pdf$/i.test(f.name)) { const src = await PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true }); (await doc.copyPages(src, src.getPageIndices())).forEach(pg => doc.addPage(pg)); continue; }
    const j = await imgToJpeg(f), im = await doc.embedJpg(j.bytes), W = 595.32, H = 841.92, s = Math.min(W / j.w, H / j.h);
    doc.addPage([W, H]).drawImage(im, { x: (W - j.w * s) / 2, y: (H - j.h * s) / 2, width: j.w * s, height: j.h * s });
  }
  doc.setTitle("Signed offer to purchase"); doc.setProducer("C21 Rustenburg office app");
  return doc.save();
}
function signedUpload() {
  const pages = [];
  mount(`<div class="stack"><button class="btn wide" id="suback">← Back to the offer</button><div class="card step"><h2>Upload the signed offer</h2>
    <p class="lead">Add a PDF scan, or take a photo of every page in order. Photos are joined into one PDF.</p>
    <div class="newrow"><label class="btn wide" style="text-align:center">Take a photo of a page<input type="file" id="sucam" accept="image/*" capture="environment" hidden></label>
    <label class="btn wide" style="text-align:center">Choose files<input type="file" id="sufile" accept="image/*,application/pdf" multiple hidden></label></div>
    <div class="stack" id="sulist" style="margin-top:12px"></div>
    <h3 style="margin:18px 0 8px">Who has signed?</h3>
    <div class="seg"><button type="button" data-sw="buyer" aria-pressed="true"><b>The buyer</b><span>offer made, waiting for the seller</span></button><button type="button" data-sw="both" aria-pressed="false"><b>Buyer and seller</b><span>accepted: goes to the Sales Administrator</span></button></div>
    <button class="btn acc wide big" id="sugo" style="margin-top:14px" disabled>File the signed offer</button></div></div>`);
  let who = "buyer";
  const draw = () => { $("#sulist").innerHTML = pages.map((f, i) => `<div class="item ro"><div><b>${i + 1}. ${esc(f.name)}</b><small>${esc(Math.round(f.size / 1024) + " KB")}</small></div><button class="btn cp" data-sx="${i}">Remove</button></div>`).join(""); document.querySelectorAll("[data-sx]").forEach(b => b.onclick = () => { pages.splice(+b.dataset.sx, 1); draw(); }); $("#sugo").disabled = !pages.length; };
  const take = e => { for (const f of e.target.files) pages.push(f); e.target.value = ""; draw(); };
  $("#sucam").onchange = take; $("#sufile").onchange = take;
  document.querySelectorAll("[data-sw]").forEach(b => b.onclick = () => { who = b.dataset.sw; document.querySelectorAll("[data-sw]").forEach(x => x.setAttribute("aria-pressed", x === b)); });
  $("#suback").onclick = offerForm;
  $("#sugo").onclick = async () => {
    if (!navigator.onLine) return toast("No signal. Upload when you're online.", 1);
    const btn = $("#sugo"); btn.disabled = true; btn.textContent = "Joining the pages…";
    try {
      const bytes = await pagesToPdf(pages), it = OF.lst.it, nm = `OTP signed ${who === "both" ? "accepted" : "by buyer"} ${new Date().toISOString().slice(0, 10)} ${Date.now() % 100000}.pdf`;
      btn.textContent = "Uploading…";
      await DB.attach("Offers", OF.id, new File([bytes], nm, { type: "application/pdf" }));
      OF.files = [...(OF.files || []), { name: nm, who: who === "both" ? "Buyer and seller" : "Buyer", at: new Date().toISOString(), pages: pages.length }];
      const st = who === "both" ? "Accepted" : "Offer made";
      await saveOffer(st, who === "both" ? "Signed by buyer and seller; filed" : "Signed by the buyer; filed");
      try { await DB.update("Buyers", OF.buyerId, { BuyerStatus: who === "both" ? "Bought" : "Offer made" }); } catch (e) { console.warn(e); }
      if (who === "both") {
        try { await DB.update("Listings", OF.listingId, { ListingStatus: "Under offer" }); } catch (e) { console.warn("listing status", e); }
        await otpMail(nm);
      } else if ((it.AgentEmail || "").toLowerCase() !== me.email) {
        await DB.create("Outbox", { Title: `Offer received: ${it.Title}`, Kind: "Offer made", ListingId: OF.listingId, To: it.AgentEmail, Cc: me.email, ReplyTo: me.email,
          Body: mailWrap(`Hi ${esc((it.AgentName || "").split(" ")[0])},<br><br>${esc(me.name)} has a signed offer on your listing <b>${esc(it.Title)}</b> for <b>${esc(R(num(OF.v.price)))}</b>, open for acceptance until ${esc(dLong(OF.v.accDate))} ${esc(OF.v.accTime)}. Please arrange to present it to the seller.`, []) });
      }
      toast(who === "both" ? "Filed and sent to the Sales Administrator" : "Filed. Upload again once the seller has signed."); offerForm();
    } catch (e) { console.error(e); btn.disabled = false; btn.textContent = "File the signed offer"; toast("Could not file: " + e.message.slice(0, 100), 1); }
  };
}
async function otpMail(fileName) {
  const v = OF.v, it = OF.lst.it, B = OF.B, X = OF.lst.X, comm = +((X.m || {}).comm || 7.5), price = num(v.price);
  const link = PREVIEW ? "" : `${C.spHost}${new URL(C.site).pathname}/Lists/Offers/Attachments/${OF.id}/${encodeURIComponent(fileName)}`;
  const ref = B.ref ? `Buyer referral: ${B.ref.from} referred the buyer to ${B.ref.to} on ${fmtD(B.ref.at)}: ${B.ref.pct || 10}% of the total commission to ${B.ref.from}` : "";
  const listRef = (X.m || {}).ref ? `${(X.m || {}).ref} referred the seller${(X.m || {}).refPct ? `: ${(X.m || {}).refPct}% of the total commission` : ""}` : "";
  const rows = [["Property", [it.Title, it.Suburb].filter(Boolean).join(", ")], ["Buyer", bName(B)], ["Price", R(price)], ["Deposit", num(v.deposit) ? `${R(num(v.deposit))} within ${v.depDays} days` : "None"],
    ["Finance", v.fin === "Cash" ? "Cash" : `${v.fin}: bond ${R(num(v.bond) || price - num(v.deposit))}${v.broker ? " via " + v.broker : ""}`], ["Subject to sale", v.subj === "Yes" ? `Yes, ${v.sub.addr} (met on ${v.subOn})` : "No"],
    ["Occupation", v.occ === "date" ? dLong(v.occDate) : "On registration"], ["Commission", commText(v) + (v.commDisc ? " (discount given to the seller)" : "")], ["Selling agent", me.name], ["Listing agent", it.AgentName || ""],
    ["Other agency", v.other ? `${v.other} (${num(v.otherSplit) || 50}%)` : ""], ["Buyer referral", ref], ["Seller referral", listRef], ["Seller referral (buyer's own property)", B.sref ? `${B.sref.from} referred the sale of ${B.sref.prop} to ${B.sref.to} on ${fmtD(B.sref.at)}: ${B.sref.pct}%` : ""], ["Conveyancer", [v.conv, v.convFirm].filter(Boolean).join(", ")]].filter(r => r[1]);
  await DB.create("Outbox", { Title: `Accepted OTP: ${it.Title} – ${bName(B)}`, Kind: "OTP accepted", ListingId: OF.listingId, To: C.team.sales, Cc: [me.email, it.AgentEmail, C.team.listings, B.ref && B.ref.fromEmail].filter(Boolean).filter((x, i, a) => a.indexOf(x) === i).join(";"), ReplyTo: me.email,
    Body: mailWrap(`Good day,<br><br>The offer to purchase below is signed by the buyer and the seller. The signed copy is filed with the offer in the vault${link ? `: <a href="${link}">open the signed offer</a>` : ""}.`, rows) });
}

/* ---------------- Commercial property (phase 1): register view + pricing & returns ----------------
   Register: 6 App data/reg-commercial.json – the business, industrial and mixed-use properties from the valuation roll
   (no owner data in it). Owners stay behind the register's own "Show owner" button (logged). Calculations: CommercialAnalyses list. */
const CC = { k: 0, id: 1, ext: 2, erf: 3, ptn: 4, unit: 5, scheme: 6, stno: 7, street: 8, addr: 9, zoning: 10, category: 11, size: 12, value: 13, lastSale: 14, lastPrice: 15, purchDate: 17, purchPrice: 18 };
// Commercial section: admins plus the people in config commAccess (Alex, 7 Dec 2026: Martin and admins only)
const canComm = () => isAdmin || (C.commAccess || []).map(e => e.toLowerCase()).includes(String(me && me.email || "").toLowerCase());
function commNo() { toast("The Commercial section is only open to admins and selected agents."); home(); return true; }
const isComm = r => /^(Business|Industrial)/i.test(r[COLS.zoning] || "") || /Business and Commercial|Industrial Properties|Multi Use|Multi Purpose : (Business|Industrial)/i.test(r[COLS.category] || "");
const cKind = (z, c) => /industrial/i.test((z || "") + " " + (c || "")) ? "Industrial" : /multi/i.test(c || "") ? "Mixed use" : "Business";
const cSale = r => r[CC.lastSale] && r[CC.lastPrice] > 0 ? [r[CC.lastSale], r[CC.lastPrice]] : r[CC.purchDate] && r[CC.purchPrice] > 0 ? [r[CC.purchDate], r[CC.purchPrice]] : null;
const cLabel = r => r[CC.unit] ? `Unit ${r[CC.unit]}${r[CC.scheme] ? " " + r[CC.scheme] : ""}` : r[CC.stno] && r[CC.street] ? `${r[CC.stno]} ${r[CC.street]}` : `Erf ${r[CC.erf]}${r[CC.ptn] ? "/" + r[CC.ptn] : ""}`;
const COMMF = { k: "", type: "", zoning: "", smin: "", smax: "", vmin: "", vmax: "", sold: false, sort: "value", n: 50 };
async function commRows() {
  if (REG.comm) return REG.comm;
  await regIndex(); const d = await regFile(REG_DIR + "reg-commercial.json", REG.idx && REG.idx.v); REG.comm = d.rows || []; return REG.comm;
}
async function commercial() {
  if (!canComm()) return commNo();
  CTAB = "reg"; view = "commercial"; cardBack = null; $("#hSub").textContent = "Commercial property"; document.querySelector(".navbar")?.remove();
  $("#app").innerHTML = `<p class="audit">Loading commercial properties…</p>`;
  let rows = null, err = "";
  try { rows = await commRows(); } catch (e) { err = e.message === "NOACCESS" ? "Your account can't open the register files in the vault yet. Ask Alex for access. You can still use the pricing and returns calculator." : "The commercial register isn't available right now (" + esc(e.message.slice(0, 80)) + ")."; }
  const f = COMMF, subs = rows ? [...new Set(rows.map(r => r[CC.k]))].sort((a, b) => subName(a).localeCompare(subName(b))) : [], zs = rows ? [...new Set(rows.map(r => r[CC.zoning]).filter(Boolean))].sort() : [];
  const opt = (v, l, cur) => `<option value="${esc(v)}" ${v === cur ? "selected" : ""}>${esc(l)}</option>`;
  $("#app").innerHTML = `<div class="stack">${commTabs()}
    <div class="newrow"><button class="btn acc big" id="cmNew">+ Pricing &amp; returns calculation</button><button class="btn big" id="cmSaved">My saved calculations</button></div>
    ${err ? `<div class="card"><p class="lead" style="margin:0">${err}</p></div>` : `<div class="card"><h2 style="font-size:20px;margin:0 0 10px">Commercial properties in the register</h2>
      <div class="grid">
        <label class="f">Area<select id="cmK">${opt("", "All areas", f.k)}${subs.map(k => opt(k, subName(k), f.k)).join("")}</select></label>
        <label class="f">Type<select id="cmT">${["", "Business", "Industrial", "Mixed use"].map(t => opt(t, t || "All types", f.type)).join("")}</select></label>
        <label class="f">Zoning<select id="cmZ">${opt("", "Any zoning", f.zoning)}${zs.map(z => opt(z, z, f.zoning)).join("")}</select></label>
        <label class="f">Erf size from (m²)<input id="cmS1" inputmode="numeric" value="${esc(f.smin)}" autocomplete="off"></label>
        <label class="f">Erf size up to (m²)<input id="cmS2" inputmode="numeric" value="${esc(f.smax)}" autocomplete="off"></label>
        <label class="f">Municipal value from (R)<input id="cmV1" inputmode="numeric" value="${esc(f.vmin)}" autocomplete="off"></label>
        <label class="f">Municipal value up to (R)<input id="cmV2" inputmode="numeric" value="${esc(f.vmax)}" autocomplete="off"></label>
        <label class="f">Sort by<select id="cmO">${[["value", "Municipal value (highest first)"], ["size", "Erf size (largest first)"], ["sale", "Last sale (newest first)"], ["perm2", "Sale price per m² (highest first)"]].map(([v, l]) => opt(v, l, f.sort)).join("")}</select></label>
      </div>
      <label class="phonly"><input type="checkbox" id="cmSold" ${f.sold ? "checked" : ""}> Only properties sold in the last 3 years</label></div>
      <p class="audit" id="cmCount" style="margin:0"></p><div class="stack" id="cmList"></div>`}</div>`;
  $("#cmNew").onclick = () => commCalc();
  $("#cmSaved").onclick = commSaved; bindCommTabs();
  if (!rows) return;
  const three = new Date(); three.setFullYear(three.getFullYear() - 3);
  const draw = () => {
    const nn = v => num(v), per = r => { const s = cSale(r); return s && r[CC.size] && !r[CC.unit] ? s[1] / r[CC.size] : 0; };
    const list = rows.filter(r => (!f.k || r[CC.k] === f.k) && (!f.type || cKind(r[CC.zoning], r[CC.category]) === f.type) && (!f.zoning || r[CC.zoning] === f.zoning)
      && (!f.smin || (r[CC.size] || 0) >= nn(f.smin)) && (!f.smax || (r[CC.size] || 0) <= nn(f.smax)) && (!f.vmin || (r[CC.value] || 0) >= nn(f.vmin)) && (!f.vmax || (r[CC.value] || 0) <= nn(f.vmax))
      && (!f.sold || ((s) => s && new Date(s[0]) >= three)(cSale(r))));
    const key = { value: r => r[CC.value] || 0, size: r => r[CC.size] || 0, sale: r => { const s = cSale(r); return s ? +new Date(s[0]) : 0; }, perm2: per }[f.sort] || (r => r[CC.value] || 0);
    list.sort((a, b) => key(b) - key(a));
    $("#cmCount").textContent = `${list.length.toLocaleString("en-ZA")} of ${rows.length.toLocaleString("en-ZA")} business, industrial and mixed-use properties (valuation roll 30 June 2025, sales from LOOM). Tap one for its details, owner and pricing.`;
    $("#cmList").innerHTML = list.slice(0, f.n).map(r => { const s = cSale(r), pm = per(r);
      return `<div class="item" data-k="${esc(r[CC.k])}" data-id="${esc(r[CC.id])}"><div><b>${esc(cLabel(r))}</b><small>${esc(r[CC.ext])} · Erf ${esc(r[CC.erf])}${r[CC.ptn] ? "/" + esc(r[CC.ptn]) : ""} · ${esc(r[CC.zoning] || "–")} · ${r[CC.size] ? r[CC.size].toLocaleString("en-ZA") + " m²" : "size –"}</small>
        <small>Municipal ${r[CC.value] ? R(r[CC.value]) : "–"}${s ? ` · sold ${R(s[1])} (${esc(fmtD(s[0]))})${pm ? " · " + R(pm) + "/m²" : ""}` : " · no recent sale on record"}</small></div><span class="pill">${esc(cKind(r[CC.zoning], r[CC.category]))}</span></div>`; }).join("")
      + (list.length > f.n ? `<button class="btn wide" id="cmMore">Show more (${(list.length - f.n).toLocaleString("en-ZA")} left)</button>` : "");
    document.querySelectorAll("#cmList [data-id]").forEach(el => el.onclick = () => { REG.stack = []; REG.q = ""; regProp(el.dataset.k, el.dataset.id); });
    const m = $("#cmMore"); if (m) m.onclick = () => { f.n += 50; draw(); };
  };
  const on = (id, k, ev = "change") => { const el = $(id); el.addEventListener(ev, () => { f[k] = el.type === "checkbox" ? el.checked : el.value; f.n = 50; draw(); }); };
  on("#cmK", "k"); on("#cmT", "type"); on("#cmZ", "zoning"); on("#cmO", "sort"); on("#cmSold", "sold");
  for (const [id, k] of [["#cmS1", "smin"], ["#cmS2", "smax"], ["#cmV1", "vmin"], ["#cmV2", "vmax"]]) on(id, k, "input");
  draw();
}
let CA = null; // current calculation
const caBlank = () => ({ id: null, title: "", k: "", pid: "", addr: "", erf: "", zoning: "", category: "", size: "", bsize: "", municipal: "", dirty: false, comps: null,
  units: [{ name: "Unit 1", m2: "", rate: "", rent: "", esc: String(C.commEsc ?? 7), expiry: "" }],
  vac: String(C.commVac ?? 5), rates: "", levies: "", ins: "", maint: "", mgmt: "0", other: "", costEsc: "6",
  price: "", cap: String(C.commCap ?? 11), bondPct: "60", bondRate: String(C.commBondRate ?? 11.5), term: "10" });
async function commCalc(pre) {
  if (!canComm()) return commNo();
  CA = { ...caBlank(), ...(pre || {}) }; if (!CA.units || !CA.units.length) CA.units = caBlank().units;
  view = "commcalc"; cardBack = null; $("#hSub").textContent = "Pricing & returns"; document.querySelector(".navbar")?.remove();
  commDraw();
}
function commDraw() {
  const A = CA;
  const inp = (k, label, o = {}) => `<label class="f${o.full ? " full" : ""}">${esc(label)}${o.h ? ` <span class="h">${esc(o.h)}</span>` : ""}<input data-ca="${k}" value="${esc(A[k])}" ${o.type ? `type="${o.type}"` : 'inputmode="decimal"'} autocomplete="off"></label>`;
  const uin = (i, k, label, o = {}) => `<label class="f">${esc(label)}<input data-u="${i}" data-uk="${k}" value="${esc(A.units[i][k])}" ${o.type ? `type="${o.type}"` : o.text ? "" : 'inputmode="decimal"'} autocomplete="off"></label>`;
  $("#app").innerHTML = `<div class="stack">
    <div class="card"><h2 style="font-size:22px;margin:0">${esc(A.title || A.addr || "New pricing & returns calculation")}</h2>
      <p class="lead" style="margin:4px 0 10px">${[A.erf, A.zoning, A.size ? num(A.size).toLocaleString("en-ZA") + " m² erf" : "", A.municipal ? "municipal value " + R(num(A.municipal)) : ""].filter(Boolean).map(esc).join(" · ") || "Fill in the property, tenants and costs. Everything recalculates as you type."}</p>
      <div class="grid">${inp("title", "Name for this calculation", { type: "text", h: "e.g. the property or client" })}${A.pid ? "" : inp("addr", "Address", { type: "text" }) + inp("size", "Erf size (m²)")}${inp("bsize", "Building size (m²)", { h: "optional – compares on building m²" })}</div></div>
    <div class="card"><h3 style="margin:0 0 8px">Tenants / units</h3>
      ${A.units.map((u, i) => `<div class="card" style="background:#faf9f7;margin:0 0 10px"><div class="grid">${uin(i, "name", "Tenant or unit", { text: 1 })}${uin(i, "m2", "Size (m²)")}${uin(i, "rate", "Rent per m² (R, monthly)")}${uin(i, "rent", "Or monthly rent (R)")}${uin(i, "esc", "Escalation (% a year)")}${uin(i, "expiry", "Lease ends", { type: "date" })}</div>
        <p class="audit" style="margin:6px 0 0" id="uR${i}"></p>${A.units.length > 1 ? `<button class="btn" data-del="${i}" style="margin-top:6px">Remove</button>` : ""}</div>`).join("")}
      <button class="btn wide" id="caAdd">+ Add a tenant / unit</button></div>
    <div class="card"><h3 style="margin:0 0 8px">Costs (monthly) and assumptions</h3><div class="grid">
      ${inp("vac", "Vacancy allowance (%)")}${inp("rates", "Rates and taxes (R pm)")}${inp("levies", "Levies (R pm)")}${inp("ins", "Insurance (R pm)")}${inp("maint", "Maintenance (R pm)")}${inp("mgmt", "Management (% of rent)", { h: "0 if the owner manages" })}${inp("other", "Other costs (R pm)")}${inp("costEsc", "Costs increase (% a year)")}</div></div>
    <div class="card"><h3 style="margin:0 0 8px">Price, cap rate and bond</h3><div class="grid">
      ${inp("price", "Asking / offer price (R)")}${inp("cap", "Cap rate (%)", { h: "the return buyers expect" })}${inp("bondPct", "Bond (% of price)", { h: "0 = cash" })}${inp("bondRate", "Bond interest (% a year)")}${inp("term", "Bond term (years)")}</div></div>
    <div class="card" id="caOut"></div>
    <div class="card" id="caComps"><p class="audit">Looking for comparable sales…</p></div>
    <div class="newrow"><button class="btn acc big" id="caSave">Save calculation</button><button class="btn pri big" id="caPdf">Download summary (PDF)</button></div>
    <p class="audit">An estimate for discussion with clients, not a formal valuation.</p>
    <button class="btn wide" id="caBack">← Commercial</button></div>`;
  document.querySelectorAll("[data-ca]").forEach(el => el.oninput = () => { A[el.dataset.ca] = el.value; A.dirty = true; commOut(); if (["size", "bsize"].includes(el.dataset.ca)) commCompSum(); });
  document.querySelectorAll("[data-u]").forEach(el => el.oninput = () => { A.units[+el.dataset.u][el.dataset.uk] = el.value; A.dirty = true; commOut(); });
  document.querySelectorAll("[data-del]").forEach(el => el.onclick = () => { A.units.splice(+el.dataset.del, 1); A.dirty = true; commDraw(); });
  $("#caAdd").onclick = () => { A.units.push({ name: "Unit " + (A.units.length + 1), m2: "", rate: "", rent: "", esc: A.units[0] ? A.units[0].esc : "7", expiry: "" }); A.dirty = true; commDraw(); };
  $("#caSave").onclick = commSave;
  $("#caPdf").onclick = commPdf;
  $("#caBack").onclick = () => { if (A.dirty && !confirm("Leave without saving this calculation?")) return; commercial(); };
  commOut(); commComps();
}
const pc = x => (x * 100).toFixed(1).replace(".", ",") + "%";
function commOut() {
  const A = CA, K = window.Comm.calc(A), box = $("#caOut"); if (!box) return;
  A.units.forEach((u, i) => { const e = $("#uR" + i); if (e) e.textContent = window.Comm.unitRent(u) ? `${R(window.Comm.unitRent(u))} a month · ${R(window.Comm.unitRent(u) * 12)} a year` : "Enter the size and rent per m², or the monthly rent."; });
  const p = num(A.price), row = (a, b, bold) => `<tr><th>${a}</th><td style="text-align:right">${bold ? "<b>" + b + "</b>" : b}</td></tr>`;
  box.innerHTML = `<h3 style="margin:0 0 8px">Results</h3>
    <div class="grid two" style="margin-bottom:10px">
      <div class="card" style="margin:0"><small class="audit">Value at ${esc(A.cap || 0)}% cap rate</small><div style="font:800 22px 'Red Hat Display'" id="caVal">${R(K.value)}</div></div>
      <div class="card" style="margin:0"><small class="audit">Net yield on price</small><div style="font:800 22px 'Red Hat Display'" id="caNY">${p ? pc(K.netYield) : "–"}</div></div>
      <div class="card" style="margin:0"><small class="audit">Gross yield on price</small><div style="font:800 22px 'Red Hat Display'">${p ? pc(K.grossYield) : "–"}</div></div>
      <div class="card" style="margin:0"><small class="audit">Cash-on-cash (after bond)</small><div style="font:800 22px 'Red Hat Display'" id="caCoC">${p ? pc(num(A.bondPct) ? K.coc : K.netYield) : "–"}</div></div></div>
    <table class="kv">${row("Gross rent (year 1)", R(K.grossA))}${row("Vacancy allowance", "– " + R(K.vacA))}${row("Rent collected", R(K.egi), 1)}${row("Operating costs", "– " + R(K.opexA))}
      ${row("Net operating income (NOI)", `<span id="caNOI">${R(K.noi)}</span>`, 1)}${num(A.bondPct) && p ? row(`Bond repayment (${R(K.loan)} loan)`, R(K.bondM) + " pm") + row("Cash flow after bond (year 1)", R(K.cashFlow), 1) + row("Own cash in (deposit)", R(K.equity)) : ""}
      ${p && K.value ? row("Price vs value at cap rate", (p > K.value ? "asking is " + pc(p / K.value - 1) + " above" : "asking is " + pc(1 - p / K.value) + " below")) : ""}</table>
    <h3 style="margin:14px 0 6px">Five years</h3>
    <table class="kv"><tr><th>Year</th><td style="text-align:right"><b>Gross rent</b></td><td style="text-align:right"><b>NOI</b></td><td style="text-align:right"><b>Net yield</b></td></tr>
      ${K.years.map(y => `<tr><th>${y.y}</th><td style="text-align:right">${R(y.gross)}</td><td style="text-align:right">${R(y.noi)}</td><td style="text-align:right">${p ? pc(y.netYield) : "–"}</td></tr>`).join("")}</table>
    ${K.expiring.length ? `<p class="audit" style="color:#8a4b00">Leases ending within 5 years: ${K.expiring.map(e => esc(e.name) + " (" + esc(fmtD(e.expiry)) + ")").join(", ")}. The projection assumes they renew at the same escalation.</p>` : ""}`;
}
/* Comparable sales (Alex, 7 Dec 2026: "we need to be able to select comparable sales")
   CA.comps = the list on this calculation (suggested, searched or typed in); only ticked ones count. Saved with the calculation. */
const CSF = { k: "", kind: "", zoning: "", smin: "", smax: "", dfrom: "", dto: "", pmin: "", pmax: "", sort: "date", n: 30, open: false };
const compKey = c => c.src === "reg" ? c.k + ":" + c.id : "m:" + c.mid;
function caSubjKind(A) { return A.zoning || A.category ? (cKind(A.zoning, A.category) === "Industrial" ? "Industrial" : "Business") : ""; }
async function commComps() {
  const box = $("#caComps"); if (!box) return;
  const A = CA; let rows = null;
  try { rows = await commRows(); } catch (e) { rows = null; }
  if (!Array.isArray(A.comps)) {
    A.comps = rows ? window.Comm.comps(rows, { id: A.pid, k: A.k, size: num(A.size), kind: caSubjKind(A) }, { n: 8 }).list.map(c => ({ ...c, on: true })) : [];
  }
  if (!CSF.dfrom) { const d = new Date(); d.setFullYear(d.getFullYear() - 3); CSF.dfrom = d.toISOString().slice(0, 10); }
  const subs = rows ? [...new Set(rows.map(r => r[CC.k]))].sort((x, y) => subName(x).localeCompare(subName(y))) : [], zs = rows ? [...new Set(rows.map(r => r[CC.zoning]).filter(Boolean))].sort() : [];
  const opt = (v, l, cur) => `<option value="${esc(v)}" ${v === cur ? "selected" : ""}>${esc(l)}</option>`;
  const ci = (id, label, v, o = {}) => `<label class="f">${esc(label)}<input id="${id}" value="${esc(v)}" ${o.type ? `type="${o.type}"` : o.text ? "" : 'inputmode="decimal"'} autocomplete="off"></label>`;
  box.innerHTML = `<h3 style="margin:0 0 6px">Comparable sales</h3>
    <p class="audit" style="margin:0 0 8px">Tick the sales that are truly comparable. Only ticked sales count.${rows ? "" : " The register can't be opened on your account, so add sales manually."}</p>
    <div class="card" id="cpSum" style="background:#faf9f7;margin:0 0 10px"></div>
    <div class="stack" id="cpList"></div>
    <div class="newrow" style="margin-top:8px">${rows ? `<button class="btn" id="cpFind">${CSF.open ? "Hide search" : "Find more sales"}</button>` : ""}<button class="btn" id="cpMan">+ Add a sale manually</button></div>
    <div id="cpManBox"></div>
    ${rows && CSF.open ? `<div class="card" style="margin:10px 0 0"><h3 style="margin:0 0 8px">Find more sales in the register</h3><div class="grid">
      <label class="f">Area<select id="cfK">${opt("", "All areas", CSF.k)}${subs.map(k => opt(k, subName(k), CSF.k)).join("")}</select></label>
      <label class="f">Type<select id="cfT">${["", "Business", "Industrial", "Mixed use"].map(t => opt(t, t || "All types", CSF.kind)).join("")}</select></label>
      <label class="f">Zoning<select id="cfZ">${opt("", "Any zoning", CSF.zoning)}${zs.map(z => opt(z, z, CSF.zoning)).join("")}</select></label>
      ${ci("cfS1", "Erf size from (m²)", CSF.smin)}${ci("cfS2", "Erf size up to (m²)", CSF.smax)}
      ${ci("cfD1", "Sold from", CSF.dfrom, { type: "date" })}${ci("cfD2", "Sold up to", CSF.dto, { type: "date" })}
      ${ci("cfP1", "Price from (R)", CSF.pmin)}${ci("cfP2", "Price up to (R)", CSF.pmax)}
      <label class="f">Sort by<select id="cfO">${[["date", "Sale date (newest first)"], ["price", "Price (highest first)"], ["size", "Erf size (largest first)"], ["perm2", "Price per m² (highest first)"]].map(([v, l]) => opt(v, l, CSF.sort)).join("")}</select></label>
      </div><p class="audit" id="cfCount" style="margin:6px 0"></p><div class="stack" id="cfList"></div></div>` : ""}`;
  commCompList(); commCompSum();
  const fb = $("#cpFind"); if (fb) fb.onclick = () => { CSF.open = !CSF.open; commComps(); };
  $("#cpMan").onclick = () => commCompManual();
  if (rows && CSF.open) {
    const draw = () => {
      const res = window.Comm.compSearch(rows, CSF).filter(c => !(c.k === A.k && c.id === String(A.pid))), have = new Set(A.comps.map(compKey));
      $("#cfCount").textContent = `${res.length.toLocaleString("en-ZA")} sales found${res.length > CSF.n ? ", showing " + CSF.n : ""}. Tick to add to the comparables.`;
      $("#cfList").innerHTML = res.slice(0, CSF.n).map(c => `<label class="item" style="cursor:pointer"><div><b>${esc(c.addr || c.ext)}</b><small>${esc(c.ext)} · ${esc(c.zoning || "–")} · ${c.size.toLocaleString("en-ZA")} m² · sold ${esc(fmtD(c.date))}</small><small>${R(c.price)} · ${R(c.perM2)}/m² of erf</small></div>
        <input type="checkbox" data-add="${esc(compKey(c))}" ${have.has(compKey(c)) ? "checked" : ""} style="width:22px;height:22px"></label>`).join("") + (res.length > CSF.n ? `<button class="btn wide" id="cfMore">Show more</button>` : "");
      document.querySelectorAll("[data-add]").forEach(el => el.onchange = () => {
        const c = res.find(x => compKey(x) === el.dataset.add); if (!c) return;
        const i = A.comps.findIndex(x => compKey(x) === el.dataset.add);
        if (el.checked) { if (i < 0) A.comps.push({ ...c, on: true }); else A.comps[i].on = true; } else if (i >= 0) A.comps.splice(i, 1);
        A.dirty = true; commCompList(); commCompSum();
      });
      const m = $("#cfMore"); if (m) m.onclick = () => { CSF.n += 30; draw(); };
    };
    const on = (id, k, ev = "change") => { const el = $(id); el.addEventListener(ev, () => { CSF[k] = el.value; CSF.n = 30; draw(); }); };
    on("#cfK", "k"); on("#cfT", "kind"); on("#cfZ", "zoning"); on("#cfO", "sort"); on("#cfD1", "dfrom"); on("#cfD2", "dto");
    for (const [id, k] of [["#cfS1", "smin"], ["#cfS2", "smax"], ["#cfP1", "pmin"], ["#cfP2", "pmax"]]) on(id, k, "input");
    draw();
  }
}
function commCompList() {
  const A = CA, box = $("#cpList"); if (!box) return;
  const st = window.Comm.compStats(A.comps, { size: num(A.size), bsize: num(A.bsize) });
  box.innerHTML = A.comps.length ? A.comps.map((c, i) => { const pe = window.Comm.perM2(c, "erf"), pb = window.Comm.perM2(c, "bldg");
    return `<div class="item" style="align-items:flex-start${c.on === false ? ";opacity:.55" : ""}"><input type="checkbox" data-on="${i}" ${c.on !== false ? "checked" : ""} style="width:22px;height:22px;margin:2px 10px 0 0;flex:none">
      <div style="flex:1"><b>${esc(c.addr || c.ext || "Sale")}</b>${c.src === "manual" ? ` <span class="pill">added</span>` : ""}<small>${[c.ext, c.zoning, num(c.size) ? num(c.size).toLocaleString("en-ZA") + " m² erf" : "", c.date ? "sold " + fmtD(c.date) : ""].filter(Boolean).map(esc).join(" · ")}</small>
        <small>${R(num(c.price))}${pe ? " · " + R(pe) + "/m² erf" : ""}${pb ? " · " + R(pb) + "/m² building" : ""}${c.notes ? " · " + esc(c.notes) : ""}</small>
        <div style="display:flex;gap:8px;align-items:center;margin-top:4px"><label class="audit" style="margin:0">Building m² <input data-bs="${i}" value="${esc(c.bsize || "")}" inputmode="decimal" style="width:90px" autocomplete="off"></label>
        ${c.src === "reg" ? `<button class="btn" data-open="${i}" style="padding:4px 10px">Open</button>` : ""}<button class="btn" data-rm="${i}" style="padding:4px 10px">Remove</button></div></div></div>`; }).join("")
    : `<p class="audit">No comparables yet. Use "Find more sales" or "+ Add a sale manually".</p>`;
  box.querySelectorAll("[data-on]").forEach(el => el.onchange = () => { A.comps[+el.dataset.on].on = el.checked; A.dirty = true; commCompList(); commCompSum(); });
  box.querySelectorAll("[data-bs]").forEach(el => el.oninput = () => { A.comps[+el.dataset.bs].bsize = el.value; A.dirty = true; commCompSum(); });
  box.querySelectorAll("[data-rm]").forEach(el => el.onclick = () => { A.comps.splice(+el.dataset.rm, 1); A.dirty = true; commCompList(); commCompSum(); const fl = $("#cfList"); if (fl) commComps(); });
  box.querySelectorAll("[data-open]").forEach(el => el.onclick = () => { if (A.dirty && !confirm("Leave without saving this calculation?")) return; const c = A.comps[+el.dataset.open]; REG.stack = []; regProp(c.k, c.id); });
}
function commCompSum() {
  const A = CA, box = $("#cpSum"); if (!box || !A) return;
  const st = window.Comm.compStats(A.comps || [], { size: num(A.size), bsize: num(A.bsize) }), bl = st.basis === "bldg" ? "m² of building" : "m² of erf";
  box.innerHTML = st.used ? `<b id="cpN">${st.n} selected</b> · median <b id="cpMed">${R(st.median)}</b> · average ${R(st.avg)} · range ${R(st.min)} – ${R(st.max)} per ${bl}
    ${st.subjSize ? `<br>At ${st.subjSize.toLocaleString("en-ZA")} ${bl}: about <b id="cpImp">${R(st.implied)}</b> <span class="audit">(range ${R(st.lowVal)} – ${R(st.highVal)})</span>` : `<br><span class="audit">Enter the ${st.basis === "bldg" ? "building" : "erf"} size to see the indicated value.</span>`}
    ${st.basis === "erf" ? `<br><span class="audit">Compared on erf size (land and buildings together), so a guide only.${num(A.bsize) ? " Add building sizes to the comparables to compare on building m²." : ""}</span>` : `<br><span class="audit">Compared on building size: only the ${st.used} ticked sales with a building size count.</span>`}`
    : `<span class="audit" id="cpN">0 selected. Tick at least one sale.</span>`;
}
function commCompManual() {
  const box = $("#cpManBox"); if (!box) return;
  const ci = (id, label, o = {}) => `<label class="f">${esc(label)}<input id="${id}" ${o.type ? `type="${o.type}"` : o.text ? "" : 'inputmode="decimal"'} autocomplete="off"></label>`;
  box.innerHTML = `<div class="card" style="margin:10px 0 0"><h3 style="margin:0 0 8px">Add a sale manually</h3><p class="audit" style="margin:0 0 8px">For a sale that isn't in the register (LOOM, Lightstone, your own deal…).</p><div class="grid">
    ${ci("cmA", "Address", { text: 1 })}${ci("cmD", "Sale date", { type: "date" })}${ci("cmP", "Price (R)")}${ci("cmE", "Erf size (m²)")}${ci("cmB", "Building size (m²) – optional")}${ci("cmN", "Notes / source – optional", { text: 1 })}</div>
    <div class="newrow" style="margin-top:8px"><button class="btn acc" id="cmAdd">Add sale</button><button class="btn" id="cmCan">Cancel</button></div></div>`;
  $("#cmCan").onclick = () => { box.innerHTML = ""; };
  $("#cmAdd").onclick = () => {
    const v = id => $(id).value.trim(), price = num(v("#cmP")), size = num(v("#cmE")), bsize = num(v("#cmB"));
    if (!v("#cmA") || !price || !(size || bsize)) return toast("Fill in the address, price and erf or building size", 1);
    CA.comps.push({ src: "manual", mid: Date.now().toString(36), addr: v("#cmA"), ext: "", zoning: "", size: size || "", bsize: bsize || "", date: v("#cmD"), price, notes: v("#cmN"), on: true });
    CA.dirty = true; box.innerHTML = ""; commCompList(); commCompSum();
  };
}
const caData = A => { const d = { ...A }; delete d.dirty; delete d._cp; delete d.id; d.comps = (A.comps || []).map(c => { const x = { ...c }; delete x.same; delete x.perM2; return x; }); return d; };
async function commSave() {
  const A = CA, K = window.Comm.calc(A);
  if (!(A.title || A.addr)) { toast("Give the calculation a name first", 1); const t = document.querySelector('[data-ca="title"]'); if (t) t.focus(); return; }
  const f = { Title: (A.title || A.addr).slice(0, 255), AgentName: me.name, AgentEmail: me.email, PropertyRef: A.pid ? A.k + ":" + A.pid : "", AskingPrice: num(A.price) || null, Value: Math.round(K.value) || null, NetYield: num(A.price) ? Math.round(K.netYield * 10000) / 100 : null, AnalysisData: JSON.stringify(caData(A)) };
  try { if (A.id) await DB.update("CommercialAnalyses", A.id, f); else A.id = (await DB.create("CommercialAnalyses", f)).ID; A.dirty = false; toast("Saved"); }
  catch (e) { toast("Could not save: " + e.message.slice(0, 80), 1); }
}
async function commPdf() {
  const A = CA, K = window.Comm.calc(A);
  if (!window.PDFLib) return toast("The PDF tools did not load. Open the app once with signal", 1);
  if (!K.grossA) return toast("Enter at least one tenant's rent first", 1);
  try {
    const CP = { list: A.comps || [], stats: window.Comm.compStats(A.comps || [], { size: num(A.size), bsize: num(A.bsize) }) };
    const bytes = await window.Comm.pdf(window.PDFLib, A, K, CP, { title: A.title || A.addr, addr: A.addr, erf: A.erf, zoning: A.zoning, size: num(A.size), municipal: num(A.municipal), agent: me.name, agentEmail: me.email, date: fmtD(new Date()) });
    if (PREVIEW || window.__lastPdf !== undefined) window.__lastPdf = bytes;
    openPdf(bytes, `Investment summary - ${(A.title || A.addr || "property").replace(/[^\w ,.-]/g, "")}.pdf`);
  } catch (e) { console.error(e); toast("Could not make the PDF: " + e.message.slice(0, 80), 1); }
}
async function commSaved() {
  if (!canComm()) return commNo();
  view = "commsaved"; $("#hSub").textContent = "Saved calculations";
  $("#app").innerHTML = `<p class="audit">Loading…</p>`;
  let rows = []; try { rows = PREVIEW ? DB.mem.CommercialAnalyses : await DB.query("CommercialAnalyses", `$select=ID,Title,AgentName,AskingPrice,Value,NetYield,Modified,AnalysisData${isAdmin ? "" : `&$filter=AgentEmail eq '${me.email}'`}&$orderby=Modified desc&$top=200`); }
  catch (e) { rows = null; }
  $("#app").innerHTML = `<div class="stack"><h2 style="margin:0">Saved calculations</h2>
    ${rows === null ? `<div class="card"><p class="lead" style="margin:0">Couldn't load them. The list is created the next time Alex opens the app.</p></div>` : rows.length ? `<div class="stack">${rows.map(r => `<div class="item" data-ca="${r.ID}"><div><b>${esc(r.Title)}</b><small>${r.AskingPrice ? "Price " + R(r.AskingPrice) + " · " : ""}${r.Value ? "value " + R(r.Value) + " · " : ""}${r.NetYield != null ? "net yield " + String(r.NetYield).replace(".", ",") + "%" : ""}</small><small>${isAdmin ? esc(r.AgentName || "") + " · " : ""}${r.Modified ? esc(fmtD(r.Modified)) : ""}</small></div></div>`).join("")}</div>` : `<p class="lead">Nothing saved yet.</p>`}
    <button class="btn wide" id="csBack">← Commercial</button></div>`;
  $("#csBack").onclick = commercial;
  document.querySelectorAll("[data-ca]").forEach(el => el.onclick = () => { const r = rows.find(x => x.ID === +el.dataset.ca); let d = {}; try { d = JSON.parse(r.AnalysisData || "{}"); } catch (e) {} commCalc({ ...d, id: r.ID }); });
}
// from a register property: start a calculation with its facts
function commFromProp(k, r) {
  if (!canComm()) return commNo();
  commCalc({ k, pid: String(r[COLS.id]), title: rLabel(r) + ", " + r[COLS.ext], addr: r[COLS.addr] || rLabel(r), erf: erfLabel(r), zoning: r[COLS.zoning] || "", category: r[COLS.category] || "", size: String(r[COLS.size] || ""), municipal: String(r[COLS.value] || "") });
}

/* ---------------- Commercial phase 2: sales and rentals (Martin; admins) ----------------
   Listings: the normal capture flow. A listing is commercial when its PropertyType is Commercial or Industrial;
   the commercial facts live in IntakeData.c. Investors and tenant enquiries: the Buyers list (BuyerData.commercial).
   Sale offers and deals: the Offers list (OfferData.commercial). Offers to lease and leases: the CommercialLeases list (schema v11).
   Documents (commercial OTP, offer to lease, lease) wait for the office's templates. */
const CTYPES = ["Office", "Retail", "Industrial", "Warehouse", "Mixed use", "Vacant land", "Other"];
const isCommType = t => /^(Commercial|Industrial)$/i.test(t || "");
const isCommL = r => !!r && isCommType(r.PropertyType || (r.L && r.L.PropertyType));
const isCommS = () => !!S && isCommType(S.L.PropertyType);
const commPill = r => isCommL(r) ? `<span class="pill comm">Commercial</span>` : "";
const cDefaults = () => ({ ctype: "Office", zoning: "", erf: "", gla: "", units: "", tenanted: "No", grossRent: "", noi: "", cap: "", leases: "", parking: "", kva: "", phase3: "No", yard: "", height: "", loading: "",
  space: "", m2: "", rate: "", rent: "", esc: String(C.commEsc ?? 7), opex: "", deposit: "2", from: "", term: "36" });
const CX = () => S.X.c || (S.X.c = cDefaults());
const CMBUDGET = Array.from({ length: 400 }, (_, i) => R((i + 1) * 250000));
const cmStep = v => { const n = num(v); return n ? R(Math.min(100e6, Math.ceil(n / 250000) * 250000)) : ""; };
const lData = r => { try { return JSON.parse(r.IntakeData || "{}"); } catch (e) { return {}; } };
const cOf = r => ({ ...cDefaults(), ...(lData(r).c || {}) });
// monthly rent of a space: the rent typed in, otherwise m² × rate per m²
const cRent = (c, X) => num(c.rent) || Math.round(num(c.m2) * num(c.rate)) || num(((X || {}).r || {}).rent);
const cYield = (c, price) => num(c.cap) || (num(c.noi) && price ? Math.round(num(c.noi) / price * 1000) / 10 : 0);
const leaseData = r => { try { return JSON.parse(r.LeaseData || "{}"); } catch (e) { return {}; } };
const DSTAGES = ["Accepted", "Bond approved", "Guarantees", "Lodged", "Registered"];
const LSTAT = ["Offer to lease", "Signed", "Existing", "Ended", "Cancelled"];
const DOCS_SOON = `<button class="btn wide" disabled>Documents coming – waiting for the office's commercial templates</button>`;
const isoD = d => new Date(d).toISOString().slice(0, 10);
const addMonths = (s, m) => { if (!s) return ""; const d = new Date(s + "T12:00:00"); d.setMonth(d.getMonth() + (+m || 0)); d.setDate(d.getDate() - 1); return isoD(d); };
const monthsTo = s => s ? (new Date(s + "T12:00:00") - Date.now()) / (30.44 * 864e5) : 1e9;

// the commercial block on the Property step of a commercial listing
function commBlock() {
  const c = CX(), rent = RENT();
  return `<h3 style="margin:22px 0 6px">Commercial details <span class="pill comm">Commercial</span></h3><p class="lead" style="margin:0 0 8px">${rent ? "The space to let." : "For buyers and investors: income and building facts."}</p>
  <div class="grid">
    ${F(c, "ctype", "Commercial type", { opts: CTYPES })}${F(c, "zoning", "Zoning", { ph: "e.g. Business 1" })}
    ${F(c, "erf", "Erf size (m²)", { num: 1 })}${F(c, "gla", "Building / GLA (m²)", { num: 1 })}
    ${rent ? F(c, "space", "Unit / space name", { ph: "e.g. Shop 4, Warehouse B" }) + F(c, "m2", "Size of the space (m²)", { num: 1, req: 1 })
      + F(c, "rate", "Rent per m² (R, excl. VAT)", { num: 1 }) + F(c, "rent", "Or monthly rent (R, excl. VAT)", { num: 1, h: "if not per m²" })
      + F(c, "esc", "Escalation (% a year)", { num: 1 }) + F(c, "opex", "Operating costs / rates recoveries (R a month)", { num: 1 })
      + F(c, "deposit", "Deposit (months)", { num: 1 }) + F(c, "from", "Available from", { type: "date" }) + F(c, "term", "Minimum lease term (months)", { num: 1 })
      : F(c, "units", "Number of units / tenants", { num: 1 }) + F(c, "tenanted", "Tenanted?", { opts: ["No", "Yes", "Partly"] })
      + F(c, "grossRent", "Current gross rental (R a month)", { num: 1 }) + F(c, "noi", "Net operating income (R a year)", { num: 1 })
      + F(c, "cap", "Cap rate / yield (%)", { num: 1, h: "leave empty to work it out from NOI and price" }) + F(c, "leases", "Lease expiries", { area: 1, full: 1, h: "tenant, m², rent, lease end" })}
    ${F(c, "parking", "Parking bays", { num: 1 })}${F(c, "kva", "Power supply (kVA)", { num: 1 })}${F(c, "phase3", "3-phase power?", { opts: ["No", "Yes"] })}
    ${["Industrial", "Warehouse"].includes(c.ctype) ? F(c, "yard", "Yard (m²)", { num: 1 }) + F(c, "height", "Eave height (m)", { num: 1 }) + F(c, "loading", "Loading", { ph: "e.g. 2 roller doors, dock level" }) : ""}
  </div>`;
}
const commPackRows = () => { const c = CX(), rent = RENT();
  return ["Commercial", [["Type", c.ctype], ["Zoning", c.zoning], ["Erf / GLA", [c.erf && c.erf + " m² erf", c.gla && c.gla + " m² building"].filter(Boolean).join(" · ")],
    ...(rent ? [["Space", [c.space, c.m2 && c.m2 + " m²"].filter(Boolean).join(", ")], ["Rent", [num(c.rate) ? R(num(c.rate)) + "/m²" : "", cRent(c, S.X) ? R(cRent(c, S.X)) + " a month" : ""].filter(Boolean).join(" = ") + " excl. VAT"], ["Escalation", c.esc && c.esc + "%"], ["Operating costs", num(c.opex) ? R(num(c.opex)) + " a month" : ""], ["Deposit", c.deposit && c.deposit + " months"], ["Available", c.from ? fmtD(c.from) : ""], ["Min. lease", c.term && c.term + " months"]]
      : [["Units", c.units], ["Tenanted", c.tenanted], ["Gross rental", num(c.grossRent) ? R(num(c.grossRent)) + " a month" : ""], ["NOI", num(c.noi) ? R(num(c.noi)) + " a year" : ""], ["Yield", cYield(c, money().p) ? cYield(c, money().p) + "%" : ""], ["Lease expiries", c.leases]]),
    ["Parking", c.parking], ["Power", [c.kva && c.kva + " kVA", c.phase3 === "Yes" ? "3-phase" : ""].filter(Boolean).join(", ")], ["Yard / height / loading", [c.yard && c.yard + " m² yard", c.height && c.height + " m", c.loading].filter(Boolean).join(" · ")]].filter(r => r[1])]; };
function startCommListing(type) {
  if (!canComm()) return commNo();
  S = blank(); S.L.ListingType = type; S.L.PropertyType = "Commercial"; S.X.p.zone = "Commercial"; S.X.c = cDefaults(); intake();
}

// ---- the Commercial page tabs ----
let CTAB = "reg";
const commTabs = () => `<div class="seg" id="cmTabs" style="margin-bottom:4px">${[["reg", "Register & pricing", "properties, pricing and returns"], ["sales", "Sales", "listings, investors, offers, deals"], ["rent", "Rentals", "space to let, tenants, leases"]].map(([k, b, t]) => `<button type="button" data-ct="${k}" aria-pressed="${CTAB === k}"><b>${b}</b><span>${t}</span></button>`).join("")}</div><div id="cmRemind"></div>`;
function bindCommTabs() {
  document.querySelectorAll("[data-ct]").forEach(b => b.onclick = () => { CTAB = b.dataset.ct; CTAB === "reg" ? commercial() : CTAB === "sales" ? commSales() : commRent(); });
  leaseRemind().then(n => { const el = $("#cmRemind"); if (el && n) { el.innerHTML = `<div class="note" style="margin:8px 0"><b>${n} lease${n > 1 ? "s" : ""} ending within 6 months.</b> <button type="button" class="btn cp" id="cmRemGo">Open lease expiries</button></div>`; $("#cmRemGo").onclick = () => { CTAB = "rent"; leaseExpiries(); }; } }).catch(() => {});
}
async function myCommListings(type) {
  const T = type, sel = `$select=ID,Title,Suburb,Town,ListingStatus,PropertyType,AskingPrice,AgentName,AgentEmail,IntakeData,MoonRef,Modified${hasLT ? ",ListingType" : ""}`;
  const flt = `(PropertyType eq 'Commercial' or PropertyType eq 'Industrial')${isAdmin ? "" : ` and AgentEmail eq '${me.email}'`}`;
  let rows = [];
  try { rows = await bq("Listings", `${sel}&$filter=${flt}&$orderby=Modified desc&$top=500`, x => isCommL(x)); } catch (e) { console.error(e); }
  rows = rows.filter(r => isCommL(r) && typeOf(r) === T && (isAdmin || (r.AgentEmail || "").toLowerCase() === me.email));
  const loc = (await Local.all().catch(() => [])).filter(r => r.kind !== "tenant" && typeOf(r.L) === T && isCommL(r.L) && !r.submit && !(r.id && rows.some(x => x.ID === r.id && x.ListingStatus !== "Draft")));
  return { rows, loc };
}
const cListRow = r => { const c = cOf(r), X = lData(r), rent = typeOf(r) === "Rental";
  return `<div class="item" data-cl="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc([r.Suburb, c.ctype, rent ? [c.space, c.m2 && c.m2 + " m²"].filter(Boolean).join(" ") : c.gla && c.gla + " m² GLA", isAdmin ? r.AgentName : ""].filter(Boolean).join(" · "))}</small>
    <small>${rent ? (cRent(c, X) ? R(cRent(c, X)) + " a month" : "rent –") : (r.AskingPrice ? R(r.AskingPrice) : "price –") + (cYield(c, num(r.AskingPrice)) ? " · yield " + cYield(c, num(r.AskingPrice)) + "%" : "")}</small></div>
    <span class="pills"><span class="pill ${r.ListingStatus === "Active" ? "ok" : "wait"}">${esc(STATUS_LABEL[r.ListingStatus] || r.ListingStatus || "Draft")}</span></span></div>`; };
function bindCListRows(rows) {
  document.querySelectorAll("[data-cl]").forEach(el => el.onclick = () => { const r = rows.find(x => x.ID === +el.dataset.cl); if (!r) return; if (r.ListingStatus === "Draft") openDraft(r.ID); else { cardBack = CTAB === "rent" ? commRent : commSales; listingCard(r.ID); } });
  document.querySelectorAll("[data-cll]").forEach(el => el.onclick = () => openLocal(el.dataset.cll));
}
const locRow = r => `<div class="item" data-cll="${r.lid}"><div><b>${esc(r.fields?.Title || "New listing")}</b><small>${esc(r.L?.Suburb || "")}</small></div><span class="pill ${r.pending ? "wait" : ""}">${r.pending ? "On phone · waiting" : "Draft on this phone"}</span></div>`;

// ---- SALES tab ----
async function commSales() {
  if (!canComm()) return commNo();
  CTAB = "sales"; view = "commsales"; cardBack = null; $("#hSub").textContent = "Commercial · Sales"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${commTabs()}
    <div class="newrow"><button class="btn acc big" id="csNewL">+ New commercial sale listing</button><button class="btn acc big" id="csNewB">+ New investor / buyer</button></div>
    <div class="card"><h2 style="font-size:20px">My commercial listings</h2><p class="lead" style="margin:4px 0 12px">For sale. Captured like any listing; the Sales Administrator sees them marked Commercial.</p><div class="stack" id="csL"><p class="audit">Loading…</p></div></div>
    <div class="card"><h2 style="font-size:20px">Investors and buyers</h2><p class="lead" style="margin:4px 0 12px">Tap one for matching listings and to make an offer.</p><div class="stack" id="csB"><p class="audit">Loading…</p></div></div>
    <div class="card"><h2 style="font-size:20px">Offers and deals</h2><p class="lead" style="margin:4px 0 12px">Accepted offers move through the deal stages to registration.</p><div class="stack" id="csO"><p class="audit">Loading…</p></div></div></div>`);
  bindCommTabs();
  $("#csNewL").onclick = () => startCommListing("Sale");
  $("#csNewB").onclick = () => { CB = { id: null, B: newCommBuyer("investor") }; commBuyerForm(); };
  if (!navigator.onLine) { ["#csL", "#csB", "#csO"].forEach(s => $(s).innerHTML = `<p class="audit">Needs signal.</p>`); return; }
  const { rows, loc } = await myCommListings("Sale");
  $("#csL").innerHTML = [...loc.map(locRow), ...rows.map(cListRow)].join("") || `<p class="audit">No commercial sale listings yet.</p>`; bindCListRows(rows);
  const bs = await commBuyers("investor");
  $("#csB").innerHTML = bs.map(cBuyerRow).join("") || `<p class="audit">No investors or buyers yet.</p>`; document.querySelectorAll("[data-cb]").forEach(el => el.onclick = () => commBuyerCard(+el.dataset.cb));
  const os = await commOffers();
  $("#csO").innerHTML = os.map(o => { const d = oData(o), dl = d.deal || {}; return `<div class="item" data-co="${o.ID}"><div><b>${esc(o.Title)}</b><small>${esc(R(o.OfferPrice))} · ${esc(fmtD(o.Modified))}${isAdmin ? " · " + esc(o.AgentName || "") : ""}</small></div><span class="pill ${o.OfferStatus === "Accepted" ? "ok" : /Declined|Lapsed/.test(o.OfferStatus) ? "bad" : "wait"}">${esc(o.OfferStatus === "Accepted" ? "Deal: " + (dl.stage || "Accepted") : o.OfferStatus)}</span></div>`; }).join("") || `<p class="audit">No commercial offers yet.</p>`;
  document.querySelectorAll("[data-co]").forEach(el => el.onclick = () => commOfferCard(+el.dataset.co));
}

// ---- investors / buyers and tenant enquiries (Buyers list, BuyerData.commercial) ----
let CB = null;
function newCommBuyer(kind) { return { ...newBuyer(), type: "Company", commercial: true, kind, ent: { name: "", reg: "", sign: "" },
  cw: kind === "tenant" ? { use: "", types: [], subs: "", m2min: "", m2max: "", budget: "", req: "" } : { min: "Any", max: "", types: [], subs: "", minYield: "", fin: "Cash" }, source: "Walk-in or phone" }; }
async function commBuyers(kind) {
  const sel = "$select=ID,Title,BuyerCell,BuyerEmail,LeadSource,BuyerStatus,MaxPrice,BuyerData,AgentName,AgentEmail,Modified";
  let rows = [];
  try { rows = await bq("Buyers", `${sel}${isAdmin ? "" : `&$filter=AgentEmail eq '${me.email}'`}&$orderby=Modified desc&$top=500`, () => true); } catch (e) { console.error(e); }
  return rows.filter(r => { const B = bData(r); return B.commercial && (B.kind || "investor") === kind && (isAdmin || (r.AgentEmail || "").toLowerCase() === me.email); });
}
const cBuyerRow = r => { const B = bData(r), w = B.cw || {};
  return `<div class="item" data-cb="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(B.kind === "tenant" ? [w.use, (w.m2min || w.m2max) && `${w.m2min || 0}–${w.m2max || "?"} m²`, num(w.budget) && "up to " + R(num(w.budget)) + "/month", w.subs].filter(Boolean).join(" · ") : [w.types.join(", "), w.max && "up to " + R(num(w.max)), num(w.minYield) && "yield " + w.minYield + "%+", w.subs].filter(Boolean).join(" · "))}</small></div>
    <span class="pill ${r.BuyerStatus === "Active" ? "ok" : "wait"}">${esc(r.BuyerStatus || "Active")}</span></div>`; };
function commBuyerForm() {
  const B = CB.B, w = B.cw, P = B.people, ten = B.kind === "tenant", co = B.type !== "Individual";
  if (!ten) { w.min = cmStep(w.min) || "Any"; w.max = cmStep(w.max); }
  view = "commbuyer"; $("#hSub").textContent = ten ? "Tenant enquiry" : "Investor / buyer";
  mount(() => `<div class="stack"><button class="btn wide" id="cbfBack">← ${ten ? "Rentals" : "Sales"}</button>
  <div class="card step"><h2>${ten ? "Who needs space?" : "Who is buying?"}</h2>
    <div class="seg">${[["Company", "Company or CC"], ["Trust", "Trust"], ["Individual", "Person"]].map(([k, b]) => `<button type="button" data-cbt="${k}" aria-pressed="${B.type === k}"><b>${b}</b></button>`).join("")}</div>
    <div class="grid" style="margin-top:14px">
      ${co ? F(B.ent, "name", ten ? "Business name" : B.type === "Trust" ? "Trust name" : "Registered name", { req: 1, full: 1 }) + F(B.ent, "reg", ten ? "CIPC registration no." : "Registration no.", { h: "if known" }) + F(B.ent, "sign", "Contact person", { req: 1 }) : F(P[0], "first", "First names", { req: 1 }) + F(P[0], "sur", "Surname", { req: 1 })}
      ${F(P[0], "cell", "Cell number", { req: 1, type: "tel" })}${F(P[0], "email", "Email", { type: "email" })}</div></div>
  <div class="card step"><h2>${ten ? "What space do they need?" : "What are they looking for?"}</h2><div class="grid">
    ${ten ? F(w, "use", "Type of use", { ph: "e.g. retail pharmacy, panel beater, offices", req: 1, full: 1 }) + F(w, "m2min", "Size from (m²)", { num: 1 }) + F(w, "m2max", "Size up to (m²)", { num: 1, req: 1 })
      + F(w, "budget", "Budget per month (R, excl. VAT)", { num: 1, req: 1 }) + F(w, "req", "Needed by", { type: "date" })
      : F(w, "min", "Budget from", { opts: ["Any", ...CMBUDGET] }) + F(w, "max", "Budget up to", { opts: ["", ...CMBUDGET], req: 1 }) + F(w, "minYield", "Minimum yield (%)", { num: 1, h: "leave empty if any" }) + F(w, "fin", "Finance", { opts: ["Cash", "Bond", "Cash and bond"] })}
    ${F(w, "subs", "Areas / suburbs", { h: "separate with commas", full: 1, ph: "e.g. Rustenburg CBD, Waterfall, Bodorp" })}</div>
    <div class="chips" style="margin-top:12px">${CTYPES.map(t => `<label class="chip"><input type="checkbox" data-cbty="${esc(t)}" ${w.types.includes(t) ? "checked" : ""}>${esc(t)}</label>`).join("")}</div></div>
  <div class="card step"><div class="grid">${F(B, "source", "Lead source", { opts: BSRC })}${F(B, "notes", "Notes", { area: 1, full: 1 })}</div>
    <div class="chips" style="margin-top:12px"><label class="chip"><input type="checkbox" id="cbcons" ${B.consent.ok ? "checked" : ""}>They agreed that we keep their details and contact them about properties (POPIA)</label></div>
    <button class="btn acc wide big" id="cbsave" style="margin-top:14px">Save</button></div></div>`);
  bind();
  $("#cbfBack").onclick = () => CB.id ? commBuyerCard(CB.id) : ten ? commRent() : commSales();
  document.querySelectorAll("[data-cbt]").forEach(b => b.onclick = () => { B.type = b.dataset.cbt; commBuyerForm(); });
  document.querySelectorAll("[data-cbty]").forEach(c => c.onchange = () => { const t = c.dataset.cbty; w.types = c.checked ? [...new Set([...w.types, t])] : w.types.filter(x => x !== t); });
  $("#cbcons").onchange = e => { B.consent = e.target.checked ? { ok: true, at: new Date().toISOString(), by: me.name } : { ok: false, at: null }; };
  $("#cbsave").onclick = async () => {
    const nm = markMissing($("#app")); if (nm) return toast(`${nm} field${nm > 1 ? "s are" : " is"} still empty (marked in red)`, 1);
    if (!B.consent.ok) return toast("Tick the POPIA consent first.", 1);
    if (!navigator.onLine) return toast("No signal. This saves when you're online.", 1);
    $("#cbsave").disabled = true;
    const f = { Title: bName(B), BuyerCell: P[0].cell || "", BuyerEmail: P[0].email || "", LeadSource: ten ? "Commercial tenant" : "Commercial investor", MaxPrice: ten ? null : (num(w.max) || null), BuyerData: JSON.stringify(B) };
    try {
      if (CB.id) await DB.update("Buyers", CB.id, f);
      else { B.log = [{ at: new Date().toISOString(), by: me.name, what: "Captured" }]; f.BuyerData = JSON.stringify(B); const it = await DB.create("Buyers", { ...f, BuyerStatus: "Active", AgentName: me.name, AgentEmail: me.email }); CB.id = it.ID || it.Id; }
      toast("Saved"); commBuyerCard(CB.id);
    } catch (e) { console.error(e); $("#cbsave").disabled = false; toast("Could not save: " + e.message.slice(0, 100), 1); }
  };
}
async function activeComm(type) {
  const rows = await bq("Listings", `$select=ID,Title,Suburb,Town,PropertyType,AskingPrice,AgentName,AgentEmail,ListingStatus,IntakeData${hasLT ? ",ListingType" : ""}&$filter=ListingStatus eq 'Active' and (PropertyType eq 'Commercial' or PropertyType eq 'Industrial')&$top=1000`, x => x.ListingStatus === "Active");
  return rows.filter(r => r.ListingStatus === "Active" && isCommL(r) && typeOf(r) === type);
}
const inAreas = (subs, r) => { const s = String(subs || "").toLowerCase().split(",").map(x => x.trim()).filter(Boolean); return !s.length || s.some(x => ((r.Suburb || "") + " " + (r.Town || "")).toLowerCase().includes(x)); };
// investors: price within the budget (±10%), type, area, and yield at least the minimum (listings without a known yield still show, marked)
async function matchInvestor(B) {
  const w = B.cw, lo = num(w.min) * 0.9, hi = num(w.max) * 1.1 || 1e13;
  return (await activeComm("Sale")).map(r => { const c = cOf(r), p = num(r.AskingPrice); return { r, c, p, y: cYield(c, p) }; })
    .filter(x => x.p && x.p >= lo && x.p <= hi && (!w.types.length || w.types.includes(x.c.ctype)) && inAreas(w.subs, x.r) && (!num(w.minYield) || !x.y || x.y >= num(w.minYield)))
    .sort((a, b) => (b.y || 0) - (a.y || 0));
}
// tenants: space within the size range, rent within the budget, type, area
async function matchTenant(B) {
  const w = B.cw;
  return (await activeComm("Rental")).map(r => { const c = cOf(r), X = lData(r); return { r, c, m2: num(c.m2), rent: cRent(c, X) }; })
    .filter(x => (!num(w.m2min) || x.m2 >= num(w.m2min)) && (!num(w.m2max) || !x.m2 || x.m2 <= num(w.m2max)) && (!num(w.budget) || !x.rent || x.rent <= num(w.budget)) && (!w.types.length || w.types.includes(x.c.ctype)) && inAreas(w.subs, x.r))
    .sort((a, b) => a.rent - b.rent);
}
async function commBuyerCard(id) {
  view = "commbuyercard"; mount(`<div class="stack"><p class="audit">Loading…</p></div>`);
  let it; try { it = PREVIEW ? DB.mem.Buyers.find(x => x.ID === id) : await sp(L("Buyers") + `/items(${id})?$select=ID,Title,BuyerCell,BuyerEmail,LeadSource,BuyerStatus,MaxPrice,BuyerData,AgentName,AgentEmail`); }
  catch (e) { toast("Could not open it", 1); return commSales(); }
  const B = { ...newCommBuyer("investor"), ...bData(it) }, w = B.cw, ten = B.kind === "tenant";
  CB = { id, B, it }; $("#hSub").textContent = ten ? "Tenant enquiry" : "Investor / buyer";
  const kv = rows => `<table class="kv">${rows.filter(r => r[1]).map(([a, b]) => `<tr><th>${esc(a)}</th><td>${esc(b)}</td></tr>`).join("")}</table>`;
  const p0 = B.people[0] || {};
  mount(`<div class="stack"><button class="btn wide" id="cbBack">← ${ten ? "Rentals" : "Sales"}</button>
    <div class="card"><h2 style="font-size:22px">${esc(it.Title)}</h2><p class="lead" style="margin:4px 0 10px"><span class="pill ${it.BuyerStatus === "Active" ? "ok" : "wait"}">${esc(it.BuyerStatus || "Active")}</span> ${esc(ten ? "Tenant enquiry" : "Investor / buyer")} · agent ${esc(it.AgentName || "")}</p>
      ${kv([["Contact", B.type === "Individual" ? "" : B.ent.sign], ["CIPC / reg. no.", B.ent.reg], ["Cell", p0.cell], ["Email", p0.email], ["Areas", w.subs], ["Types", w.types.join(", ")],
        ...(ten ? [["Use", w.use], ["Size", (w.m2min || w.m2max) ? `${w.m2min || 0} to ${w.m2max || "?"} m²` : ""], ["Budget", num(w.budget) ? R(num(w.budget)) + " a month excl. VAT" : ""], ["Needed by", w.req ? fmtD(w.req) : ""]]
          : [["Budget", [num(w.min) && R(num(w.min)), w.max && R(num(w.max))].filter(Boolean).join(" to ")], ["Minimum yield", num(w.minYield) ? w.minYield + "%" : ""], ["Finance", w.fin]]), ["Notes", B.notes]])}
      <div class="stack" style="margin-top:12px">${ten ? `<button class="btn acc wide big" id="cbAct">Offer to lease</button>` : `<button class="btn acc wide big" id="cbAct">Make an offer</button>`}
        <div class="newrow"><button class="btn wide" id="cbMatch">Matching ${ten ? "space" : "listings"}</button><button class="btn wide" id="cbEdit">Edit</button></div></div></div>
    <div class="card" id="cbMc" hidden><h2 style="font-size:20px">Matches</h2><div class="stack" id="cbMl"></div></div></div>`);
  $("#cbBack").onclick = ten ? commRent : commSales;
  $("#cbEdit").onclick = () => { CB.B = JSON.parse(JSON.stringify(B)); commBuyerForm(); };
  const pick = async (go) => { $("#cbMc").hidden = false; $("#cbMl").innerHTML = `<p class="audit">Looking…</p>`;
    let m = []; try { m = ten ? await matchTenant(B) : await matchInvestor(B); } catch (e) { $("#cbMl").innerHTML = `<p class="audit">Could not load: ${esc(e.message.slice(0, 90))}</p>`; return; }
    $("#cbMl").innerHTML = m.slice(0, 40).map(x => `<button type="button" class="item" data-cm="${x.r.ID}" style="text-align:left;width:100%"><div><b>${esc(x.r.Title)}</b><small>${esc([x.r.Suburb, x.c.ctype, ten ? x.m2 && x.m2 + " m²" : x.c.gla && x.c.gla + " m² GLA", x.r.AgentName].filter(Boolean).join(" · "))}</small></div><span class="pill">${esc(ten ? (x.rent ? R(x.rent) + "/m" : "rent –") : R(x.p) + (x.y ? " · " + x.y + "%" : " · yield ?"))}</span></button>`).join("")
      || `<p class="audit">Nothing active fits right now.${go ? " Ask the Listings admin, or capture the listing first." : ""}</p>`;
    document.querySelectorAll("[data-cm]").forEach(el => el.onclick = () => go ? go(+el.dataset.cm) : (cardBack = () => commBuyerCard(id), listingCard(+el.dataset.cm)));
    $("#cbMc").scrollIntoView({ behavior: "smooth" }); };
  $("#cbMatch").onclick = () => pick();
  $("#cbAct").onclick = () => pick(lid => ten ? startLease(lid, id, B) : startCommOffer(lid, id, B));
}

// ---- commercial offers to purchase (Offers list, OfferData.commercial) and deal tracking ----
let COF = null;
async function commOffers() {
  let rows = [];
  try { rows = await bq("Offers", `$select=ID,Title,ListingId,BuyerId,OfferStatus,OfferPrice,OfferData,AgentName,AgentEmail,Modified${isAdmin ? "" : `&$filter=AgentEmail eq '${me.email}'`}&$orderby=Modified desc&$top=300`, () => true); } catch (e) { console.error(e); }
  return rows.filter(r => oData(r).commercial && (isAdmin || (r.AgentEmail || "").toLowerCase() === me.email));
}
async function startCommOffer(lid, buyerId, B) {
  try { const lst = await loadOfferListing(lid), c = cOf(lst.it);
    COF = { id: null, listingId: lid, buyerId, B, it: lst.it, c, status: "Draft", files: [], log: [], deal: null,
      v: { price: String(num(lst.it.AskingPrice) || ""), deposit: "", depDays: "7", fin: (B.cw || {}).fin || "Cash", bond: "", cond: "", conv: "", other: "", otherSplit: "50", comm: "", accDate: addDaysISO(3) } };
    commOfferForm(); } catch (e) { console.error(e); toast("Could not open the listing: " + e.message.slice(0, 90), 1); }
}
async function commOfferCard(oid) {
  try { const it = PREVIEW ? DB.mem.Offers.find(x => x.ID === oid) : await sp(L("Offers") + `/items(${oid})?$select=ID,Title,ListingId,BuyerId,OfferStatus,OfferPrice,OfferData,AgentName,AgentEmail`);
    const d = oData(it), lst = await loadOfferListing(it.ListingId);
    COF = { id: oid, listingId: it.ListingId, buyerId: it.BuyerId, B: d.B, it: lst.it, c: cOf(lst.it), status: it.OfferStatus, files: d.files || [], log: d.log || [], deal: d.deal || null, v: d.v || {} };
    COF.status === "Accepted" ? dealCard() : commOfferForm();
  } catch (e) { console.error(e); toast("Could not open the offer: " + e.message.slice(0, 90), 1); }
}
async function saveCommOffer(status, what) {
  const it = COF.it; COF.log = [...(COF.log || []), { at: new Date().toISOString(), by: me.name, what }];
  const f = { Title: `${it.Title}${it.Suburb ? ", " + it.Suburb : ""} – ${bName(COF.B)}`, ListingId: COF.listingId, BuyerId: COF.buyerId, OfferPrice: num(COF.v.price), OfferStatus: status,
    OfferData: JSON.stringify({ commercial: true, B: COF.B, v: COF.v, files: COF.files, log: COF.log, deal: COF.deal }) };
  if (COF.id) await DB.update("Offers", COF.id, f); else { const r = await DB.create("Offers", { ...f, AgentName: me.name, AgentEmail: me.email }); COF.id = r.ID || r.Id; }
  COF.status = status;
}
async function commOfferForm() {
  const v = COF.v, it = COF.it, done = ["Offer made", "Accepted"].includes(COF.status);
  view = "commoffer"; $("#hSub").textContent = "Commercial offer";
  const firms = await conveyancers().catch(() => []);
  mount(() => `<div class="stack"><button class="btn wide" id="coBack">← Sales</button>
    <div class="card step"><h2>Offer: ${esc(it.Title)}</h2><p class="lead">${esc([it.Suburb, COF.c.ctype, it.AgentName && "listing agent " + it.AgentName].filter(Boolean).join(" · "))} · buyer <b>${esc(bName(COF.B))}</b> · <span class="pill ${COF.status === "Accepted" ? "ok" : "wait"}">${esc(COF.status)}</span></p>
    <div class="grid">
      ${F(v, "price", "Offer price (R)", { num: 1, req: 1 })}${F(v, "deposit", "Deposit (R)", { num: 1 })}${F(v, "depDays", "Deposit within (days)", { num: 1 })}
      ${F(v, "fin", "Finance", { opts: ["Cash", "Bond", "Cash and bond"] })}${F(v, "bond", "Bond amount (R)", { num: 1 })}
      ${F(v, "conv", "Conveyancer (firm)", { opts: ["", ...firms.map(x => x.firm)] })}${F(v, "accDate", "Open for acceptance until", { type: "date" })}
      ${F(v, "other", "Other agency", { h: "if any" })}${F(v, "otherSplit", "Their split (%)", { num: 1 })}
      ${F(v, "comm", "Commission agreed", { h: "e.g. 5% + VAT, or R250 000 + VAT", full: 1 })}
      ${F(v, "cond", "Conditions / special terms", { area: 1, full: 1, h: "suspensive conditions, due diligence, leases ceded, VAT / zero-rated going concern" })}</div>
    <div class="stack" style="margin-top:14px">${DOCS_SOON}
      <button class="btn acc wide big" id="coSave">Save offer</button>
      ${COF.id ? `<button class="btn wide" id="coUp">Upload the signed offer</button>` : ""}
      ${(COF.files || []).map(f => `<p class="audit">Filed: ${esc(f.name)} (${esc(f.who)}, ${esc(fmtD(f.at))})</p>`).join("")}</div></div></div>`);
  bind();
  $("#coBack").onclick = commSales;
  $("#coSave").onclick = async () => { if (markMissing($("#app"))) return toast("Fill in the offer price", 1); try { await saveCommOffer(done ? COF.status : "Draft", "Offer saved"); toast("Offer saved"); commOfferForm(); } catch (e) { toast("Could not save: " + e.message.slice(0, 90), 1); } };
  const up = $("#coUp"); if (up) up.onclick = () => signedPages({ title: "Upload the signed offer", back: commOfferForm, who: [["buyer", "The buyer", "offer made, waiting for the seller"], ["both", "Buyer and seller", "accepted: goes to the Sales Administrator"]],
    file: async (bytes, who) => { const nm = `Commercial OTP signed ${who === "both" ? "accepted" : "by buyer"} ${isoD(new Date())} ${Date.now() % 100000}.pdf`;
      await DB.attach("Offers", COF.id, new File([bytes], nm, { type: "application/pdf" }));
      COF.files = [...(COF.files || []), { name: nm, who: who === "both" ? "Buyer and seller" : "Buyer", at: new Date().toISOString() }];
      if (who === "both") { COF.deal = { stage: "Accepted", dates: { Accepted: isoD(new Date()) }, notes: [], comm: { amount: "", split: "" } }; }
      await saveCommOffer(who === "both" ? "Accepted" : "Offer made", who === "both" ? "Signed by buyer and seller; filed" : "Signed by the buyer; filed");
      try { await DB.update("Buyers", COF.buyerId, { BuyerStatus: who === "both" ? "Bought" : "Offer made" }); } catch (e) { console.warn(e); }
      if (who === "both") { try { await DB.update("Listings", COF.listingId, { ListingStatus: "Under offer" }); } catch (e) { console.warn(e); } await commOtpMail(nm); toast("Filed and sent to the Sales Administrator"); dealCard(); }
      else { toast("Filed. Upload again once the seller has signed."); commOfferForm(); } } });
}
async function commOtpMail(fileName) {
  const v = COF.v, it = COF.it, link = PREVIEW ? "" : `${C.spHost}${new URL(C.site).pathname}/Lists/Offers/Attachments/${COF.id}/${encodeURIComponent(fileName)}`;
  await DB.create("Outbox", { Title: `COMMERCIAL – accepted offer: ${it.Title} – ${bName(COF.B)}`, Kind: "OTP accepted", ListingId: COF.listingId, To: C.team.sales, Cc: [me.email, it.AgentEmail, C.team.listings].filter(Boolean).filter((x, i, a) => a.indexOf(x) === i).join(";"), ReplyTo: me.email,
    Body: mailWrap(`Good day,<br><br>A <b>commercial</b> offer to purchase is signed by the buyer and the seller. The signed copy is filed with the offer in the vault${link ? `: <a href="${link}">open the signed offer</a>` : ""}.`,
      [["Property", [it.Title, it.Suburb].filter(Boolean).join(", ")], ["Type", COF.c.ctype], ["Buyer", bName(COF.B)], ["Price", R(num(v.price))], ["Deposit", num(v.deposit) ? `${R(num(v.deposit))} within ${v.depDays} days` : "None"], ["Finance", v.fin + (num(v.bond) ? ", bond " + R(num(v.bond)) : "")], ["Conditions", v.cond], ["Commission", v.comm], ["Selling agent", me.name], ["Listing agent", it.AgentName || ""], ["Other agency", v.other ? `${v.other} (${num(v.otherSplit) || 50}%)` : ""], ["Conveyancer", v.conv]].filter(r => r[1])) });
}
function dealCard() {
  const D = COF.deal || (COF.deal = { stage: "Accepted", dates: {}, notes: [], comm: { amount: "", split: "" } }), it = COF.it;
  view = "commdeal"; $("#hSub").textContent = "Commercial deal";
  const at = DSTAGES.indexOf(D.stage);
  mount(() => `<div class="stack"><button class="btn wide" id="cdBack">← Sales</button>
    <div class="card step"><h2>${esc(it.Title)}</h2><p class="lead">${esc(bName(COF.B))} · ${esc(R(num(COF.v.price)))} · conveyancer ${esc(COF.v.conv || "–")}</p>
    <div class="stack">${DSTAGES.map((s, i) => `<div class="item ro"><div><b>${i <= at ? "✓ " : ""}${esc(s)}</b><small>${D.dates[s] ? esc(fmtD(D.dates[s])) : "not yet"}</small></div>${i === at + 1 ? `<span class="pills"><input type="date" id="cdD" value="${isoD(new Date())}" style="width:auto"><button class="btn cp" id="cdGo">Done</button></span>` : ""}</div>`).join("")}</div>
    <h3 style="margin:18px 0 6px">Commission</h3><div class="grid">${F(D.comm, "amount", "Commission amount (R)", { num: 1 })}${F(D.comm, "split", "Split", { h: "e.g. Martin 70% / office 30%; other agency 50%" })}</div>
    <h3 style="margin:18px 0 6px">Notes</h3>${(D.notes || []).map(n => `<p class="audit">${esc(fmtD(n.at))} · ${esc(n.by)}: ${esc(n.text)}</p>`).join("") || `<p class="audit">No notes yet.</p>`}
    <label class="f full">Add a note<textarea id="cdN" placeholder="e.g. guarantees requested from FNB"></textarea></label>
    <button class="btn acc wide big" id="cdSave" style="margin-top:12px">Save</button>
    <button class="btn wide" id="cdOffer" style="margin-top:8px">Open the offer</button></div></div>`);
  bind();
  $("#cdBack").onclick = commSales; $("#cdOffer").onclick = commOfferForm;
  const save = async (what) => { const n = $("#cdN").value.trim(); if (n) D.notes = [...(D.notes || []), { at: new Date().toISOString(), by: me.name, text: n }];
    try { await saveCommOffer("Accepted", what || "Deal updated"); toast("Saved"); dealCard(); } catch (e) { toast("Could not save: " + e.message.slice(0, 90), 1); } };
  $("#cdSave").onclick = () => save();
  const go = $("#cdGo"); if (go) go.onclick = () => { const s = DSTAGES[at + 1]; D.stage = s; D.dates[s] = $("#cdD").value || isoD(new Date()); if (s === "Registered") DB.update("Listings", COF.listingId, { ListingStatus: "Sold" }).catch(console.warn); save("Deal stage: " + s); };
}

// photos / PDF of signed pages → one PDF, then opt.file(bytes, who)
function signedPages(opt) {
  const pages = []; let who = opt.who[0][0];
  mount(`<div class="stack"><button class="btn wide" id="spBack">← Back</button><div class="card step"><h2>${esc(opt.title)}</h2>
    <p class="lead">Add a PDF scan, or take a photo of every page in order. Photos are joined into one PDF.</p>
    <div class="newrow"><label class="btn wide" style="text-align:center">Take a photo of a page<input type="file" id="spCam" accept="image/*" capture="environment" hidden></label>
    <label class="btn wide" style="text-align:center">Choose files<input type="file" id="spFile" accept="image/*,application/pdf" multiple hidden></label></div>
    <div class="stack" id="spList" style="margin-top:12px"></div>
    <h3 style="margin:18px 0 8px">Who has signed?</h3>
    <div class="seg">${opt.who.map(([k, b, t], i) => `<button type="button" data-spw="${k}" aria-pressed="${!i}"><b>${b}</b><span>${t}</span></button>`).join("")}</div>
    <button class="btn acc wide big" id="spGo" style="margin-top:14px" disabled>File the signed document</button></div></div>`);
  const draw = () => { $("#spList").innerHTML = pages.map((f, i) => `<div class="item ro"><div><b>${i + 1}. ${esc(f.name)}</b></div><button class="btn cp" data-spx="${i}">Remove</button></div>`).join(""); document.querySelectorAll("[data-spx]").forEach(b => b.onclick = () => { pages.splice(+b.dataset.spx, 1); draw(); }); $("#spGo").disabled = !pages.length; };
  const take = e => { for (const f of e.target.files) pages.push(f); e.target.value = ""; draw(); };
  $("#spCam").onchange = take; $("#spFile").onchange = take; $("#spBack").onclick = opt.back;
  document.querySelectorAll("[data-spw]").forEach(b => b.onclick = () => { who = b.dataset.spw; document.querySelectorAll("[data-spw]").forEach(x => x.setAttribute("aria-pressed", x === b)); });
  $("#spGo").onclick = async () => {
    if (!navigator.onLine) return toast("No signal. Upload when you're online.", 1);
    const btn = $("#spGo"); btn.disabled = true; btn.textContent = "Joining the pages…";
    try { const bytes = await pagesToPdf(pages); btn.textContent = "Uploading…"; await opt.file(bytes, who); }
    catch (e) { console.error(e); btn.disabled = false; btn.textContent = "File the signed document"; toast("Could not file: " + e.message.slice(0, 100), 1); }
  };
}

// ---- RENTALS tab ----
async function commRent() {
  if (!canComm()) return commNo();
  CTAB = "rent"; view = "commrent"; cardBack = null; $("#hSub").textContent = "Commercial · Rentals"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${commTabs()}
    <div class="newrow"><button class="btn acc big" id="crNewL">+ New commercial space to let</button><button class="btn acc big" id="crNewT">+ New tenant enquiry</button></div>
    <button class="btn big wide" id="crExp">Lease expiries (6 / 12 / 18 months)</button>
    <div class="card"><h2 style="font-size:20px">My commercial space to let</h2><p class="lead" style="margin:4px 0 12px">Captured like a rental listing; the Rental Administrator sees it marked Commercial.</p><div class="stack" id="crL"><p class="audit">Loading…</p></div></div>
    <div class="card"><h2 style="font-size:20px">Tenant enquiries</h2><p class="lead" style="margin:4px 0 12px">Tap one for matching space and an offer to lease.</p><div class="stack" id="crT"><p class="audit">Loading…</p></div></div>
    <div class="card"><h2 style="font-size:20px">Offers to lease and leases</h2><div class="stack" id="crO"><p class="audit">Loading…</p></div></div></div>`);
  bindCommTabs();
  $("#crNewL").onclick = () => startCommListing("Rental");
  $("#crNewT").onclick = () => { CB = { id: null, B: newCommBuyer("tenant") }; commBuyerForm(); };
  $("#crExp").onclick = leaseExpiries; LBACK = commRent;
  if (!navigator.onLine) { ["#crL", "#crT", "#crO"].forEach(s => $(s).innerHTML = `<p class="audit">Needs signal.</p>`); return; }
  const { rows, loc } = await myCommListings("Rental");
  $("#crL").innerHTML = [...loc.map(locRow), ...rows.map(cListRow)].join("") || `<p class="audit">No commercial space to let yet.</p>`; bindCListRows(rows);
  const ts = await commBuyers("tenant");
  $("#crT").innerHTML = ts.map(cBuyerRow).join("") || `<p class="audit">No tenant enquiries yet.</p>`; document.querySelectorAll("[data-cb]").forEach(el => el.onclick = () => commBuyerCard(+el.dataset.cb));
  const ls = (await commLeases()).filter(r => r.LeaseStatus === "Offer to lease" || r.LeaseStatus === "Signed");
  $("#crO").innerHTML = ls.map(leaseRow).join("") || `<p class="audit">No offers to lease yet.</p>`; bindLeaseRows(ls);
}
async function commLeases() {
  let rows = [];
  try { rows = await bq("CommercialLeases", `$select=ID,Title,ListingId,BuyerId,Tenant,Property,LeaseStatus,LeaseStart,LeaseEnd,Rent,LeaseData,AgentName,AgentEmail,Modified${isAdmin ? "" : `&$filter=AgentEmail eq '${me.email}'`}&$orderby=LeaseEnd asc&$top=1000`, () => true); } catch (e) { console.warn("leases", e); }
  return rows.filter(r => isAdmin || (r.AgentEmail || "").toLowerCase() === me.email);
}
const dOnly = s => s ? String(s).slice(0, 10) : "";
const leaseRow = r => `<div class="item" data-ls="${r.ID}"><div><b>${esc(r.Property || r.Title)}</b><small>${esc([r.Tenant, num(r.Rent) && R(num(r.Rent)) + "/month", r.LeaseEnd && "ends " + fmtD(dOnly(r.LeaseEnd)), isAdmin ? r.AgentName : ""].filter(Boolean).join(" · "))}</small></div><span class="pill ${r.LeaseStatus === "Signed" || r.LeaseStatus === "Existing" ? "ok" : "wait"}">${esc(r.LeaseStatus)}</span></div>`;
function bindLeaseRows(rows) { document.querySelectorAll("[data-ls]").forEach(el => el.onclick = () => leaseCard(rows.find(x => x.ID === +el.dataset.ls))); }
async function leaseRemind() { if (!navigator.onLine) return 0; const rs = await commLeases(); return rs.filter(r => ["Signed", "Existing"].includes(r.LeaseStatus) && r.LeaseEnd && monthsTo(dOnly(r.LeaseEnd)) <= 6 && monthsTo(dOnly(r.LeaseEnd)) > -1).length; }
let CL = null, LBACK = null; // offer to lease / lease being edited: { id, status, listingId, buyerId, v, log, files }
const leaseBlank = () => ({ landlord: "", tenant: "", prop: "", unit: "", m2: "", rent: "", esc: String(C.commEsc ?? 7), term: "36", start: "", end: "", deposit: "", beneficial: "", rentFree: "0", surety: "", comm: "", renewal: "", notes: "", follow: [] });
async function startLease(lid, buyerId, B) {
  try { const lst = await loadOfferListing(lid), it = lst.it, c = cOf(it), w = B.cw || {}, rent = cRent(c, lst.X);
    CL = { id: null, status: "Offer to lease", listingId: lid, buyerId, files: [], log: [],
      v: { ...leaseBlank(), landlord: it.SellerName || "", tenant: bName(B), prop: [it.Title, it.Suburb].filter(Boolean).join(", "), unit: c.space, m2: c.m2, rent: rent ? String(rent) : "", esc: c.esc || "7", term: c.term || "36", start: c.from || "", deposit: rent && num(c.deposit) ? String(rent * num(c.deposit)) : "", surety: B.ent.sign || "" } };
    leaseForm2(); } catch (e) { console.error(e); toast("Could not open the space: " + e.message.slice(0, 90), 1); }
}
function leaseCard(r) { if (!r) return; const d = leaseData(r); CL = { id: r.ID, status: r.LeaseStatus, listingId: r.ListingId, buyerId: r.BuyerId, files: d.files || [], log: d.log || [], v: { ...leaseBlank(), ...(d.v || {}) } }; leaseForm2(); }
async function saveLease(status, what) {
  const v = CL.v; if (v.start && v.term && !v.endSet) v.end = addMonths(v.start, v.term);
  CL.log = [...(CL.log || []), { at: new Date().toISOString(), by: me.name, what }];
  const f = { Title: `${v.prop}${v.unit ? " – " + v.unit : ""} – ${v.tenant}`, Tenant: v.tenant, Property: [v.prop, v.unit].filter(Boolean).join(" – "), LeaseStatus: status, LeaseStart: v.start ? v.start + "T12:00:00Z" : null, LeaseEnd: v.end ? v.end + "T12:00:00Z" : null, Rent: num(v.rent) || null,
    ListingId: CL.listingId || null, BuyerId: CL.buyerId || null, LeaseData: JSON.stringify({ commercial: true, v, files: CL.files, log: CL.log }) };
  if (CL.id) await DB.update("CommercialLeases", CL.id, f); else { const r = await DB.create("CommercialLeases", { ...f, AgentName: me.name, AgentEmail: me.email }); CL.id = r.ID || r.Id; }
  CL.status = status;
}
function leaseForm2() {
  const v = CL.v, ex = CL.status === "Existing" || CL.status === "Ended", fresh = !CL.id;
  if (v.start && v.term && !v.endSet) v.end = addMonths(v.start, v.term);
  view = fresh ? "commleaseform" : "commlease"; $("#hSub").textContent = ex ? "Lease" : "Offer to lease";
  mount(() => `<div class="stack"><button class="btn wide" id="lfBack">← Rentals</button>
    <div class="card step"><h2>${ex ? "Lease" : "Offer to lease"}${v.prop ? ": " + esc(v.prop) : ""}</h2><p class="lead"><span class="pill ${["Signed", "Existing"].includes(CL.status) ? "ok" : "wait"}">${esc(CL.status)}</span></p>
    <div class="grid">
      ${F(v, "landlord", "Landlord", { req: 1 })}${F(v, "tenant", "Tenant", { req: 1 })}
      ${F(v, "prop", "Property", { req: 1, full: 1 })}${F(v, "unit", "Unit / space")}${F(v, "m2", "Size (m²)", { num: 1 })}
      ${F(v, "rent", "Monthly rent (R, excl. VAT)", { num: 1, req: 1 })}${F(v, "esc", "Escalation (% a year)", { num: 1 })}
      ${F(v, "start", "Lease start", { type: "date", req: 1, change: () => { v.endSet = false; leaseForm2(); } })}${F(v, "term", "Term (months)", { num: 1, change: () => { v.endSet = false; leaseForm2(); } })}
      ${F(v, "end", "Lease end", { type: "date", h: "worked out from start + term; change it if different", change: () => { v.endSet = true; } })}
      ${ex ? F(v, "renewal", "Renewal option", { ph: "e.g. 1 × 3 years, 6 months' notice" }) : F(v, "deposit", "Deposit (R)", { num: 1 }) + F(v, "beneficial", "Beneficial occupation from", { type: "date" }) + F(v, "rentFree", "Rent-free months", { num: 1 }) + F(v, "surety", "Surety (director)")}
      ${F(v, "comm", "Commission agreed", { full: 1, h: "the commercial rental commission rules are still to be set by Alex" })}
      ${F(v, "notes", "Notes / special terms", { area: 1, full: 1 })}</div>
    ${CL.id && ["Signed", "Existing"].includes(CL.status) ? `<h3 style="margin:18px 0 6px">Follow-up</h3>${(v.follow || []).map(n => `<p class="audit">${esc(fmtD(n.at))} · ${esc(n.by)}: ${esc(n.text)}</p>`).join("") || `<p class="audit">No follow-ups yet.</p>`}<label class="f full">Add a follow-up note<textarea id="lfN" placeholder="e.g. spoke to the tenant: wants to renew, bigger unit"></textarea></label>` : ""}
    <div class="stack" style="margin-top:14px">${ex ? "" : DOCS_SOON}
      <button class="btn acc wide big" id="lfSave">Save</button>
      ${CL.id && CL.status === "Offer to lease" ? `<button class="btn wide" id="lfUp">Upload the signed offer to lease / lease</button>` : ""}
      ${CL.id && ["Signed", "Existing"].includes(CL.status) ? `<button class="btn wide" id="lfEnd">Mark the lease as ended</button>` : ""}
      ${(CL.files || []).map(f => `<p class="audit">Filed: ${esc(f.name)} (${esc(fmtD(f.at))})</p>`).join("")}</div></div></div>`);
  bind();
  $("#lfBack").onclick = () => (LBACK || commRent)();
  $("#lfSave").onclick = async () => { if (markMissing($("#app"))) return toast("Fill in the fields marked in red", 1); const n = $("#lfN") && $("#lfN").value.trim(); if (n) v.follow = [...(v.follow || []), { at: new Date().toISOString(), by: me.name, text: n }];
    try { await saveLease(CL.status, n ? "Follow-up: " + n : CL.id ? "Updated" : "Captured"); toast("Saved"); leaseForm2(); } catch (e) { toast("Could not save: " + e.message.slice(0, 90), 1); } };
  const en = $("#lfEnd"); if (en) en.onclick = async () => { if (!confirm("Mark this lease as ended?")) return; try { await saveLease("Ended", "Lease ended"); toast("Marked as ended"); commRent(); } catch (e) { toast(e.message.slice(0, 90), 1); } };
  const up = $("#lfUp"); if (up) up.onclick = () => signedPages({ title: "Upload the signed offer to lease / lease", back: leaseForm2, who: [["both", "Landlord and tenant", "signed: the space is let"], ["tenant", "The tenant", "waiting for the landlord"]],
    file: async (bytes, who) => { const nm = `Commercial lease signed ${who === "both" ? "by both" : "by tenant"} ${isoD(new Date())} ${Date.now() % 100000}.pdf`;
      await DB.attach("CommercialLeases", CL.id, new File([bytes], nm, { type: "application/pdf" }));
      CL.files = [...(CL.files || []), { name: nm, who, at: new Date().toISOString() }];
      if (who === "both") { await saveLease("Signed", "Signed by landlord and tenant; filed");
        if (CL.listingId) try { await DB.update("Listings", CL.listingId, { ListingStatus: "Let" }); } catch (e) { console.warn(e); }
        if (CL.buyerId) try { await DB.update("Buyers", CL.buyerId, { BuyerStatus: "Bought" }); } catch (e) { console.warn(e); }
        toast("Filed. The space is marked as let and the lease is on the expiry list."); }
      else { await saveLease("Offer to lease", "Signed by the tenant; filed"); toast("Filed. Upload again once the landlord has signed."); }
      leaseForm2(); } });
}
async function leaseExpiries() {
  if (!canComm()) return commNo();
  view = "commexp"; $("#hSub").textContent = "Lease expiries"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack"><button class="btn wide" id="leBack">← Rentals</button><button class="btn acc big" id="leAdd">+ Add an existing lease</button>
    <div class="card"><h2 style="font-size:20px">Commercial leases by end date</h2><p class="lead" style="margin:4px 0 12px">Tenants and landlords to call about renewals and moves. Signed leases from the app are added automatically.</p><div class="stack" id="leL"><p class="audit">Loading…</p></div></div></div>`);
  LBACK = leaseExpiries; $("#leBack").onclick = commRent; $("#leAdd").onclick = () => { CL = { id: null, status: "Existing", files: [], log: [], v: leaseBlank() }; leaseForm2(); };
  const rows = (await commLeases()).filter(r => ["Signed", "Existing"].includes(r.LeaseStatus) && r.LeaseEnd).sort((a, b) => dOnly(a.LeaseEnd).localeCompare(dOnly(b.LeaseEnd)));
  const band = r => { const m = monthsTo(dOnly(r.LeaseEnd)); return m < 0 ? "Ended (update it)" : m <= 6 ? "Within 6 months" : m <= 12 ? "6 to 12 months" : m <= 18 ? "12 to 18 months" : "Later"; };
  const groups = ["Ended (update it)", "Within 6 months", "6 to 12 months", "12 to 18 months", "Later"].map(g => [g, rows.filter(r => band(r) === g)]).filter(g => g[1].length);
  $("#leL").innerHTML = groups.map(([g, rs]) => `<h3 style="margin:10px 0 6px">${esc(g)} <span class="pill">${rs.length}</span></h3>` + rs.map(leaseRow).join("")).join("") || `<p class="audit">No leases yet. Add the existing leases you know of above.</p>`;
  bindLeaseRows(rows);
}

/* ---------------- Admin: deals register (from the OTP onwards) and business overview ----------------
   Deals list in the vault (admins only: agents and visitors are taken off it). A deal starts when the Sales
   Administrator sends the signed OTP to the conveyancer: from an accepted OTP in the app, or added by hand for deals
   that came in by email. Finance (bond originator, bank, loan, interest rate) is filled in as the grant comes in.
   Progress updates go to the agent by email and stay on the deal as its history (Alex, 9 Dec 2026). */
const DSTAT = ["Instruction sent", "Waiting for bond", "Bond granted", "Cash secured", "Guarantees received", "Lodged", "Registered", "Collapsed"];
const DOPEN = s => !["Registered", "Collapsed"].includes(s || "");
const ORIGS = ["", "Ooba", "BetterBond", "Bond Gallery", "Mortgage Max", "Approve You SA", "Bonds Simplified", "Bank direct", "Private banker", "Other"];
const DBANKS = ["", "ABSA", "FNB", "Nedbank", "Standard Bank", "Investec", "Capitec", "SA Home Loans", "Other"];
const FINS = ["Bond", "Cash", "Bond and cash"];
const DFIELDS = "ID,Title,DealDate,LeadNo,ListingId,OfferId,AgentName,AgentEmail,Buyer,Seller,Price,Finance,Originator,Consultant,OriginatorRef,Bank,LoanAmount,RateType,RateMargin,RateValue,PrimeRate,GrantDate,Conveyancer,DealStatus,RegDate,Comment,DealData,Modified";
const DFIELDS2 = DFIELDS.replace(",Modified", ",Stage,Progress,NextStep,NextDue,BondLine,AttLine,CallList,Modified");
let DL = null, DMON = "open", DROWS = null;
const sn = s => { const x = parseFloat(String(s ?? "").replace(",", ".").replace(/[^\d.\-]/g, "")); return isFinite(x) ? x : null; };
const ymOf = s => String(s || "").slice(0, 7);
const ymLabel = k => k ? new Date(k + "-15T12:00:00").toLocaleDateString("en-ZA", { month: "long", year: "numeric" }) : "";
const dDate = s => s ? String(s).slice(0, 10) : "";
const dIso = s => s ? s + "T12:00:00Z" : null;
const dData = r => { try { return JSON.parse(r.DealData || "{}"); } catch (e) { return {}; } };
const guessEmail = n => { const w = String(n || "").trim().toLowerCase().replace(/[^a-z\s-]/g, "").split(/\s+/).filter(Boolean); return w.length > 1 ? `${w[0]}.${w.slice(1).join("")}@century21.co.za` : ""; };
const pct = (a, b) => b ? Math.round(a / b * 100) : 0;
const marginTxt = m => m == null || m === "" ? "" : +m === 0 ? "Prime" : `Prime ${+m < 0 ? "−" : "+"} ${Math.abs(+m).toFixed(2).replace(/\.?0+$/, "")}%`;
const rateTxt = r => r.RateType === "Fixed" ? (r.RateValue ? `${r.RateValue}% fixed` : "") : [marginTxt(r.RateMargin), r.RateValue ? `(${r.RateValue}%)` : ""].filter(Boolean).join(" ");
const finTxt = r => r.Finance === "Cash" ? "Cash" : [r.Originator, r.Bank].filter(Boolean).join(" · ") || (r.Finance || "");
const dPill = s => `<span class="pill ${s === "Registered" ? "ok" : s === "Collapsed" ? "bad" : "wait"}">${esc(s || "Instruction sent")}</span>`;

// The register holds 10 years of Fusion history: by default only open deals and the last year's closed ones are loaded (fast); "all" loads everything.
let DROWS_ALL = false;
async function dealRows(force, all) {
  if (DROWS && !force && (DROWS_ALL || !all)) return DROWS;
  if (PREVIEW) { DROWS_ALL = true; return DROWS = DB.mem.Deals.slice().sort((a, b) => dDate(b.DealDate).localeCompare(dDate(a.DealDate))); }
  const since = DR.ymd(Date.now() - 400 * 864e5) + "T00:00:00Z", flt = all ? "" : `&$filter=(DealStatus ne 'Registered' and DealStatus ne 'Collapsed') or DealDate ge datetime'${since}'`;
  let r; try { r = await DB.query("Deals", `$select=${DFIELDS2}${flt}&$orderby=DealDate desc&$top=4000`); }
  catch (e) { console.warn("deals filter refused, loading all", e); try { r = await DB.query("Deals", `$select=${DFIELDS2}&$orderby=DealDate desc&$top=4000`); all = true; } // the filter refused: load everything
    catch (e2) { r = await DB.query("Deals", `$select=${DFIELDS}&$orderby=DealDate desc&$top=4000`); all = true; } } // before the vault has the v13 fields
  DROWS_ALL = !!all; return DROWS = r;
}
// every deal without the heavy DealData: for counts and the overview
async function dealRowsLight() {
  if (PREVIEW) return DB.mem.Deals.slice();
  return DB.query("Deals", `$select=${DFIELDS.replace(",DealData", "")}&$orderby=DealDate desc&$top=5000`);
}
// accepted OTPs (signed by buyer and seller in the app) that are not in the register yet
let DNEW = null, DMST = null;
async function newOtps(rows) {
  const offers = PREVIEW ? DB.mem.Offers.filter(x => x.OfferStatus === "Accepted") : await DB.query("Offers", "$select=ID,Title,ListingId,BuyerId,AgentName,AgentEmail,OfferPrice,OfferData,Modified&$filter=OfferStatus eq 'Accepted'&$orderby=Modified desc&$top=300");
  const have = new Set((rows || []).map(r => +r.OfferId).filter(Boolean));
  return offers.filter(o => !have.has(+o.ID));
}

/* ---- the Admin page: every admin duty in one place ---- */
async function adminHub() {
  view = "admin"; cardBack = adminHub; $("#hSub").textContent = "Admin"; document.querySelector(".navbar")?.remove();
  const c = adminCounts || {}, w = k => c[k] ? `<span class="pill wait">${c[k]} waiting</span>` : "";
  mount(`<div class="stack">${adminTabs("admin")}<button class="btn wide" id="adhome">← Home</button>
    <div class="card"><h2 style="font-size:22px">Admin</h2><p class="lead" style="margin:4px 0 0">The office admins' work in one place: listings to capture, applications, agents' update requests, the deals register and the business overview.</p></div>
    <div class="tiles">
      <button class="tile" data-ah="Sale"><b>Sales queue ${w("Sale")}</b><span>New sales listings to capture on MOON (Listings Administrator)</span></button>
      <button class="tile" data-ah="Rental"><b>Rental queue ${w("Rental")}</b><span>New rental listings to capture (Rental Administrator)</span></button>
      <button class="tile" data-ah="apps"><b>Applications ${w("apps")}</b><span>Rental applications to review and decide</span></button>
      <button class="tile" data-ah="updates"><b>Update requests ${w("updates")}</b><span>Price changes, extensions and withdrawals from agents</span></button>
      <button class="tile reg" data-ah="deals"><b>Deals register ${w("deals")}</b><span>From the OTP to registration: pending and in transfer, the call list, Bond and Attorney feedback from Rouxne's email</span></button>
      <button class="tile reg" data-ah="overview"><b>Business overview</b><span>Deals per month, cash vs bond, originators, banks and their rates, agents, deals in progress</span></button>
      <button class="tile" data-ah="all"><b>All listings</b><span>Every listing, any status</span></button>
      <button class="tile" data-ah="agents"><b>Agents</b><span>The agent list, PPRA numbers, who may sign in (paused / pilot / open), and "View as" to test the app as any agent</span></button>
    </div></div>`);
  bindTabs(); $("#adhome").onclick = home;
  document.querySelectorAll("[data-ah]").forEach(b => b.onclick = () => adminGo(b.dataset.ah));
  if (!adminCounts) { await loadAdminCounts(); if (view === "admin") adminHub(); }
}
function adminGo(k) { k === "agents" ? agentsPage() : k === "admin" ? adminHub() : k === "all" ? allListings() : k === "apps" ? applications() : k === "deals" ? deals() : k === "overview" ? overview() : queue(k); }
async function dealsWaiting() {
  try { const rows = PREVIEW ? DB.mem.Deals : await DB.query("Deals", "$select=ID,OfferId&$filter=OfferId ne null&$top=5000"); return (await newOtps(rows)).length; } catch (e) { return 0; }
}

/* ---- the deals register ----
   Every sale from the OTP to registration, run on the process Alex agreed on 9 Dec 2026 (deal-rules.js): the 14 milestones and
   the steps inside them, when each is due, Bond and Attorney feedback from Rouxne's email, follow-up drafts in her Drafts folder,
   and a call list when nobody answers within 2 working days. Admins see every deal; agents see their own under "My deals". */
const dX2 = r => { const x = dData(r); x.done = x.done || {}; x.sub = x.sub || {}; x.conds = x.conds || {}; x.contacts = x.contacts || {}; x.feed = x.feed || []; x.log = x.log || []; return x; };
const dIn = (r, x) => ({ date: dDate(r.DealDate) || DR.ymd(Date.now()), fin: r.Finance, done: x.done, conds: x.conds, asks: x.asks || [], cancelled: !!x.cancelled });
const dPlan = r => { const x = dX2(r); return { x, p: DR.plan(dIn(r, x), Date.now()) }; };
const pbar = n => `<div class="pbar" title="${n}%"><i style="width:${Math.max(2, Math.min(100, n || 0))}%"></i></div>`;
const shortD = s => s ? new Date(String(s).slice(0, 10) + "T12:00:00Z").toLocaleDateString("en-ZA", { day: "numeric", month: "short" }) : "";
const stagePill = s => `<span class="pill ${s === "Registered" ? "ok" : s === "Cancelled" ? "bad" : s === "Pending" ? "wait" : ""}">${esc(s)}</span>`;
const feedLine = (l, lab) => l ? `<small class="fl"><b>${esc(lab)}</b> ${esc(shortD(l.at))}: ${esc(l.t)}</small>` : "";
const lastOf = (x, c) => x.feed.filter(l => l.c === c).slice(-1)[0] || null;
let DTAB = "Pending", DQ = "";
// the same deal under another name? (erf or street number plus the street or estate name)
const dKey = t => { const A = String(t || "").toUpperCase(), n = (A.match(/\b\d{1,6}[A-Z]?\b/) || [""])[0], w = (A.match(/[A-Z]{4,}/g) || []).filter(x => !/^(STREET|AVENUE|ROAD|DRIVE|EXTENSION|ESTATE|PARK|UNIT|PORTION|FARM|SECTION|VILLAGE|NATURE|RIDGE)$/.test(x))[0] || ""; return n && w ? n + " " + w : ""; };

async function deals(fresh = true) {
  view = "deals"; cardBack = deals; $("#hSub").textContent = "Deals register"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${adminTabs("deals")}<button class="btn wide" id="dback">← Admin</button>
    <div class="card" id="dnew" hidden><h2 style="font-size:20px">Accepted OTPs to add</h2><p class="lead" style="margin:4px 0 12px">Signed by the buyer and the seller in the app. Once you have sent the OTP to the conveyancer, open it and add it to the register.</p><div class="stack" id="dnewL"></div></div>
    <div class="card"><h2 style="font-size:22px">Deals register</h2><p class="lead" style="margin:4px 0 12px">Every sale from the OTP to registration. The email scan keeps the Bond and Attorney feedback up to date and drafts Rouxne's follow-ups; tap a deal to tick a step yourself.</p>
      <button class="btn acc wide" id="dadd">+ Add a deal by hand</button>
      <input id="dq" type="search" placeholder="Search: address, buyer, seller, agent or attorney" style="margin-top:12px;width:100%" autocomplete="off">
      <nav class="tabs" id="dtab" style="margin-top:12px"></nav>
      <div id="dmonW" hidden><nav class="tabs" id="dmon" style="margin-top:8px"></nav></div>
      <div class="stack" id="dL" style="margin-top:12px"><p class="audit">Loading…</p></div>
      <button class="btn wide" id="dxl" style="margin-top:12px" hidden>Download in Ooba's layout (Excel)</button></div>
    <div class="card" id="dseed" hidden></div><div class="card" id="dseed2" hidden></div><div class="card" id="dfus" hidden></div></div>`);
  bindTabs(); $("#dback").onclick = adminHub; $("#dadd").onclick = () => dealOpen(null);
  let rows = [];
  try { rows = await dealRows(fresh === true || !DROWS, DTAB === "By month" || DTAB === "Not matched"); }
  catch (e) { $("#dL").innerHTML = `<p class="err">${/does not exist/i.test(e.message) ? "The Deals register is being set up in the vault. Close the app, open it again, and give it a minute." : "Could not load: " + esc(e.message.slice(0, 140))}</p>`; return; }
  if (view !== "deals") return;
  try {
    const nw = (fresh === true || !DNEW) ? (DNEW = await newOtps(rows)) : DNEW;
    if (nw.length && view === "deals") { $("#dnew").hidden = false;
      $("#dnewL").innerHTML = nw.map(o => { const d = oData(o); return `<div class="item" data-no="${o.ID}"><div><b>${esc(String(o.Title || "").split(" – ")[0])}</b><small>${esc(bName(d.B || { type: "Individual", people: [{}] }))} · ${esc(o.AgentName || "")} · ${esc(R(o.OfferPrice))}</small><small>Accepted ${esc(fmtD(o.Modified))} · ${esc(((d.v || {}).fin) || "")}</small></div><span class="pill wait">Add</span></div>`; }).join("");
      document.querySelectorAll("[data-no]").forEach(el => el.onclick = () => dealFromOffer(nw.find(o => o.ID === +el.dataset.no))); }
  } catch (e) { console.warn("accepted OTPs", e); }
  // closed deals brought in from Fusion as history stay out of the lists after a year (they still count on the overview)
  const yearAgo = DR.ymd(Date.now() - 365 * 864e5), recent = o => !o.x.history || String(o.r.DealDate || "").slice(0, 10) >= yearAgo;
  const P = rows.filter(r => DOPEN(r.DealStatus) || dDate(r.DealDate) >= yearAgo).map(r => ({ r, ...dPlan(r) })), stageOf = o => o.x.cancelled || o.r.DealStatus === "Collapsed" ? "Cancelled" : o.p.stage;
  const groups = { Pending: P.filter(o => stageOf(o) === "Pending"), "In transfer": P.filter(o => stageOf(o) === "In transfer"), "Deeds Office": P.filter(o => stageOf(o) === "In the Deeds Office"),
    "Call list": P.filter(o => (o.x.calls || []).length || (o.x.flags || []).some(f => !f.ok)), Registered: P.filter(o => stageOf(o) === "Registered" && recent(o)), Cancelled: P.filter(o => stageOf(o) === "Cancelled" && recent(o)),
    "Check stages": P.filter(o => !o.x.history && !o.x.checked), "Please confirm": P.filter(o => (o.x.confirm || []).some(c => !c.done)) };
  let un = []; try { if (fresh === true || !DMST) DMST = await dealMailState(); un = (DMST.unmatched || []).filter(u => !rows.some(r => (dData(r).conv || []).includes(u.conv)) && !u.done); } catch (e) {}
  const tabs = [...Object.keys(groups).map(k => [k, groups[k].length]), ["Not matched", un.length], ["By month", 0]];
  if (!tabs.some(t => t[0] === DTAB)) DTAB = "Pending";
  $("#dtab").innerHTML = tabs.map(([k, n]) => `<button type="button" data-dt="${k}" class="${DTAB === k ? "cur" : ""}">${esc(k)}${n ? `<span class="tn"${k === "Call list" || k === "Not matched" || k === "Please confirm" ? "" : ' style="background:var(--soft)"'}>${n}</span>` : ""}</button>`).join("");
  document.querySelectorAll("[data-dt]").forEach(b => b.onclick = () => { DTAB = b.dataset.dt; DQ = ""; deals(false); });
  const open = id => dealOpen(rows.find(r => r.ID === +id));
  const card = o => { const r = o.r, x = o.x, p = o.p, nx = p.next, late = nx && nx.late > 0;
    return `<div class="item deal" data-dl="${r.ID}"><div style="flex:1;min-width:0"><b>${esc(r.Title)}</b><small>${esc(r.AgentName || "")}${r.Buyer ? " · " + esc(r.Buyer) : ""} · ${esc(r.Finance === "Cash" ? "Cash" : finTxt(r) || "Bond")}</small>${pbar(p.progress)}
      ${feedLine(lastOf(x, "bond"), "Bond")}${feedLine(lastOf(x, "att"), "Attorneys")}
      ${nx ? `<small class="${late ? "late" : ""}">Next: ${esc(nx.t)} · due ${esc(shortD(nx.due))}${late ? ` · ${nx.late} working day${nx.late > 1 ? "s" : ""} late` : ""}</small>` : ""}
      ${DTAB === "Call list" ? (x.flags || []).filter(f => !f.ok).map(f => `<small class="late"><b>Check by phone:</b> ${esc(f.t)}</small>`).join("") + (x.calls || []).map(c => `<small><b>Phone ${esc(c.who)}${c.phone ? " " + esc(c.phone) : ""}</b>: ${esc(c.what)}${c.n > 1 ? ` (${c.n} emails unanswered)` : ""}</small>`).join("") : ""}</div>
      <span class="pill">${p.progress}%</span></div>`; };
  const mx = $("#dxl"), q = $("#dq"); q.value = DQ;
  let qt; q.oninput = () => { clearTimeout(qt); qt = setTimeout(() => { DQ = q.value; deals(false); }, 250); };
  if (DQ.trim()) {
    q.focus(); q.setSelectionRange(DQ.length, DQ.length);
    document.querySelectorAll("[data-dt]").forEach(b => b.classList.remove("cur"));
    const words = DQ.toLowerCase().split(/\s+/).filter(Boolean), hay = r => [r.Title, r.Buyer, r.Seller, r.AgentName, r.Conveyancer, r.Originator, r.Bank, r.LeadNo].join(" ").toLowerCase();
    const hits = rows.filter(r => words.every(w => hay(r).includes(w))).map(r => P.find(o => o.r === r) || { r, ...dPlan(r) });
    dealCheckView(hits, stageOf, true); return;
  }
  if (DTAB === "Not matched") {
    // each email gets the likeliest deals (words in its subject vs address, buyer and seller) plus a search box for surname or address
    const STOP = new Set("offer purchase erf street str avenue ave road drive the van der and fw fwd re aw unit ptn portion farm of to for our ref transfer transport".split(" "));
    const toks = t => String(t || "").toLowerCase().replace(/[^a-z0-9 ]/g, " ").split(/\s+/).filter(w => w.length > 2 && !STOP.has(w));
    const dtext = r => [r.Title, r.Buyer, r.Seller].join(" "), cand = rows.slice().sort((a, b) => (DOPEN(b.DealStatus) - DOPEN(a.DealStatus)) || String(a.Title).localeCompare(b.Title));
    const suggest = subj => { const w = new Set(toks(subj)); return cand.map(r => [r, toks(dtext(r)).filter(t => w.has(t)).length]).filter(x => x[1]).sort((a, b) => b[1] - a[1]).slice(0, 3).map(x => x[0]); };
    const btn = (u, r) => `<button type="button" class="btn" data-ul="${esc(u.id)}" data-to="${r.ID}" style="text-align:left;margin-top:6px;width:100%"><b>${esc(r.Title)}</b>${r.Buyer ? ` <small style="display:inline">· ${esc(r.Buyer)}</small>` : ""}${DOPEN(r.DealStatus) ? "" : ` <small style="display:inline">· ${esc(r.DealStatus)}</small>`}</button>`;
    $("#dL").innerHTML = un.length ? `<p class="audit">Emails about deals that the scan couldn't place. Tap the deal it belongs to, or type a surname or address to find it. Later emails in the same thread then go there by themselves.</p>` + un.slice().reverse().map(u => { const sg = suggest(u.subj);
      return `<div class="item ro"><div style="flex:1;min-width:0"><b>${esc(u.subj)}</b><small>${u.out ? "Rouxne to" : "From"} ${esc(u.who)} · ${esc(shortD(u.at))}</small>
      ${sg.length ? `<small style="margin-top:8px"><b>Likely:</b></small>${sg.map(r => btn(u, r)).join("")}` : ""}
      <input type="search" data-uq="${esc(u.id)}" placeholder="Type a surname or address" style="margin-top:8px;width:100%" autocomplete="off"><div data-ur="${esc(u.id)}"></div>
      <button type="button" class="btn acc" data-unew="${esc(u.id)}" style="margin-top:8px">New deal: add it to the register</button>
      <button type="button" class="btn" data-ul="${esc(u.id)}" data-to="x" style="margin-top:8px">Not a deal: hide it</button></div></div>`; }).join("") : `<p class="audit">Nothing waiting. The scan placed every deal email.</p>`;
    const bindL = () => document.querySelectorAll("[data-ul]").forEach(b => b.onclick = () => { b.disabled = true; dealAssign(un.find(u => u.id === b.dataset.ul), b.dataset.to, rows); });
    document.querySelectorAll("[data-uq]").forEach(q => q.oninput = () => { const u = un.find(z => z.id === q.dataset.uq), words = q.value.toLowerCase().split(/\s+/).filter(Boolean), out = document.querySelector(`[data-ur="${CSS.escape(q.dataset.uq)}"]`);
      out.innerHTML = !words.length ? "" : (cand.filter(r => { const h = dtext(r).toLowerCase(); return words.every(w => h.includes(w)); }).slice(0, 8).map(r => btn(u, r)).join("") || `<small>No deal matches.</small>`); bindL(); });
    bindL();
    document.querySelectorAll("[data-unew]").forEach(b => b.onclick = () => dealFromEmail(un.find(u => u.id === b.dataset.unew), un));
  } else if (DTAB === "Please confirm") {
    dealConfirmView(groups["Please confirm"]); return;
  } else if (DTAB === "Check stages") {
    dealCheckView(groups["Check stages"], stageOf); return;
  } else if (DTAB === "By month") {
    $("#dmonW").hidden = false;
    const months = [...new Set(rows.map(r => ymOf(r.DealDate)).filter(Boolean))].sort().reverse(); if (!months.includes(DMON)) DMON = months[0] || "all";
    $("#dmon").innerHTML = [...months.slice(0, 13).map(m => [m, ymLabel(m)]), ["all", "All"]].map(([k, l]) => `<button type="button" data-dm="${k}" class="${DMON === k ? "cur" : ""}">${esc(l)}</button>`).join("");
    document.querySelectorAll("[data-dm]").forEach(b => b.onclick = () => { DMON = b.dataset.dm; deals(false); });
    const shown = DMON === "all" ? rows : rows.filter(r => ymOf(r.DealDate) === DMON);
    $("#dL").innerHTML = shown.map(r => `<div class="item" data-dl="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Buyer || "")} · ${esc(r.AgentName || "")} · ${esc(R(r.Price))}</small><small>${esc(fmtD(r.DealDate))} · ${esc(finTxt(r))}${r.LoanAmount ? " · bond " + esc(R(r.LoanAmount)) : ""}${rateTxt(r) ? " · " + esc(rateTxt(r)) : ""}</small></div>${dPill(r.DealStatus)}</div>`).join("") || `<p class="audit">No deals for this month.</p>`;
    if (shown.length) { mx.hidden = false; mx.textContent = DMON === "all" ? "Download all deals in Ooba's layout (Excel)" : `Download ${ymLabel(DMON)} in Ooba's layout (Excel)`; mx.onclick = () => dealsXlsx(shown, DMON); }
  } else {
    const list = groups[DTAB].slice().sort((a, b) => DTAB === "Registered" ? String(b.x.done["14"] || "").localeCompare(a.x.done["14"] || "") : ((b.p.next || {}).late || 0) - ((a.p.next || {}).late || 0) || String(a.r.Title).localeCompare(b.r.Title));
    $("#dL").innerHTML = list.map(card).join("") || `<p class="audit">${{ Pending: "No deals waiting for bond approval or payment.", "In transfer": "No deals in transfer.", "Deeds Office": "Nothing lodged at the moment.", "Call list": "Nobody to phone: every question has had an answer within 2 working days.", Registered: "Nothing registered yet.", Cancelled: "No cancelled deals." }[DTAB]}</p>`;
  }
  document.querySelectorAll("[data-dl]").forEach(el => el.onclick = () => open(el.dataset.dl));
  if (!rows.length) dealSeedOffer();
  dealSheetOffer(rows);
  if (DROWS_ALL) dealFusionOffer(rows); // needs every deal loaded, or it would offer the history again
}

// Check stages: one tap per deal confirms where it really stands. Follow-ups and the call list only run for checked deals.
const fusionOnlyLodged = x => x.done && x.done["12"] && !x.done["14"] && (x.log || []).some(l => /Fusion.*Lodged/.test(l.what || "")) && !(x.log || []).some(l => l.by === "Email scan" && /Lodge/i.test(l.what || ""));
function dealCheckView(list, stageOf, search) {
  const L = list.slice().sort((a, b) => search ? String(b.r.DealDate || "").localeCompare(String(a.r.DealDate || "")) : String(a.r.DealDate || "9").localeCompare(String(b.r.DealDate || "9")));
  const undo = search ? [] : L.filter(o => fusionOnlyLodged(o.x));
  const why = o => { const x = o.x, last = (x.feed || []).filter(l => l.from !== "Transfer Progress sheet").pop(); return [x.imported ? "from the Transfer Progress sheet" : "", x.fusion ? `Fusion says ${x.fusion.state}` : "", last ? `last email ${shortD(last.at)}` : "no emails yet"].filter(Boolean).join(" · "); };
  const STG = [["Pending", "Pending"], ["In transfer", "In transfer"], ["In the Deeds Office", "Lodged"], ["On prep", "On prep"], ["Registered", "Registered"], ["Cancelled", "Cancelled"]];
  $("#dL").innerHTML = (undo.length ? `<div class="warnbox" style="margin-bottom:12px"><b>${undo.length} deal${undo.length === 1 ? " is" : "s are"} marked lodged only because Fusion said so.</b> Fusion is often out of date. <button class="btn wide" id="dUndo" style="margin-top:8px">Undo "Lodged" on ${undo.length === 1 ? "this deal" : "these " + undo.length + " deals"}</button></div>` : "")
    + (search ? `<p class="audit">${L.length ? `${L.length} deal${L.length === 1 ? "" : "s"} found (open deals and last year's closed ones). Tap the name to open a deal; tap a stage to correct it.` : "No deal matches. Try part of the street name or the buyer's surname."}</p>` : "")
    + (search ? "" : L.length ? `<p class="audit">Confirm where each deal really stands: one tap each. Oldest first. Until a deal is checked, the scan only files its emails and records feedback: no follow-up drafts and no call list for it.</p>` : `<p class="audit">Every deal has been checked.</p>`)
    + L.map(o => { const r = o.r, c0 = stageOf(o), cur = c0 === "In the Deeds Office" && (o.x.done || {})["13"] ? "On prep" : c0; return `<div class="item ro" data-ck="${r.ID}"><div style="flex:1;min-width:0"><b${search ? ` data-op="${r.ID}" style="cursor:pointer;text-decoration:underline"` : ""}>${esc(r.Title)}</b><small>Sold ${esc(fmtD(r.DealDate))} · ${esc(r.AgentName || "")}${search && r.Buyer ? " · " + esc(r.Buyer) : ""}</small><small class="dnow">Now: ${esc(cur)} · ${esc(why(o))}</small>
      <div class="tabs" style="margin-top:8px">${STG.map(([st, lab]) => `<button type="button" data-cs="${st}" class="${cur === st ? "cur" : ""}">${lab}</button>`).join("")}</div></div></div>`; }).join("");
  document.querySelectorAll("[data-op]").forEach(el => el.onclick = () => dealOpen(L.find(o => o.r.ID === +el.dataset.op).r));
  const u = $("#dUndo"); if (u) u.onclick = async () => { u.disabled = true; let n = 0;
    try { for (const o of undo) { const x = o.x; delete x.done["12"]; delete x.done["13"]; (x.log = x.log || []).push({ at: new Date().toISOString(), by: me.name, what: "Lodged undone: only Fusion said so" }); u.textContent = `Undoing ${++n}…`;
      await DB.update("Deals", o.r.ID, { DealData: JSON.stringify(x), ...(o.r.DealStatus === "Lodged" ? { DealStatus: "Instruction sent" } : {}) }); }
      toast("Done"); DROWS = null; deals(); } catch (e) { u.disabled = false; toast("Could not finish: " + e.message.slice(0, 100), 1); } };
  document.querySelectorAll("[data-ck] [data-cs]").forEach(b => b.onclick = async ev => { ev.stopPropagation();
    const o = L.find(z => z.r.ID === +b.closest("[data-ck]").dataset.ck), r = o.r, x = o.x, st = b.dataset.cs, today = DR.ymd(Date.now()), now = new Date().toISOString();
    let dt = today;
    if (st === "On prep" && x.done && x.done["12"]) dt = x.done["12"];
    else if (st === "Registered" || st === "In the Deeds Office" || st === "On prep") { dt = prompt(`${r.Title}: date ${st === "Registered" ? "registered" : "lodged"} (YYYY-MM-DD)`, (st === "Registered" ? x.done["14"] : x.done["12"]) || today); if (dt === null) return; dt = String(dt).trim(); if (!/^\d{4}-\d{2}-\d{2}$/.test(dt)) return toast("Use the form 2026-12-10", 1); }
    x.done = x.done || {}; const cash = r.Finance === "Cash", key = cash ? "3" : "2";
    const drop = ks => ks.forEach(k => delete x.done[k]);
    if (st !== "Cancelled") delete x.cancelled;
    if (st === "Pending") drop([key, "2b", "4", "8", "12", "13", "14"]);
    if (st === "In transfer") { if (!x.done[key]) x.done[key] = today; drop(["12", "13", "14"]); }
    if (st === "In the Deeds Office") { x.done["12"] = dt; drop(["13", "14"]); }
    if (st === "On prep") { x.done["12"] = dt; x.done["13"] = today; drop(["14"]); }
    if (st === "Registered") { if (!x.done["12"]) x.done["12"] = dt; x.done["14"] = dt; }
    if (st === "Cancelled") x.cancelled = { why: "Checked: cancelled", at: now, by: me.name };
    x.checked = { at: now, by: me.name, stage: st };
    (x.log = x.log || []).push({ at: now, by: me.name, what: `Stage checked: ${st}${dt !== today ? " (" + dt + ")" : ""}` });
    const p = DR.plan(dIn(r, x), Date.now());
    const fields = { DealData: JSON.stringify(x), Stage: p.stage, Progress: p.progress, NextStep: p.next ? p.next.t : "", NextDue: p.next ? p.next.due + "T12:00:00Z" : null,
      DealStatus: st === "Registered" ? "Registered" : st === "Cancelled" ? "Collapsed" : st === "In the Deeds Office" || st === "On prep" ? "Lodged" : "Instruction sent", ...(st === "Registered" ? { RegDate: dt + "T12:00:00Z" } : {}), ...(st === "Cancelled" || st === "Registered" ? {} : { CallList: "" }) };
    b.closest("[data-ck]").style.opacity = ".4";
    try { await DB.update("Deals", r.ID, fields); Object.assign(r, fields); const el = b.closest("[data-ck]");
      if (search) { el.style.opacity = ""; el.querySelectorAll("[data-cs]").forEach(z => z.classList.toggle("cur", z === b)); el.querySelector(".dnow").textContent = `Now: ${st} · checked just now`; toast(`${r.Title}: ${st}`); return; }
      el.remove(); toast(`${r.Title}: ${st}`); const tn = document.querySelector('[data-dt="Check stages"] .tn'); if (tn) tn.textContent = Math.max(0, +tn.textContent - 1); }
    catch (e) { b.closest("[data-ck]").style.opacity = ""; toast("Could not save: " + e.message.slice(0, 100), 1); } });
}

// news from the email scan that a person confirms before the register changes: a bond declined, a sale cancelled,
// or a stage a client (not the attorneys or the bank) said had happened
function dealConfirmView(list) {
  const items = list.flatMap(o => (o.x.confirm || []).map((c, i) => ({ o, c, i })).filter(z => !z.c.done)).sort((a, b) => String(b.c.at).localeCompare(String(a.c.at)));
  const what = c => c.kind === "declined" ? "Bond declined?" : c.kind === "cancel" ? "Sale cancelled?" : `${(DR.BY[c.k] || {}).t || "Step"} done?`;
  $("#dL").innerHTML = items.length ? `<p class="audit">The email scan read these but doesn't change the register on its own. Yes changes the deal; No leaves it as it is.</p>` + items.map(({ o, c, i }) => `<div class="item ro" data-cf="${o.r.ID}:${i}"><div style="flex:1;min-width:0">
      <b data-op="${o.r.ID}" style="cursor:pointer;text-decoration:underline">${esc(o.r.Title)}</b><small>${esc(o.r.AgentName || "")}${o.r.Buyer ? " · " + esc(o.r.Buyer) : ""}</small>
      <small><b>${esc(what(c))}</b> · ${esc(shortD(c.at))} · from ${esc(({ att: "the attorneys", orig: "the bond originator", bank: "the bank", client: "the client" })[c.from] || c.from || "")}</small><small>"${esc(c.subj || "")}"</small>
      <div class="tabs" style="margin-top:8px"><button type="button" data-yes>Yes</button><button type="button" data-no>No</button></div></div></div>`).join("") : `<p class="audit">Nothing to confirm.</p>`;
  document.querySelectorAll("[data-op]").forEach(el => el.onclick = () => dealOpen(list.find(o => o.r.ID === +el.dataset.op).r));
  document.querySelectorAll("[data-cf]").forEach(el => { const [id, i] = el.dataset.cf.split(":"), o = list.find(z => z.r.ID === +id), c = o.x.confirm[+i];
    const go = async yes => { const x = o.x, r = o.r, now = new Date().toISOString(), day = String(c.at || now).slice(0, 10); c.done = yes ? "yes" : "no"; c.by = me.name; c.on = now;
      const extra = {};
      if (yes && c.kind === "declined") { x.declined = day; (x.feed = x.feed || []).push({ at: c.at, c: "bond", t: "Bond declined (confirmed)", from: me.name }); }
      if (yes && c.kind === "cancel") { x.cancelled = { why: "Cancelled (confirmed from email)", at: now, by: me.name }; extra.DealStatus = "Collapsed"; extra.CallList = ""; }
      if (yes && c.kind === "step") { x.done = x.done || {}; x.done[c.k] = x.done[c.k] || day; if (c.k === "14") { extra.DealStatus = "Registered"; extra.RegDate = day + "T12:00:00Z"; } else if (c.k === "12" || c.k === "13") extra.DealStatus = "Lodged"; }
      (x.log = x.log || []).push({ at: now, by: me.name, what: `${what(c)} ${yes ? "Yes" : "No"} ("${String(c.subj || "").slice(0, 80)}")` });
      const p = DR.plan(dIn(r, x), Date.now());
      const fields = { DealData: JSON.stringify(x), Stage: x.cancelled ? "Cancelled" : p.stage, Progress: p.progress, NextStep: p.next ? p.next.t : "", NextDue: p.next ? p.next.due + "T12:00:00Z" : null, BondLine: String((lastOf(x, "bond") || {}).t || "").slice(0, 255), ...extra };
      el.style.opacity = ".4";
      try { await DB.update("Deals", r.ID, fields); Object.assign(r, fields); el.remove(); toast(`${r.Title}: ${yes ? "changed" : "left as it is"}`); const tn = document.querySelector('[data-dt="Please confirm"] .tn'); if (tn) tn.textContent = Math.max(0, +tn.textContent - 1); }
      catch (e) { el.style.opacity = ""; c.done = undefined; toast("Could not save: " + e.message.slice(0, 100), 1); } };
    el.querySelector("[data-yes]").onclick = () => go(true); el.querySelector("[data-no]").onclick = () => go(false); });
}

// the scan's list of emails it couldn't place (a file in the restricted vault folder)
const DMAIL = "/sites/vault/Sales/Property Register/5 Owners (restricted)/deals-mail.json";
async function dealMailState() {
  if (PREVIEW) return { unmatched: [] };
  try { return await sp(`/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(DMAIL)}')/$value`); } catch (e) { return { unmatched: [] }; }
}
async function dealAssign(u, to, rows) {
  if (!u || !to) return;
  try {
    if (to !== "x") { const r = rows.find(x => x.ID === +to), x = dData(r);
      x.conv = [...new Set([...(x.conv || []), u.conv])]; (x.feed = x.feed || []).push({ at: u.at, c: u.out ? "mine" : "att", t: u.subj, from: u.who });
      (x.log = x.log || []).push({ at: new Date().toISOString(), by: me.name, what: `Email "${u.subj.slice(0, 80)}" placed on this deal` });
      await DB.update("Deals", r.ID, { DealData: JSON.stringify(x) }); }
    const st = await dealMailState(); (st.unmatched || []).forEach(m => { if (m.id === u.id || (to !== "x" && m.conv === u.conv)) m.done = 1; });
    const dir = DMAIL.slice(0, DMAIL.lastIndexOf("/")), name = DMAIL.slice(DMAIL.lastIndexOf("/") + 1);
    await sp(`/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent(dir)}')/Files/add(url='${name}',overwrite=true)`, { body: new Blob([JSON.stringify(st)], { type: "application/json" }) });
    toast(to === "x" ? "Hidden" : "Placed on the deal"); DROWS = null; deals();
  } catch (e) { console.error(e); toast("Could not save: " + e.message.slice(0, 100), 1); }
}

// One-time start: the Transfer Progress sheet (every agent's deals, with their ticks and notes), matched to Rouxne's email
// for the OTP date, buyer and seller, the email threads and who the attorneys and originators are. The file lives in the restricted vault.
const SHEET_SEED = "/sites/vault/Sales/Property Register/5 Owners (restricted)/deals-sheet-seed.json";
async function dealSheetOffer(rows) {
  if (localStorage.getItem("sheetSeeded") || rows.some(r => dData(r).imported)) return;
  let s = null; try { s = await regFile(SHEET_SEED, "1"); } catch (e) { return; }
  const have = new Set(rows.map(r => dKey(r.Title)).filter(Boolean));
  const list = ((s && s.deals) || []).filter(d => d.status !== "Cancelled" && !(dKey(d.address) && have.has(dKey(d.address))));
  if (!list.length || view !== "deals") return;
  const box = $("#dseed2"); box.hidden = false;
  box.innerHTML = `<h2 style="font-size:20px">Load the Transfer Progress sheet</h2><p class="lead" style="margin:4px 0 12px">${list.length} deals from the sheet, with their ticks and notes, the OTP date, buyer and seller and the attorneys' and originators' email addresses from Rouxne's mail where found. Follow-ups start from today, so the first drafts come as steps fall due over the next days, not all at once. Check the finance on each deal (bond or cash): the sheet doesn't say.</p><button class="btn acc wide" id="dsheetGo">Load the ${list.length} deals</button>`;
  $("#dsheetGo").onclick = async () => {
    const b = $("#dsheetGo"); b.disabled = true; const today = DR.ymd(Date.now()), now = new Date().toISOString();
    try {
      let n = 0;
      for (const d of list) { b.textContent = `Loading ${++n} of ${list.length}…`;
        const mail = d.mail || {}, ct = mail.contacts || {}, af = /\b(wag|ontvang|betaling|koopsom|oordrag|ingedien|geregistreer)\b/i.test(d.note || "");
        const fin = (ct.orig || []).length || (ct.bank || []).length ? "Bond" : /\b(koopsom|purchase price|cash|kontant)\b/i.test(d.note || "") && !d.ticks["4"] ? "Cash" : "Bond";
        const done = {}; for (const [k, v] of Object.entries(d.ticks)) if (v) done[k] = k === "1" ? (mail.otp || today) : today;
        if (fin === "Bond" && (done["2"] || done["4"])) done["2b"] = today;
        const who = {}, last = {};
        for (const [c, p] of [["att", "att"], ["orig", "orig"], ["bank", "bank"], ["client", "client"]]) for (const a of ct[c] || []) { who[a] = p; last[a] = { at: (mail.last || today) + "T08:00:00Z", subj: mail.subject || "", lang: af ? "af" : "en", name: "" }; }
        const x = { imported: "Transfer Progress sheet", done, sub: {}, conds: {}, contacts: {}, conv: mail.conv || [], who, last, asks: [],
          feed: d.note ? [{ at: now, c: "att", t: d.note.replace(/\s+/g, " ").trim().slice(0, 220), from: "Transfer Progress sheet" }] : [], log: [{ at: now, by: me.name, what: "Loaded from the Transfer Progress sheet" }] };
        await DB.create("Deals", { Title: d.address, DealDate: dIso(mail.otp || today), AgentName: d.agents.map(a => a.name).join(" & "), AgentEmail: d.agents.map(a => a.email).join(";"), Buyer: mail.buyer || "", Seller: mail.seller || "",
          Finance: fin, DealStatus: d.ticks["14"] ? "Registered" : d.ticks["2"] || fin === "Cash" ? "Bond granted" : "Waiting for bond", RegDate: d.ticks["14"] ? dIso(today) : null, Comment: d.note || "", DealData: JSON.stringify(x) }); }
      localStorage.setItem("sheetSeeded", "1"); toast("The sheet's deals are in the register"); DTAB = "Pending"; deals();
    } catch (e) { console.error(e); b.disabled = false; b.textContent = "Try again (deals already loaded are skipped)"; toast("Could not load: " + e.message.slice(0, 100), 1); }
  };
}


// Fusion (C21's deal system): its deals list (2015 to now) and, for the open deals, the attorney, bond and documents.
// Read from the restricted vault folder. Open deals: the register's deals get Fusion's dates, prices, people and attorney;
// open Fusion deals the register doesn't have are added. Closed deals can be added as history for the overview.
let FUSF = null;
const FUSION = "/sites/vault/Sales/Property Register/5 Owners (restricted)/deals-fusion.json";
const fDate = s => { const m = String(s || "").match(/^(\d{4})\/(\d{2})\/(\d{2})$/); return m ? `${m[1]}-${m[2]}-${m[3]}` : ""; };
const fNames = s => String(s || "").split(/;\s*/).filter(Boolean).join(" & ");
async function dealFusionOffer(rows) {
  let F = FUSF; if (!F) try { F = FUSF = await sp(`/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(FUSION)}')/$value`); } catch (e) { return; }
  if (!F || !F.rows || view !== "deals") return;
  const byRef = new Map(F.rows.map(r => [r.Ref, r])), have = new Set(rows.map(r => (dData(r).fusion || {}).ref).filter(Boolean));
  const linked = rows.filter(r => !(dData(r).fusion || {}).ref && (F.match || {})[r.Title]);
  const OPEN = ["Pending", "Conclusive", "Lodged"], since = F.newSince || "2026-01-01";
  const addOpen = F.rows.filter(r => OPEN.includes(r.State) && !have.has(r.Ref) && !Object.values(F.match || {}).includes(r.Ref) && fDate(r.SaleDate) >= since);
  const hist = F.rows.filter(r => !OPEN.includes(r.State) && !have.has(r.Ref) && !Object.values(F.match || {}).includes(r.Ref));
  const updatable = rows.filter(r => { const f = dData(r).fusion; return f && f.ref && F.details && F.details[f.ref] && !f.detailed; });
  // copies of the same Fusion history deal (from an import that was started more than once): keep the first, the rest can go
  const seen = new Map(), dups = [];
  for (const r of rows.slice().sort((a, b) => a.ID - b.ID)) { const x = dData(r), ref = (x.fusion || {}).ref; if (!x.history || !ref) continue;
    // a property is often sold more than once: only the same Fusion sale (same ref, buyer, seller and sale date) counts as a copy
    const key = [ref, String(r.Buyer || "").toLowerCase(), String(r.Seller || "").toLowerCase(), dDate(r.DealDate)].join("|"); if (seen.has(key)) dups.push(r); else seen.set(key, r); }
  if (!linked.length && !addOpen.length && !hist.length && !updatable.length && !dups.length) return;
  const box = $("#dfus"); box.hidden = false;
  box.innerHTML = `<h2 style="font-size:20px">Bring in Fusion</h2><p class="lead" style="margin:4px 0 12px">Fusion has ${F.rows.length} deals from ${F.from || 2015}. ${linked.length + updatable.length ? `${linked.length || updatable.length} of the register's deals get Fusion's sale date, price, buyers, sellers${F.details ? ", attorney (with email), bond amount and originator" : ""}.` : ""} ${addOpen.length ? `${addOpen.length} open Fusion deals from ${since.slice(0, 4)} that the register doesn't have yet are added.` : ""} Fusion is not changed.</p>
    ${linked.length || addOpen.length || updatable.length ? `<button class="btn acc wide" id="dfusGo">Update ${linked.length + updatable.length} and add ${addOpen.length}</button>` : ""}
    ${dups.length ? `<p class="audit" style="margin-top:8px"><b>The register has ${dups.length} extra ${dups.length === 1 ? "copy" : "copies"} of history deals</b> (the history import ran more than once). Removing them keeps the first copy of each deal.</p><button class="btn wide" id="dfusDup" style="margin-top:4px">Remove ${dups.length} duplicate copies</button>` : ""}
    ${hist.length ? `<button class="btn wide" id="dfusHist" style="margin-top:8px">Add ${hist.length} closed deals as history (for the overview)</button>` : ""}
    <p class="audit" id="dfusNote" style="margin-top:8px"></p>`;
  const go = $("#dfusGo"); if (go) go.onclick = async () => {
    go.disabled = true; const now = new Date().toISOString(), today = DR.ymd(Date.now()); let n = 0, checks = [];
    try {
      for (const r of rows) {
        const x = dData(r), ref = (x.fusion || {}).ref || (F.match || {})[r.Title]; if (!ref || !byRef.has(ref)) continue;
        const f = byRef.get(ref), det = (F.details || {})[ref] || {}; if ((x.fusion || {}).detailed && !F.details) continue;
        go.textContent = `Updating ${++n}…`;
        x.fusion = { ref, id: f.DealId, state: f.State, file: f.AttorneyFile, agents: f.Agents, sellers: f.Sellers, buyers: f.Buyers, price: +f.Price || null, comm: +f.TotalComm || null, sale: fDate(f.SaleDate), detailed: !!det.id };
        x.done = x.done || {}; x.log = x.log || []; x.contacts = x.contacts || {}; x.who = x.who || {};
        const sale = fDate(f.SaleDate), fields = {};
        if (sale && (x.imported || !r.DealDate)) { fields.DealDate = dIso(sale); if (!x.done["1"] || x.done["1"] === today) x.done["1"] = sale; }
        if (!r.Buyer && f.Buyers) fields.Buyer = fNames(f.Buyers); if (!r.Seller && f.Sellers) fields.Seller = fNames(f.Sellers); if (!r.Price && +f.Price) fields.Price = +f.Price;
        if (det.id) {
          const bond = +det.bond || 0, cash = +det.cash || 0;
          if (bond > 0) { fields.Finance = "Bond"; if (!r.LoanAmount) fields.LoanAmount = bond; if (!r.Originator && det.originator) fields.Consultant = r.Consultant || det.originator; }
          else if (cash > 0) fields.Finance = "Cash";
          if (det.firm && !r.Conveyancer) fields.Conveyancer = det.firm;
          if (det.email && !x.contacts.transfer) { x.contacts.transfer = det.email.toLowerCase(); x.who[det.email.toLowerCase()] = "transfer"; }
          if (det.phone && det.email) { x.phone = x.phone || {}; x.phone[det.email.toLowerCase()] = x.phone[det.email.toLowerCase()] || det.phone.trim(); }
        }
        if ((f.State === "Registered" || f.State === "Paid") && !x.done["14"]) checks.push(`${r.Title}: Fusion says registered`);
        if (f.State === "Collapsed" && !x.cancelled) checks.push(`${r.Title}: Fusion says collapsed`);
        x.log.push({ at: now, by: me.name, what: `Fusion details brought in (${ref}, ${f.State})` });
        fields.DealData = JSON.stringify(x);
        await DB.update("Deals", r.ID, fields);
      }
      let a = 0;
      for (const f of addOpen) {
        go.textContent = `Adding ${++a} of ${addOpen.length}…`;
        const det = (F.details || {})[f.Ref] || {}, sale = fDate(f.SaleDate) || today, bond = +det.bond || 0;
        const x = { fusion: { ref: f.Ref, id: f.DealId, state: f.State, file: f.AttorneyFile, agents: f.Agents, price: +f.Price || null, comm: +f.TotalComm || null, sale, detailed: !!det.id }, done: { "1": sale },
          sub: {}, conds: {}, contacts: det.email ? { transfer: det.email.toLowerCase() } : {}, who: det.email ? { [det.email.toLowerCase()]: "transfer" } : {}, feed: [], asks: [], log: [{ at: now, by: me.name, what: `Added from Fusion (${f.Ref}, ${f.State})` }] };
        await DB.create("Deals", { Title: f.Property.split(",")[0].trim(), DealDate: dIso(sale), AgentName: fNames(f.Agents), AgentEmail: fNames(f.Agents).split(" & ").map(n => guessEmail(n)).filter(Boolean).join(";"), Buyer: fNames(f.Buyers), Seller: fNames(f.Sellers),
          Price: +f.Price || null, Finance: bond > 0 ? "Bond" : +det.cash > 0 ? "Cash" : "Bond", LoanAmount: bond || null, Conveyancer: det.firm || "", DealStatus: "Instruction sent", Comment: "", DealData: JSON.stringify(x) });
      }
      $("#dfusNote").innerHTML = checks.length ? `<b>Check these with Rouxne</b> (Fusion and the register disagree; nothing was cancelled):<br>${checks.map(esc).join("<br>")}` : "";
      toast("Fusion is in the register"); go.textContent = "Done"; DROWS = null; setTimeout(deals, checks.length ? 8000 : 500);
    } catch (e) { console.error(e); go.disabled = false; go.textContent = "Try again (finished ones are skipped)"; toast("Could not finish: " + e.message.slice(0, 100), 1); }
  };
  const db = $("#dfusDup"); if (db) db.onclick = async () => {
    if (!confirm(`Remove ${dups.length} duplicate history copies from the register? Only the extra copies go: the first copy of each deal stays. This can't be undone.`)) return;
    db.disabled = true; let k = 0, bad = 0;
    for (const r of dups) {
      for (let t = 0; t < 3; t++) { try { if (!PREVIEW) await sp(L("Deals") + `/items(${r.ID})`, { method: "POST", headers: { "X-HTTP-Method": "DELETE", "IF-MATCH": "*" } }); else DB.mem.Deals.splice(DB.mem.Deals.indexOf(r), 1); break; }
        catch (e) { if (t === 2) bad++; else await new Promise(z => setTimeout(z, 2000 * (t + 1))); } }
      if (++k % 10 === 0) db.textContent = `Removing ${k} of ${dups.length}…`;
    }
    toast(bad ? `Removed ${k - bad}; ${bad} could not be removed: press again` : `Removed ${k} duplicate copies`, !!bad); DROWS = null; deals();
  };
  const hb = $("#dfusHist"); if (hb) hb.onclick = async () => {
    if (!confirm(`Add ${hist.length} closed deals (registered and collapsed) as history? It takes about ${Math.ceil(hist.length / 200)} minutes; leave this page open.`)) return;
    hb.disabled = true; let k = 0, bad = 0; const now = new Date().toISOString();
    try {
      for (const f of hist) {
        if (++k % 10 === 0) hb.textContent = `Adding ${k} of ${hist.length}…${bad ? ` (${bad} to retry)` : ""}`;
        const reg = f.State === "Registered" || f.State === "Paid", sale = fDate(f.SaleDate);
        const item = { Title: f.Property.split(",")[0].trim(), DealDate: sale ? dIso(sale) : null, AgentName: fNames(f.Agents), Buyer: fNames(f.Buyers), Seller: fNames(f.Sellers), Price: +f.Price || null,
          DealStatus: reg ? "Registered" : "Collapsed", Stage: reg ? "Registered" : "Cancelled", Progress: reg ? 100 : 0,
          DealData: JSON.stringify({ history: 1, fusion: { ref: f.Ref, id: f.DealId, state: f.State, comm: +f.TotalComm || null, sale }, done: reg ? { "14": sale || "" } : {}, ...(reg ? {} : { cancelled: { why: "Collapsed (Fusion)", at: sale || now, by: "Fusion" } }), log: [{ at: now, by: me.name, what: "History from Fusion" }] }) };
        // a busy vault refuses now and then: wait and try again rather than stopping the whole import
        for (let t = 0; t < 4; t++) { try { await DB.create("Deals", item); break; } catch (e) { if (t === 3) bad++; else await new Promise(z => setTimeout(z, 3000 * (t + 1))); } }
      }
      toast(bad ? `History added; ${bad} could not be added: press the button again for those` : "History added", !!bad); DROWS = null; deals();
    } catch (e) { console.error(e); hb.disabled = false; hb.textContent = `Stopped at ${k}: try again`; toast("Could not finish: " + e.message.slice(0, 100), 1); }
  };
}

// One-time start: the November 2026 deals from Ooba's "Linking and Coding" sheet, already worked out from the office mail.
const SEED = "/sites/vault/Sales/Property Register/5 Owners (restricted)/deals-seed-2026-11.json";
async function dealSeedOffer() {
  let s = null; try { s = await regFile(SEED); } catch (e) { return; }
  const list = (s && s.deals) || []; if (!list.length || view !== "deals") return;
  const box = $("#dseed"); box.hidden = false;
  box.innerHTML = `<h2 style="font-size:20px">Add November's bond details</h2><p class="lead" style="margin:4px 0 12px">${list.length} deals from Ooba's linking and coding sheet, with the bond originator, bank or cash already worked out from the office mail. Deals already in the register get the finance added; the rest are added.</p><button class="btn acc wide" id="dseedGo">Load the ${list.length} deals</button>`;
  $("#dseedGo").onclick = async () => {
    const b = $("#dseedGo"); b.disabled = true;
    try {
      const rows = await dealRows(true), byKey = new Map(rows.map(r => [dKey(r.Title), r])), have = new Set(rows.map(r => String(r.LeadNo || "")));
      let n = 0;
      for (const d of list) { if (d.lead && have.has(String(d.lead))) continue; b.textContent = `Loading ${++n} of ${list.length}…`;
        const fin = { Finance: d.fin, Originator: d.orig || "", OriginatorRef: d.ref || "", Consultant: d.consultant || "", Bank: d.bank || "", LoanAmount: d.loan || null, LeadNo: String(d.lead || ""), Price: d.price || null };
        const ex = byKey.get(dKey(d.address));
        if (ex) { await DB.update("Deals", ex.ID, { ...fin, Buyer: ex.Buyer || d.buyer, Seller: ex.Seller || d.seller, Conveyancer: ex.Conveyancer || d.conv || "" }); continue; }
        await DB.create("Deals", { Title: d.address, DealDate: dIso(d.date), AgentName: d.agent, AgentEmail: d.agentEmail || guessEmail(d.agent), Buyer: d.buyer, Seller: d.seller, ...fin, Conveyancer: d.conv || "", DealStatus: d.status || "Instruction sent", Comment: d.comment || "",
          DealData: JSON.stringify({ done: { "1": d.date }, log: [{ at: new Date().toISOString(), by: me.name, what: "Loaded from Ooba's November 2026 linking and coding sheet" }] }) }); }
      toast("November's deals are in the register"); deals();
    } catch (e) { console.error(e); b.disabled = false; b.textContent = "Try again"; toast("Could not load: " + e.message.slice(0, 100), 1); }
  };
}

function dealBlank() {
  const last = (DROWS || []).find(r => r.PrimeRate);
  return { id: null, offerId: null, listingId: null, title: "", date: new Date().toISOString().slice(0, 10), lead: "", agent: "", agentEmail: "", agent2: "", buyer: "", seller: "", price: "", fin: "Bond",
    orig: "", consultant: "", ref: "", bank: "", loan: "", rtype: "Prime-linked", margin: "", prime: last ? String(last.PrimeRate) : (localStorage.getItem("prime") || ""), rate: "", grant: "", conv: "", status: "Instruction sent", reg: "", comment: "",
    x: { done: {}, sub: {}, conds: {}, contacts: {}, feed: [], log: [] } };
}
function dealOpen(r) {
  const v = dealBlank();
  if (r) { const em = String(r.AgentEmail || "").split(/[;,\s]+/).filter(Boolean);
    Object.assign(v, { id: r.ID, offerId: r.OfferId || null, listingId: r.ListingId || null, title: r.Title || "", date: dDate(r.DealDate), lead: r.LeadNo || "", agent: r.AgentName || "", agentEmail: em[0] || "", agent2: em.slice(1).join("; "), buyer: r.Buyer || "", seller: r.Seller || "",
      price: r.Price ? String(r.Price) : "", fin: r.Finance || "Bond", orig: r.Originator || "", consultant: r.Consultant || "", ref: r.OriginatorRef || "", bank: r.Bank || "", loan: r.LoanAmount ? String(r.LoanAmount) : "",
      rtype: r.RateType || "Prime-linked", margin: r.RateMargin == null ? "" : String(r.RateMargin), prime: r.PrimeRate ? String(r.PrimeRate) : v.prime, rate: r.RateValue ? String(r.RateValue) : "", grant: dDate(r.GrantDate), conv: r.Conveyancer || "",
      status: r.DealStatus || "Instruction sent", reg: dDate(r.RegDate), comment: r.Comment || "", x: dX2(r) }); }
  const c = v.x.contacts; v.ct = { transfer: c.transfer || "", bondatt: c.bondatt || "", orig: c.orig || "", cancel: c.cancel || "" };
  v.cd = { payDue: v.x.conds.payDue || "", bondDue: v.x.conds.bondDue || "", saleDue: v.x.conds.saleDue || "", occ: v.x.conds.occ || "", occRent: v.x.conds.occRent || "" };
  DL = { v, dirty: false, ftab: "all" }; dealForm();
}
// a deal the scan found in Rouxne's email that isn't in the register yet: the subject gives the property (and usually seller // buyer),
// the people she wrote to give the agent; every email with the same subject is linked to the new deal once it is saved
const mailCore = t => String(t || "").replace(/^\s*((re|fw|fwd|aw)\s*:\s*)+/i, "").replace(/\s+/g, " ").trim();
const tCase = t => String(t || "").toLowerCase().replace(/\b([a-z])/g, c => c.toUpperCase()).replace(/\b(Ptn|Erf|Re)\b/g, w => w === "Re" ? "RE" : w).replace(/\b(Jp|Jq|Kq|Kp|Iq)\b/g, w => w.toUpperCase());
function dealFromEmail(u, un) {
  if (!u) return;
  const core = mailCore(u.subj), parts = core.split("//").map(z => z.trim()).filter(Boolean), group = (un || [u]).filter(z => mailCore(z.subj) === core);
  const OTP = /^(offer to purchase|agreement of sale|otp|koopkontrak|aanbod om te koop)/i, body = OTP.test(parts[0] || "") ? parts.slice(1) : parts;
  dealOpen(null); const v = DL.v, x = v.x;
  const date = group.map(z => String(z.at || "").slice(0, 10)).filter(Boolean).sort()[0] || DR.ymd(Date.now());
  const emails = group.map(z => String(z.who || "")).join(" ").toLowerCase().match(/[a-z0-9._%+-]+@century21\.co\.za/g) || [];
  const ag = emails.find(e => !/^(alex\.conradie|rouxne|rustenburg|cathy|centaine|bernadette)/.test(e)) || "";
  Object.assign(v, { title: tCase(body[0] || core), date, seller: tCase(body[1] || ""), buyer: tCase(body[2] || ""), agentEmail: ag,
    agent: ag ? ag.split("@")[0].split(".").map(w => w[0].toUpperCase() + w.slice(1)).join(" ") : "",
    comment: `Added from Rouxne's email "${core}". Check the buyer and seller (the subject usually has seller // buyer), the price and the finance.` });
  x.conv = [...new Set(group.map(z => z.conv).filter(Boolean))];
  x.feed = group.map(z => ({ at: z.at, c: z.out ? "mine" : "att", t: z.subj, from: z.who })).sort((a, b) => String(a.at).localeCompare(String(b.at)));
  DL.fromMail = group.map(z => z.id); DL.dirty = true; dealForm(); window.scrollTo(0, 0);
  toast("Fill in the marked fields and save");
}
async function dealMailDone(ids) {
  const st = await dealMailState(); (st.unmatched || []).forEach(m => { if (ids.includes(m.id)) m.done = 1; });
  if (PREVIEW) return;
  const dir = DMAIL.slice(0, DMAIL.lastIndexOf("/")), name = DMAIL.slice(DMAIL.lastIndexOf("/") + 1);
  await sp(`/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent(dir)}')/Files/add(url='${name}',overwrite=true)`, { body: new Blob([JSON.stringify(st)], { type: "application/json" }) });
}
// an accepted OTP from the app: everything the agent captured on the offer comes across
function dealFromOffer(o) {
  const d = oData(o), v0 = d.v || {}, B = d.B || { type: "Individual", people: [{}] }; dealOpen(null); const v = DL.v;
  const sellers = v0.sjur ? v0.sjur.name : (v0.sellers || []).map(s => [s.first, s.sur].filter(Boolean).join(" ")).filter(Boolean).join(" & ");
  const broker = String(v0.broker || ""), orig = ORIGS.find(x => x && x.length > 3 && new RegExp(x.replace(/\s+/g, "\\s*"), "i").test(broker)) || (broker ? "Other" : "");
  const bank = DBANKS.find(x => x && new RegExp("\\b" + x + "\\b", "i").test(broker)) || "";
  Object.assign(v, { offerId: o.ID, listingId: o.ListingId || null, title: String(o.Title || "").split(" – ")[0], date: dDate(o.Modified), agent: o.AgentName || "", agentEmail: o.AgentEmail || "", buyer: bName(B), seller: sellers,
    price: String(num(v0.price) || o.OfferPrice || ""), fin: v0.fin || "Bond", loan: v0.fin === "Cash" ? "" : String(num(v0.bond) || ""), orig: orig === "Other" && bank ? "Bank direct" : orig, consultant: broker, bank,
    conv: [v0.conv, v0.convFirm].filter(Boolean).join(", "), status: v0.fin === "Cash" ? "Instruction sent" : "Waiting for bond" });
  v.x.done["1"] = DR.ymd(Date.now());
  DL.dirty = true; dealForm();
}
function dealForm() {
  const v = DL.v, x = v.x, bond = v.fin !== "Cash";
  view = "dealform"; $("#hSub").textContent = v.id ? "Deal" : "New deal"; document.querySelector(".navbar")?.remove();
  const p = DR.plan({ date: v.date, fin: v.fin, done: x.done, conds: Object.fromEntries(Object.entries(v.cd).filter(([, a]) => a)), asks: x.asks || [], cancelled: !!x.cancelled }, Date.now());
  const fieldOf = lbl => [...document.querySelectorAll("#app label.f")].find(l => l.textContent.trim().startsWith(lbl));
  const drawRate = () => { const e = $("#drate"); if (!e) return; const m = sn(v.margin), pr = sn(v.prime); e.textContent = v.rtype !== "Fixed" && m != null && pr ? `${marginTxt(m)} = ${(pr + m).toFixed(2)}% a year` : ""; };
  const opts = (list, cur) => cur && !list.includes(cur) ? [...list, cur] : list;
  const ch = () => { DL.dirty = true; };
  const openK = new Set(p.open.map(o => o.k)), dueOf = k => (p.open.find(o => o.k === k) || {});
  const ms = DR.M.filter(m => DR.applies(m, { fin: v.fin }));
  const mRow = m => { const d = x.done[m.k], o = dueOf(m.k), late = o.late > 0, subs = m.steps;
    return `<details class="ms ${d ? "done" : late ? "late" : openK.has(m.k) ? "open" : ""}"><summary><button type="button" class="tick" data-mk="${m.k}" aria-label="${d ? "Undo" : "Tick"} ${esc(m.t)}">${d ? "✓" : ""}</button><span class="mt"><b>${esc(m.k)}. ${esc(m.t)}</b>
      <small>${d ? "Done " + esc(shortD(d)) : o.due ? `Due ${esc(shortD(o.due))}${late ? ` · ${o.late} working day${o.late > 1 ? "s" : ""} late` : ""} · waiting on ${esc(DR.PARTY[m.party] || "")}` : "Not started"}</small></span></summary>
      <div class="subs">${subs.map(([sk, st]) => { const key = m.k + "." + sk, sd = x.sub[key]; return `<label class="sub"><input type="checkbox" data-sk="${key}" ${sd ? "checked" : ""}> ${esc(st)}${sd ? ` <small>${esc(shortD(sd))}</small>` : ""}</label>`; }).join("")}</div></details>`; };
  const feed = x.feed.slice().reverse().filter(l => DL.ftab === "all" ? l.c !== "mine" || true : l.c === DL.ftab);
  const lab = { bond: "Bond", att: "Attorneys", mine: "Rouxne", note: "Note", client: "Client" };
  const calls = x.calls || [], flags = (x.flags || []).filter(f => !f.ok);
  mount(() => `<div class="stack"><button class="btn wide" id="dfback">← Deals register</button>
    ${v.id ? `<div class="card"><h2 style="font-size:22px">${esc(v.title)}</h2><p class="lead" style="margin:2px 0 8px">${esc(v.agent)}${v.buyer ? " · " + esc(v.buyer) : ""}${v.seller ? " from " + esc(v.seller) : ""}</p>
      <div style="display:flex;gap:8px;align-items:center">${stagePill(x.cancelled ? "Cancelled" : p.stage)}<span class="pill">${p.progress}%</span></div>${pbar(p.progress)}
      ${p.next ? `<p class="${p.next.late > 0 ? "late" : ""}" style="margin:8px 0 0"><b>Next:</b> ${esc(p.next.t)} · due ${esc(shortD(p.next.due))}${p.next.late > 0 ? ` · ${p.next.late} working days late` : ""}</p>` : ""}
      ${flags.map(f => `<p class="err" style="margin:8px 0 0"><b>Check by phone:</b> ${esc(f.t)} <button class="btn" data-flok="${esc(f.at)}" style="padding:4px 10px">Checked</button></p>`).join("")}
      ${calls.length ? `<div class="warnbox"><b>Phone today</b>${calls.map(c => `<div>${esc(c.who)}${c.phone ? ` · <a href="tel:${esc(c.phone.replace(/\s/g, ""))}">${esc(c.phone)}</a>` : ""}: ${esc(c.what)}${c.n > 1 ? ` (${c.n} emails unanswered)` : ""}</div>`).join("")}</div>` : ""}</div>` : ""}
    ${v.id ? `<div class="card step"><h2>Milestones</h2><p class="lead">Tick a milestone when it's done; open it for the steps inside. The email scan ticks them too when an attorney or originator confirms.</p><div class="stack">${ms.map(mRow).join("")}</div></div>
    <div class="card step"><h2>Feedback</h2><nav class="tabs" id="ftab">${[["all", "All"], ["bond", "Bond"], ["att", "Attorneys"], ["mine", "Rouxne's emails"], ["note", "Notes"]].map(([k, l]) => `<button type="button" data-ft="${k}" class="${DL.ftab === k ? "cur" : ""}">${l}</button>`).join("")}</nav>
      <div class="stack" style="margin-top:10px">${feed.slice(0, 80).map(l => `<div class="fline ${esc(l.c)}"><small>${esc(shortD(l.at))} · ${esc(lab[l.c] || l.c)}${l.from && l.c !== "mine" ? " · " + esc(l.from) : ""}</small><div>${esc(l.t)}</div></div>`).join("") || `<p class="audit">Nothing yet. The email scan adds a line for every email about this deal.</p>`}</div>
      ${F(DL, "fnote", "Add a note (shows on the agent's My deals)", { area: 1, full: 1 })}<button class="btn wide" id="dfn" style="margin-top:8px">Add the note</button></div>` : ""}
    <div class="card step"><h2>${v.id ? "Deal details" : v.offerId ? "Add the accepted OTP to the register" : "Add a deal"}</h2>
      ${!v.id ? (v.offerId ? `<p class="lead">Filled in from the offer in the app. Check it, add the lead number, and save once the OTP has gone to the conveyancer.</p>` : `<p class="lead">For deals that came in by email. The OTP date is the date the seller signed.</p>`) : ""}
      <div class="grid">${F(v, "title", "Property", { full: 1, req: 1, ph: "e.g. 18 Hebe Avenue, Geelhoutpark" })}${F(v, "date", "OTP date (accepted)", { type: "date", req: 1 })}${F(v, "lead", "Lead / deal number", { ph: "e.g. 487966" })}
      ${F(v, "agent", "Selling agent", { req: 1, change: el => { if (!v.agentEmail || v.agentEmail === guessEmail(v._agentWas)) { v.agentEmail = guessEmail(el.value); const ae = fieldOf("Agent's email"); const i = ae && ae.querySelector("input"); if (i) i.value = v.agentEmail; } v._agentWas = el.value; } })}${F(v, "agentEmail", "Agent's email", { type: "email", req: 1 })}
      ${F(v, "agent2", "Other agents on the deal (emails)", { h: "they see it under My deals too", ph: "name.surname@century21.co.za" })}
      ${F(v, "buyer", "Buyer", { req: 1 })}${F(v, "seller", "Seller")}${F(v, "price", "Selling price (R)", { num: 1, req: 1 })}${F(v, "conv", "Transferring attorneys")}</div></div>
    <div class="card step"><h2>Dates in the OTP</h2><p class="lead">The register warns 3 working days before each one if the condition isn't met yet.</p><div class="grid">
      ${F(v.cd, "bondDue", "Bond to be approved by", { type: "date" })}${F(v.cd, "payDue", "Deposit or purchase price due", { type: "date" })}${F(v.cd, "saleDue", "Subject to the sale of the buyer's property by", { type: "date", h: "leave empty if not" })}
      ${F(v.cd, "occ", "Occupation date", { type: "date" })}${F(v.cd, "occRent", "Occupational rent (R a month)", { num: 1 })}</div></div>
    <div class="card step"><h2>Who to write to</h2><p class="lead">Follow-up drafts go to these addresses. The scan fills them in from Rouxne's email; change one if it's wrong.</p><div class="grid">
      ${F(v.ct, "transfer", "Transferring attorneys", { type: "email" })}${bond ? F(v.ct, "orig", "Bond originator or bank", { type: "email" }) + F(v.ct, "bondatt", "Bond attorneys", { type: "email" }) : ""}${F(v.ct, "cancel", "Cancellation attorneys (seller's bond)", { type: "email" })}</div></div>
    <div class="card step"><h2>Finance</h2><div class="grid">${F(v, "fin", "How is the buyer paying?", { opts: FINS, change: () => { ch(); dealForm(); } })}
      ${bond ? F(v, "orig", "Bond originator", { opts: opts(ORIGS, v.orig), h: "Bank direct if the buyer went to the bank themselves" }) + F(v, "consultant", "Consultant", { ph: "e.g. Stephan Smit" }) + F(v, "ref", "Originator's reference", { ph: "e.g. Ooba 2471802" })
        + F(v, "bank", "Bank that granted the bond", { opts: opts(DBANKS, v.bank) }) + F(v, "loan", "Loan amount (R)", { num: 1 }) + F(v, "grant", "Grant date", { type: "date" }) : ""}</div>
      ${bond ? `<h3 style="margin:16px 0 8px">Interest rate on the grant</h3><div class="grid">${F(v, "rtype", "Rate type", { opts: ["Prime-linked", "Fixed"], change: () => { ch(); dealForm(); } })}
        ${v.rtype === "Fixed" ? F(v, "rate", "Fixed rate (%)", { h: "as on the grant" }) : F(v, "margin", "Below or above prime (%)", { h: "e.g. -0.5 for prime less 0.5%; 0 for prime", on: () => drawRate() }) + F(v, "prime", "Prime on the grant date (%)", { on: () => drawRate() })}</div><p class="audit" id="drate" style="margin-top:8px"></p>` : ""}
      ${F(v, "comment", "Notes for the office", { area: 1, full: 1 })}
      <button class="btn acc wide big" id="dsave" style="margin-top:14px">${v.id ? "Save the deal" : "Add to the register"}</button></div>
    ${v.id ? `<div class="card step"><h2>Update for the agent</h2><p class="lead">A short progress note for ${esc(v.agent || "the agent")}. It is emailed to them and kept on the deal.</p>
      ${F(DL, "note", "Progress update", { area: 1, full: 1 })}<button class="btn pri wide" id="dnote" style="margin-top:10px">Send to the agent</button></div>
    <div class="card step"><h2>${x.cancelled ? "Cancelled" : "Deal fell through?"}</h2>${x.cancelled ? `<p>${esc(x.cancelled.why || "")} · ${esc(shortD(x.cancelled.at))} · ${esc(x.cancelled.by || "")}</p><button class="btn wide" id="dundo">Open the deal again</button>`
      : `<p class="lead">Bond declined, buyer withdrew, a condition not met: the deal leaves the register with the reason, and no more follow-ups go out.</p>${F(DL, "why", "Why?", { opts: ["", "Bond declined", "Buyer withdrew", "Seller withdrew", "Condition not met (sale of buyer's property)", "Other"] })}<button class="btn wide" id="dcan" style="margin-top:8px">Cancel the deal</button>`}</div>
    <div class="card step"><h2>History</h2><div class="stack">${(x.log || []).slice().reverse().slice(0, 60).map(l => `<div class="item ro"><div><b>${esc(l.what)}</b><small>${esc(new Date(l.at).toLocaleString("en-ZA", { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" }))} · ${esc(l.by || "")}${l.sent ? " · emailed to " + esc(l.sent) : ""}</small></div></div>`).join("") || `<p class="audit">Nothing yet.</p>`}</div></div>` : ""}</div>`);
  bind();
  document.querySelectorAll("#app input,#app select,#app textarea").forEach(el => el.addEventListener("input", ch));
  drawRate();
  $("#dfback").onclick = () => { if (DL.dirty && !confirm("Leave without saving the changes?")) return; DROWS = null; deals(); };
  $("#dsave").onclick = () => dealSave();
  document.querySelectorAll("[data-mk]").forEach(b => b.onclick = e => { e.preventDefault(); e.stopPropagation(); const k = b.dataset.mk;
    if (x.done[k]) { if (!confirm(`Undo "${DR.BY[k].t}"?`)) return; delete x.done[k]; dealSave(`${DR.BY[k].t}: not done after all`); }
    else { const d = prompt(`${DR.BY[k].t}: done on which date? (YYYY-MM-DD)`, DR.ymd(Date.now())); if (!d || !/^\d{4}-\d{2}-\d{2}$/.test(d)) return; x.done[k] = d; DR.BY[k].steps.forEach(([sk]) => { x.sub[k + "." + sk] = x.sub[k + "." + sk] || d; }); dealSave(`${DR.BY[k].t}: done`); } });
  document.querySelectorAll("[data-sk]").forEach(c => c.onchange = () => { const k = c.dataset.sk; if (c.checked) x.sub[k] = DR.ymd(Date.now()); else delete x.sub[k]; ch(); });
  document.querySelectorAll("[data-ft]").forEach(b => b.onclick = () => { DL.ftab = b.dataset.ft; dealForm(); });
  document.querySelectorAll("[data-flok]").forEach(b => b.onclick = () => { const f = (x.flags || []).find(f => f.at === b.dataset.flok); if (f) { f.ok = new Date().toISOString(); f.by = me.name; } dealSave("Banking details checked by phone"); });
  const fn = $("#dfn"); if (fn) fn.onclick = () => { const t = String(DL.fnote || "").trim(); if (!t) return toast("Type the note first", 1); x.feed.push({ at: new Date().toISOString(), c: "note", t, from: me.name }); DL.fnote = ""; dealSave("Note added"); };
  const nb = $("#dnote"); if (nb) nb.onclick = dealNote;
  const cb = $("#dcan"); if (cb) cb.onclick = () => { if (!DL.why) return toast("Pick why first", 1); if (!confirm("Cancel this deal? No more follow-ups will go out.")) return; x.cancelled = { why: DL.why, at: new Date().toISOString(), by: me.name }; v.status = "Collapsed"; dealSave(`Deal cancelled: ${DL.why}`); };
  const ub = $("#dundo"); if (ub) ub.onclick = () => { delete x.cancelled; v.status = "Instruction sent"; dealSave("Deal opened again"); };
  if (!canEditDeals()) { // view only for other admins
    document.querySelectorAll("#app input,#app select,#app textarea,[data-mk],[data-flok]").forEach(el => el.disabled = true);
    ["#dsave", "#dfn", "#dnote", "#dcan", "#dundo"].forEach(id => { const b = $(id); if (b) b.hidden = true; });
    const top = document.querySelector("#app .card"); if (top) top.insertAdjacentHTML("beforeend", `<p class="audit" style="margin-top:8px">View only. Deals are updated by Alex and the Sales Administrator.</p>`);
  }
}
async function dealSave(logWhat, sent) {
  const v = DL.v;
  if (!v.id && markMissing()) return toast("Fill in the marked fields first", 1); // a deal loaded from the sheet may not have its price yet: ticking a step must still save
  if (!navigator.onLine) return toast("No signal. Save when you're online.", 1);
  const bond = v.fin !== "Cash", m = bond && v.rtype !== "Fixed" ? sn(v.margin) : null, pr = bond && v.rtype !== "Fixed" ? sn(v.prime) : null;
  const rate = bond ? (v.rtype === "Fixed" ? sn(v.rate) : m != null && pr ? Math.round((pr + m) * 100) / 100 : null) : null;
  if (pr) localStorage.setItem("prime", String(pr));
  const was = (DROWS || []).find(r => r.ID === v.id) || {};
  const what = logWhat || (!v.id ? (v.offerId ? "Added from the accepted OTP in the app" : "Added to the register") : was.DealStatus !== v.status ? `Status: ${v.status}` : "Deal details updated");
  // the email scan may have written to this deal since it was opened: start from the vault's copy and put the office's changes on top
  let x = v.x; if (v.id && !PREVIEW) try { const cur = (await DB.query("Deals", `$select=ID,DealData&$filter=ID eq ${v.id}`))[0]; if (cur) { const fresh = dX2(cur), mine = new Set(x.feed.map(l => l.at + l.t));
    x = { ...fresh, done: x.done, sub: x.sub, cancelled: x.cancelled, flags: x.flags || fresh.flags, feed: [...fresh.feed, ...x.feed.filter(l => !fresh.feed.some(f => f.at + f.t === l.at + l.t) && mine.has(l.at + l.t))].sort((a, b) => String(a.at).localeCompare(b.at)), log: fresh.log.length >= x.log.length ? fresh.log : x.log }; } } catch (e) { console.warn("fresh deal", e); }
  if (!x.done["1"] && v.date) x.done["1"] = v.date;
  if (!v.id && !x.checked) x.checked = { at: new Date().toISOString(), by: me.name, stage: "new deal" }; // a deal captured now is current: no stage check needed
  x.conds = Object.fromEntries(Object.entries(v.cd).filter(([, a]) => String(a).trim()));
  x.contacts = Object.fromEntries(Object.entries(v.ct).map(([k, a]) => [k, String(a).trim().toLowerCase()]).filter(([, a]) => a));
  for (const [k, a] of Object.entries(x.contacts)) { x.who = x.who || {}; x.who[a] = k === "orig" ? "orig" : k; }
  x.log = [...(x.log || []), { at: new Date().toISOString(), by: me.name, what, ...(sent ? { sent } : {}) }];
  const p = DR.plan({ date: v.date, fin: v.fin, done: x.done, conds: x.conds, asks: x.asks || [], cancelled: !!x.cancelled }, Date.now());
  if (p.stage === "Registered") { v.status = "Registered"; v.reg = v.reg || x.done["14"]; }
  const agents = [v.agentEmail, ...String(v.agent2 || "").split(/[;,\s]+/)].map(a => a.trim().toLowerCase()).filter((a, i, l) => a && l.indexOf(a) === i);
  const f = { Title: v.title.trim(), DealDate: dIso(v.date), LeadNo: v.lead.trim(), ListingId: v.listingId || null, OfferId: v.offerId || null, AgentName: v.agent.trim(), AgentEmail: agents.join(";"), Buyer: v.buyer.trim(), Seller: v.seller.trim(),
    Price: num(v.price) || null, Finance: v.fin, Originator: bond ? v.orig : "", Consultant: bond ? v.consultant : "", OriginatorRef: bond ? v.ref : "", Bank: bond ? v.bank : "", LoanAmount: bond ? num(v.loan) || null : null,
    RateType: bond ? v.rtype : "", RateMargin: m, PrimeRate: pr, RateValue: rate, GrantDate: bond ? dIso(v.grant) : null, Conveyancer: v.conv, DealStatus: v.status, RegDate: dIso(v.reg), Comment: v.comment,
    Stage: x.cancelled ? "Cancelled" : p.stage, Progress: p.progress, NextStep: p.next ? p.next.t : "", NextDue: p.next ? dIso(p.next.due) : null,
    BondLine: (lastOf(x, "bond") || {}).t || "", AttLine: (lastOf(x, "att") || {}).t || "", DealData: JSON.stringify(x) };
  for (const k of ["BondLine", "AttLine", "NextStep"]) f[k] = String(f[k]).slice(0, 255);
  const b = $("#dsave"); if (b) b.disabled = true;
  try {
    if (v.id) await DB.update("Deals", v.id, f); else { const r = await DB.create("Deals", f); v.id = r.ID || r.Id; if (DL.fromMail) { try { await dealMailDone(DL.fromMail); DMST = null; } catch (e) { console.warn("unmatched list", e); } DL.fromMail = null; } }
    DL.dirty = false; DROWS = null; await dealRows(true).catch(() => {}); toast("Saved"); const ft = DL.ftab; dealOpen((DROWS || []).find(r => r.ID === v.id) || { ID: v.id, ...f }); DL.ftab = ft || "all";
  } catch (e) { console.error(e); if (b) b.disabled = false; x.log.pop(); toast("Could not save: " + e.message.slice(0, 100), 1); }
}
async function dealNote() {
  const v = DL.v, t = String(DL.note || "").trim();
  if (!t) return toast("Type the update first", 1);
  if (!navigator.onLine) return toast("No signal. Send when you're online.", 1);
  // pilot: only the pilot agents get app emails (the others don't know about the app yet); the note is kept either way
  const to = (v.agentEmail || "").toLowerCase(), pilotOk = !C.pilot || Object.values(C.pilotAgents || {}).flat().map(x => x.toLowerCase()).includes(to);
  const send = to && pilotOk;
  try {
    if (send) await DB.create("Outbox", { Title: `Deal update: ${v.title}`, Kind: "Deal progress", ListingId: v.listingId || null, To: to, Cc: [me.email, C.team.office, "alex.conradie@century21.co.za"].filter((a, i, l) => a && l.indexOf(a) === i).join(";"), ReplyTo: [me.email, C.team.sales].filter((x, i, a) => x && a.indexOf(x) === i).join(";"),
      Body: mailWrap(`Hi ${esc((v.agent || "").split(" ")[0])},<br><br>${esc(t).replace(/\n/g, "<br>")}`, [["Property", v.title], ["Buyer", v.buyer], ["Where the deal is", v.x.cancelled ? "Cancelled" : DR.plan({ date: v.date, fin: v.fin, done: v.x.done }, Date.now()).stage], ["Finance", v.fin === "Cash" ? "Cash" : [v.orig, v.bank, num(v.loan) ? R(num(v.loan)) : ""].filter(Boolean).join(" · ")]]) });
    v.x.feed.push({ at: new Date().toISOString(), c: "note", t, from: me.name }); DL.note = "";
    await dealSave(t + (send ? "" : to && !pilotOk ? " (kept on the deal; not emailed during the pilot)" : " (kept on the deal; no agent email)"), send ? (v.agent || to) : "");
    toast(send ? "Sent to the agent" : "Kept on the deal");
  } catch (e) { console.error(e); toast("Could not send: " + e.message.slice(0, 100), 1); }
}

/* ---- My deals: each agent's own deals, with the latest Bond and Attorney feedback in one line each ---- */
let MYD = null;
async function myDeals() {
  view = "mydeals"; cardBack = myDeals; $("#hSub").textContent = "My deals"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack"><button class="btn wide" id="mdhome">← Home</button><div class="card"><h2 style="font-size:22px">My deals</h2><p class="lead" style="margin:4px 0 12px">Your sales from the OTP to registration. The newest bond and attorney news is at the top of each deal; tap it for the full history.</p><div class="stack" id="mdL"><p class="audit">Loading…</p></div></div></div>`);
  $("#mdhome").onclick = home;
  try {
    if (PREVIEW) MYD = { deals: DB.mem.Deals.map(r => { const { x, p } = dPlan(r); return { id: r.ID, title: r.Title, buyer: r.Buyer, stage: p.stage, progress: p.progress, next: p.next, done: x.done, open: p.open.map(o => o.k), bond: lastOf(x, "bond"), att: lastOf(x, "att"), feed: x.feed.filter(l => l.c !== "mine"), fin: r.Finance }; }) };
    else if (VA) MYD = { deals: await vaDeals() };
    else { if (!C.applyApi) throw new Error("not set up"); const r = await fetch(C.applyApi + "/api/deals/mine", { headers: { Authorization: "Bearer " + await token() } }); const j = await r.json(); if (!r.ok) throw new Error(j.error || r.status); MYD = j; }
  } catch (e) { $("#mdL").innerHTML = `<p class="err">Could not load your deals: ${esc(String(e.message || e).slice(0, 140))}</p>`; return; }
  if (view !== "mydeals") return;
  const L = MYD.deals || [];
  $("#mdL").innerHTML = L.map(d => `<div class="item deal" data-md="${d.id}"><div style="flex:1;min-width:0"><b>${esc(d.title)}</b><small>${stagePill(d.stage)}${d.buyer ? " " + esc(d.buyer) : ""}</small>${pbar(d.progress)}
    ${feedLine(d.bond, "Bond")}${feedLine(d.att, "Attorneys")}${d.next && d.stage !== "Registered" ? `<small>Next: ${esc(d.next.t)}</small>` : ""}</div><span class="pill">${d.progress}%</span></div>`).join("") || `<p class="audit">No deals yet. A deal shows here once the office has added it to the deals register.</p>`;
  document.querySelectorAll("[data-md]").forEach(el => el.onclick = () => myDeal(L.find(d => d.id === +el.dataset.md)));
}
function myDeal(d) {
  view = "mydeal"; $("#hSub").textContent = "My deals";
  const lab = { bond: "Bond", att: "Attorneys", note: "Office", client: "Client" };
  const ms = DR.M.filter(m => DR.applies(m, { fin: d.fin }));
  mount(`<div class="stack"><button class="btn wide" id="mdback">← My deals</button>
    <div class="card"><h2 style="font-size:22px">${esc(d.title)}</h2><div style="display:flex;gap:8px;align-items:center;margin-top:6px">${stagePill(d.stage)}<span class="pill">${d.progress}%</span></div>${pbar(d.progress)}
      ${feedLine(d.bond, "Bond")}${feedLine(d.att, "Attorneys")}</div>
    <div class="card"><h2 style="font-size:20px">Where it stands</h2><div class="stack" style="margin-top:8px">${ms.map(m => `<div class="ms ${d.done[m.k] ? "done" : d.open.includes(m.k) ? "open" : ""}"><span class="tick">${d.done[m.k] ? "✓" : ""}</span><span class="mt"><b>${esc(m.t)}</b><small>${d.done[m.k] ? "Done " + esc(shortD(d.done[m.k])) : d.open.includes(m.k) ? "In progress" : ""}</small></span></div>`).join("")}</div></div>
    <div class="card"><h2 style="font-size:20px">Full history</h2><div class="stack" style="margin-top:8px">${(d.feed || []).slice().reverse().map(l => `<div class="fline ${esc(l.c)}"><small>${esc(shortD(l.at))} · ${esc(lab[l.c] || "")}</small><div>${esc(l.t)}</div></div>`).join("") || `<p class="audit">No feedback yet.</p>`}</div>
      <p class="audit" style="margin-top:12px">Questions about this deal: ${esc(C.team.sales)}</p></div></div>`);
  $("#mdback").onclick = myDeals;
}

/* ---- Agents: the roster, who may sign in, and "View as agent" (Alex, 14 Dec 2026) ----
   AgentProfiles list = the roster (name, email, PPRA, team, access). Access: Paused (can't use the app), Pilot (test group), Open.
   Admins are never blocked. While config pilot is on, nobody but admins and Pilot agents gets in. */
const ACCESS = ["Paused", "Pilot", "Open"], TEAMS = ["Sales", "Rentals", "Commercial", "Sales and rentals"];
async function agentFields() {
  const V = { "Content-Type": "application/json;odata=verbose", Accept: "application/json;odata=nometadata" };
  const hv = new Set((await sp(L("AgentProfiles") + "/fields?$select=InternalName")).value.map(f => f.InternalName));
  for (const [n, xml] of [["Team", `<Field Type="Text" DisplayName="Team" />`], ["Access", `<Field Type="Text" DisplayName="Access" Indexed="TRUE" />`]])
    if (!hv.has(n)) await sp(L("AgentProfiles") + "/fields/createfieldasxml", { body: { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: xml, Options: 0 } }, headers: V });
}
async function roster() {
  if (PREVIEW) return DB.mem.AgentProfiles;
  try { return await DB.query("AgentProfiles", "$select=ID,Title,Email,PPRA,Team,Access&$orderby=Title&$top=1000"); }
  catch (e) { await agentFields(); return DB.query("AgentProfiles", "$select=ID,Title,Email,PPRA,Team,Access&$orderby=Title&$top=1000"); }
}
const isStaff = em => Object.values(C.team || {}).includes(em) || /^alex(\.conradie)?@|^rustenburg@|admin@/i.test(em);
async function accessOk() {
  const key = "access:" + me.email;
  let ok = null;
  try { const r = await DB.query("AgentProfiles", `$select=ID,Access&$filter=Email eq '${me.email}'&$top=1`); const a = (r[0] && r[0].Access) || "Paused"; ok = a === "Open" || (a === "Pilot"); if (C.pilot && a !== "Pilot") ok = false; localStorage.setItem(key, ok ? "1" : "0"); }
  catch (e) { const c = localStorage.getItem(key); ok = c === null ? null : c === "1"; }
  if (ok) return true;
  $("#app").innerHTML = `<div class="card"><h2>Not open yet</h2><p class="lead">${ok === null ? "The app couldn't check your access. Check your signal and try again." : "The CENTURY 21 Rustenburg office app isn't open for you yet. The office will let you know when it is."}</p>
    <div class="newrow"><button class="btn pri" onclick="location.reload()">Try again</button>${pca ? `<button class="btn" id="out2">Sign out</button>` : ""}</div></div>`;
  const o = $("#out2"); if (o) o.onclick = () => pca.logoutRedirect();
  return false;
}
// My deals while viewing as an agent: read the register directly, shaped like the office service's answer
async function vaDeals() {
  const rows = await DB.query("Deals", `$select=${DFIELDS}&$orderby=DealDate desc&$top=5000`), today = DR.ymd(Date.now()), out = [];
  for (const r of rows) {
    const ag = String(r.AgentEmail || "").toLowerCase().split(/[;,\s]+/).filter(Boolean); if (!ag.includes(me.email)) continue;
    const { x, p } = dPlan(r); if (x.history) continue;
    if (p.stage === "Registered" && r.RegDate && DR.wdBetween(String(r.RegDate).slice(0, 10), today) > 30) continue;
    const last = c => (x.feed || []).filter(l => l.c === c).slice(-1)[0] || null;
    out.push({ id: r.ID, title: r.Title, buyer: r.Buyer || "", fin: r.Finance || "", stage: x.cancelled ? "Cancelled" : p.stage, progress: p.progress,
      next: p.next ? { t: p.next.t, due: p.next.due, late: p.next.late } : null, done: x.done || {}, open: p.open.map(o => o.k), bond: last("bond"), att: last("att"),
      feed: (x.feed || []).filter(l => ["bond", "att", "note"].includes(l.c)).slice(-60) });
  }
  return out.sort((a, b) => (a.stage === "Registered") - (b.stage === "Registered") || String(a.title).localeCompare(String(b.title)));
}
async function findAgents() {
  const seen = new Map(), add = (name, em) => { for (const e of String(em || "").toLowerCase().split(/[;,\s]+/).filter(x => /@/.test(x))) if (!seen.has(e)) seen.set(e, String(name || "").split(/[;,]/)[0].trim() || e.split("@")[0]); };
  for (const [list, q] of [["Listings", "$select=AgentName,AgentEmail&$top=5000"], ["Deals", "$select=AgentName,AgentEmail&$top=5000"], ["Buyers", "$select=AgentName,AgentEmail&$top=5000"], ["Tenants", "$select=AgentName,AgentEmail&$top=5000"]])
    try { for (const r of await DB.query(list, q)) add(r.AgentName, r.AgentEmail); } catch (e) { console.warn(list, e); }
  for (const em of [...(C.pilotAgents?.sales || []), ...(C.pilotAgents?.rentals || [])]) if (!seen.has(em)) seen.set(em, em.split("@")[0].split(".").map(w => w[0].toUpperCase() + w.slice(1)).join(" "));
  return seen;
}
async function agentsPage() {
  view = "agents"; cardBack = agentsPage; $("#hSub").textContent = "Agents"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${adminTabs("agents")}<button class="btn wide" id="aghome">← Home</button>
    <div class="card"><h2 style="font-size:22px">Agents</h2><p class="lead" style="margin:4px 0 12px">Everyone who sells or lets for the office. <b>Access</b>: Paused can't open the app, Pilot is the test group, Open is everyone once the app goes live${C.pilot ? " (while the pilot runs, only Pilot agents get in)" : ""}. <b>View as</b> shows the app exactly as that agent sees it; nothing is sent to them.</p>
      <div class="newrow"><button class="btn acc" id="agFind">Find agents in listings, deals and buyers</button><button class="btn" id="agNew">+ Add an agent</button></div>
      <input id="agQ" type="search" placeholder="Search a name or email" style="margin-top:12px"></div>
    <div class="card"><div class="stack" id="agL"><p class="audit">Loading…</p></div></div></div>`);
  bindTabs(); $("#aghome").onclick = home;
  let rows = [];
  const draw = () => {
    const q = ($("#agQ").value || "").toLowerCase().trim(), L = rows.filter(r => !q || (r.Title + " " + r.Email).toLowerCase().includes(q));
    const cnt = a => rows.filter(r => (r.Access || "Paused") === a).length;
    $("#agL").innerHTML = `<p class="audit">${rows.length} agents · ${cnt("Open")} open · ${cnt("Pilot")} pilot · ${cnt("Paused")} paused</p>` + L.map(r => `<div class="item" style="flex-wrap:wrap;gap:8px" data-ag="${r.ID}">
      <div style="flex:1;min-width:180px"><b>${esc(r.Title || "")}</b><small>${esc(r.Email || "")}${r.Team ? " · " + esc(r.Team) : ""}</small></div>
      <label class="f" style="width:110px;margin:0">PPRA<input data-f="PPRA" value="${esc(r.PPRA || "")}" inputmode="numeric"></label>
      <label class="f" style="width:150px;margin:0">Team<select data-f="Team">${["", ...TEAMS].map(t => `<option ${t === (r.Team || "") ? "selected" : ""}>${t}</option>`).join("")}</select></label>
      <label class="f" style="width:110px;margin:0">Access<select data-f="Access">${ACCESS.map(t => `<option ${t === (r.Access || "Paused") ? "selected" : ""}>${t}</option>`).join("")}</select></label>
      <button class="btn" data-va="${r.ID}">View as</button></div>`).join("");
    document.querySelectorAll("[data-ag] [data-f]").forEach(el => el.onchange = async () => {
      const id = +el.closest("[data-ag]").dataset.ag, r = rows.find(x => x.ID === id), f = el.dataset.f, v = el.value.trim();
      try { await DB.update("AgentProfiles", id, { [f]: v }); r[f] = v; toast(`${f === "PPRA" ? "PPRA number" : f} saved for ${r.Title}`); if (f === "Access") draw(); } catch (e) { toast("Not saved: " + e.message.slice(0, 80), 1); }
    });
    document.querySelectorAll("[data-va]").forEach(b => b.onclick = () => { const r = rows.find(x => x.ID === +b.dataset.va); if (r && r.Email) startViewAs({ name: r.Title, email: r.Email }); });
  };
  const load = async () => { try { if (!PREVIEW) await agentFields(); rows = (await roster()).filter(r => r.Email && !isStaff(String(r.Email).toLowerCase())); } catch (e) { $("#agL").innerHTML = `<p class="err">Could not load the agents: ${esc(e.message.slice(0, 140))}</p>`; return; } if (view === "agents") draw(); };
  $("#agQ").oninput = draw;
  $("#agFind").onclick = async () => {
    const b = $("#agFind"); b.disabled = true; b.textContent = "Looking…";
    try {
      const found = await findAgents(), have = new Set((await roster()).map(r => String(r.Email || "").toLowerCase())); let n = 0;
      for (const [em, name] of found) { if (have.has(em) || isStaff(em)) continue;
        const team = (C.pilotAgents?.rentals || []).includes(em) ? "Rentals" : em === "martin.schultz@century21.co.za" ? "Commercial" : "Sales";
        await DB.create("AgentProfiles", { Title: name, Email: em, Team: team, Access: "Paused" }); n++; }
      toast(n ? `${n} agents added, all Paused` : "No new agents found"); await load();
    } catch (e) { toast(e.message.slice(0, 120), 1); }
    b.disabled = false; b.textContent = "Find agents in listings, deals and buyers";
  };
  $("#agNew").onclick = async () => {
    const name = (prompt("Agent's full name") || "").trim(); if (!name) return;
    const em = (prompt("Agent's email (e.g. name.surname@century21.co.za)") || "").trim().toLowerCase(); if (!/^[^@\s]+@[^@\s]+\.[a-z]{2,}$/.test(em)) return toast("That email doesn't look right", 1);
    if (rows.some(r => String(r.Email).toLowerCase() === em)) return toast("That agent is already on the list", 1);
    try { await DB.create("AgentProfiles", { Title: name, Email: em, Team: "Sales", Access: "Paused" }); toast(`${name} added (Paused)`); await load(); } catch (e) { toast(e.message.slice(0, 120), 1); }
  };
  await load();
}

/* ---- Excel in Ooba's "Linking and Coding" layout, with the interest rate added at the end ---- */
async function xlsxLib() {
  if (window.XLSX) return window.XLSX;
  await new Promise((ok, no) => { const s = document.createElement("script"); s.src = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"; s.onload = ok; s.onerror = () => no(new Error("Could not load the spreadsheet tool. Check the signal.")); document.head.appendChild(s); });
  return window.XLSX;
}
const oobaFin = r => r.Finance === "Cash" ? "Cash" : r.Originator === "Bank direct" ? `Bank direct${r.Bank ? " - " + r.Bank : ""}` : r.Originator === "Private banker" ? "Private Banker" : r.Originator ? `BO - ${r.Originator}${r.OriginatorRef ? " - " + String(r.OriginatorRef).replace(/^\D+/, "") : ""}` : (r.Finance || "");
async function dealsXlsx(rows, key) {
  try {
    const X = await xlsxLib(), dmy = s => { const d = dDate(s); return d ? d.slice(8, 10) + "/" + d.slice(5, 7) + "/" + d.slice(0, 4) : ""; };
    const aoa = [[], ["Purchase Date", "Lead No.", "Selling Agent", "Buyer", "Seller", "Address", "Selling Price", "Bond originator / Cash / Private Banker", "Loan Amount", "Bank", "Comment", "Interest rate", "Status"],
      ...rows.slice().sort((a, b) => dDate(b.DealDate).localeCompare(dDate(a.DealDate))).map(r => [dmy(r.DealDate), r.LeadNo && /^\d+$/.test(r.LeadNo) ? +r.LeadNo : r.LeadNo || "", r.AgentName || "", r.Buyer || "", r.Seller || "", r.Title || "", r.Price || "",
        oobaFin(r), r.Finance === "Cash" ? "" : r.LoanAmount || "", r.Finance === "Cash" ? "" : r.Bank || "", r.Comment || "", rateTxt(r), r.DealStatus || ""])];
    const ws = X.utils.aoa_to_sheet(aoa); ws["!cols"] = [12, 10, 18, 30, 30, 36, 13, 30, 13, 14, 50, 18, 18].map(w => ({ wch: w }));
    for (let i = 2; i < aoa.length; i++) for (const c of ["G", "I"]) { const cell = ws[c + (i + 1)]; if (cell && typeof cell.v === "number") cell.z = '"R" #,##0'; }
    const wb = X.utils.book_new(); X.utils.book_append_sheet(wb, ws, "Sheet1");
    X.writeFile(wb, `Century 21 Rustenburg - Linking and Coding - ${key === "all" ? "all deals" : ymLabel(key)}.xlsx`);
  } catch (e) { console.error(e); toast(e.message.slice(0, 120), 1); }
}

/* ---- Business overview ---- */
let OVP = "m0";
function ovRange(k) {
  const t = new Date(), y = t.getFullYear(), m = t.getMonth(), iso = d => d.toISOString().slice(0, 10), first = (yy, mm) => iso(new Date(Date.UTC(yy, mm, 1)));
  return { m0: [first(y, m), first(y, m + 1), "This month"], m1: [first(y, m - 1), first(y, m), "Last month"], ytd: [first(y, 0), first(y + 1, 0), "This year"], l12: [first(y, m - 11), first(y, m + 1), "Last 12 months"], all: ["0000", "9999", "All deals"] }[k];
}
const bars = (items, fmt) => { const max = Math.max(1, ...items.map(x => x[1])); return items.map(([l, n, extra]) => `<div class="bar"><span class="bl">${esc(l)}</span><span class="bt"><i style="width:${Math.max(3, n / max * 100)}%"></i></span><b>${fmt ? fmt(n) : n}</b>${extra ? `<small>${esc(extra)}</small>` : ""}</div>`).join("") || `<p class="audit">Nothing in this period.</p>`; };
const groupBy = (rows, key) => { const m = new Map(); for (const r of rows) { const k = key(r) || "Not filled in"; m.set(k, [...(m.get(k) || []), r]); } return [...m.entries()].sort((a, b) => b[1].length - a[1].length); };
async function overview() {
  view = "overview"; cardBack = overview; $("#hSub").textContent = "Business overview"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${adminTabs("overview")}<button class="btn wide" id="ovback">← Admin</button><nav class="tabs" id="ovp"></nav><div class="stack" id="ov"><p class="audit">Loading…</p></div></div>`);
  bindTabs(); $("#ovback").onclick = adminHub;
  $("#ovp").innerHTML = ["m0", "m1", "ytd", "l12", "all"].map(k => `<button type="button" data-ovp="${k}" class="${OVP === k ? "cur" : ""}">${ovRange(k)[2]}</button>`).join("");
  document.querySelectorAll("[data-ovp]").forEach(b => b.onclick = () => { OVP = b.dataset.ovp; overview(); });
  let all = []; try { all = await dealRowsLight(); } catch (e) { $("#ov").innerHTML = `<p class="err">${/does not exist/i.test(e.message) ? "The Deals register is being set up in the vault. Open the app again in a minute." : "Could not load: " + esc(e.message.slice(0, 140))}</p>`; return; }
  const [from, to, label] = ovRange(OVP), inP = all.filter(r => { const d = dDate(r.DealDate); return d >= from && d < to; });
  const live = inP.filter(r => r.DealStatus !== "Collapsed"), collapsed = inP.length - live.length;
  const bonds = live.filter(r => r.Finance !== "Cash"), cash = live.length - bonds.length, value = live.reduce((s, r) => s + (+r.Price || 0), 0);
  const ltv = bonds.filter(r => r.LoanAmount && r.Price), avgLtv = ltv.length ? Math.round(ltv.reduce((s, r) => s + r.LoanAmount / r.Price, 0) / ltv.length * 100) : 0;
  const rated = all.filter(r => r.Finance !== "Cash" && r.Bank && (r.RateMargin != null || r.RateValue)).sort((a, b) => (dDate(b.GrantDate) || dDate(b.DealDate)).localeCompare(dDate(a.GrantDate) || dDate(a.DealDate)));
  const byBankRate = groupBy(rated.filter(r => r.RateType !== "Fixed" && r.RateMargin != null), r => r.Bank).map(([b, rs]) => { const ms = rs.map(r => +r.RateMargin); return [b, rs.length, Math.min(...ms), ms.reduce((s, x) => s + x, 0) / ms.length, rs[0]]; });
  const open = all.filter(r => DOPEN(r.DealStatus)), stale = open.filter(r => (Date.now() - new Date(r.Modified)) > 14 * 864e5);
  const months = (() => { const m = new Map(); for (const r of all.filter(r => r.DealStatus !== "Collapsed")) { const k = ymOf(r.DealDate); if (k) m.set(k, (m.get(k) || 0) + 1); } return [...m.entries()].sort().slice(-12); })();
  $("#ov").innerHTML = `
    <div class="kpis"><div class="kpi"><b>${live.length}</b><span>Deals · ${esc(label.toLowerCase())}${collapsed ? ` (${collapsed} collapsed)` : ""}</span></div><div class="kpi"><b>${esc(R(value))}</b><span>Sales value</span></div>
      <div class="kpi"><b>${pct(bonds.length, live.length)}% bond</b><span>${bonds.length} bond · ${cash} cash</span></div><div class="kpi"><b>${avgLtv ? avgLtv + "%" : "–"}</b><span>Average bond as % of the price${ltv.length < bonds.length ? ` (${ltv.length} of ${bonds.length} with loan amount)` : ""}</span></div></div>
    <div class="card"><h2 style="font-size:20px">Bond originators</h2><p class="lead" style="margin:4px 0 12px">Who handled the bonds in this period.</p>${bars(groupBy(bonds, r => r.Originator).map(([k, rs]) => [k, rs.length, `${pct(rs.length, bonds.length)}% · ${R(rs.reduce((s, r) => s + (+r.LoanAmount || 0), 0))} in loans`]))}</div>
    <div class="card"><h2 style="font-size:20px">Banks</h2><p class="lead" style="margin:4px 0 12px">Which banks granted the bonds.</p>${bars(groupBy(bonds, r => r.Bank).map(([k, rs]) => [k, rs.length, `${pct(rs.length, bonds.length)}%`]))}</div>
    <div class="card"><h2 style="font-size:20px">Interest rates the banks are giving</h2><p class="lead" style="margin:4px 0 12px">From the grants on our deals (all periods), newest first. Useful to tell buyers what banks are approving now.</p>
      ${byBankRate.length ? `<table class="kv"><tr><th>Bank</th><td><b>Best · average · latest</b></td></tr>${byBankRate.map(([b, n, best, avg, last]) => `<tr><th>${esc(b)}</th><td>${esc(marginTxt(best))} · ${esc(marginTxt(Math.round(avg * 100) / 100))} · ${esc(marginTxt(last.RateMargin))} on ${esc(fmtD(last.GrantDate || last.DealDate))} <small class="audit">(${n} grant${n > 1 ? "s" : ""})</small></td></tr>`).join("")}</table>` : ""}
      <div class="stack" style="margin-top:10px">${rated.slice(0, 12).map(r => `<div class="item ro"><div><b>${esc(r.Bank)} · ${esc(rateTxt(r))}</b><small>${esc(fmtD(r.GrantDate || r.DealDate))} · ${esc(r.Originator || "")} · bond ${esc(R(r.LoanAmount))}${r.Price && r.LoanAmount ? ` (${pct(r.LoanAmount, r.Price)}% of the price)` : ""}</small></div></div>`).join("") || `<p class="audit">No interest rates captured yet. Fill in the rate from the grant on each bond deal.</p>`}</div></div>
    <div class="card"><h2 style="font-size:20px">Agents</h2><p class="lead" style="margin:4px 0 12px">Deals per selling agent in this period.</p>${bars(groupBy(live, r => r.AgentName).map(([k, rs]) => [k, rs.length, R(rs.reduce((s, r) => s + (+r.Price || 0), 0))]))}</div>
    <div class="card"><h2 style="font-size:20px">Deals per month</h2><p class="lead" style="margin:4px 0 12px">The last 12 months with deals (collapsed deals left out).</p>${bars(months.map(([k, n]) => [ymLabel(k), n]))}</div>
    <div class="card"><h2 style="font-size:20px">Deals in progress</h2><p class="lead" style="margin:4px 0 12px">Every open deal, whatever month it started.${stale.length ? ` <b>${stale.length} not updated in 2 weeks.</b>` : ""}</p>${bars(DSTAT.filter(DOPEN).map(s => [s, open.filter(r => (r.DealStatus || "Instruction sent") === s).length]).filter(x => x[1]))}
      ${stale.length ? `<div class="stack" style="margin-top:10px">${stale.map(r => `<div class="item" data-ovd="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.AgentName || "")} · last update ${esc(fmtD(r.Modified))}</small></div>${dPill(r.DealStatus)}</div>`).join("")}</div>` : ""}</div>`;
  document.querySelectorAll("[data-ovd]").forEach(el => el.onclick = () => { cardBack = overview; dealOpen(all.find(r => r.ID === +el.dataset.ovd)); });
}

/* ---------------- start ---------------- */
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("sw.js").catch(console.error);
  // A new version was downloaded in the background: switch to it straight away on the home page, otherwise say so.
  const hadSW = !!navigator.serviceWorker.controller; let swReloaded = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (!hadSW || swReloaded) return; swReloaded = true;
    if (view === "home") location.reload(); else { window.__swUpdate = true; toast("App updated – it will refresh when you go back to Home"); }
  });
}
(async () => {
  try {
    if (!(await initAuth())) return;
    $("#who").innerHTML = `${esc(me.name)}${PREVIEW ? "" : `<br><button id="out">Sign out</button>`}`;
    const o = $("#out"); if (o) o.onclick = () => pca.logoutRedirect();
    // Fast start: use what this phone already knows (suburbs, admin, vault columns) and show home straight away;
    // the network checks run in the background and redraw home only if something changed.
    const knownAdmin = localStorage.getItem("isAdmin"), knownSubs = localStorage.getItem("suburbs");
    if (knownSubs) loadSuburbs().catch(console.error); else await loadSuburbs().catch(console.error);
    if (knownAdmin !== null && !PREVIEW) { isAdmin = realAdmin = !!knownAdmin; applyViewAs(); const was = isAdmin; checkAdmin().then(v => { if (v !== was && view === "home") home(); }).catch(console.error); }
    else await checkAdmin();
    if (!isAdmin && !VA && !PREVIEW && !(await accessOk())) return;
    hasCR = !!localStorage.getItem("hasCR"); hasLT = !!localStorage.getItem("hasLT");
    home(); badge();
    (async () => { await ensureSchema(); const before = hasCR + "" + hasLT; await checkCR(); if (before !== hasCR + "" + hasLT && view === "home") home(); })().catch(console.error);
    sync().then(ok => ok && view === "home" && home());
  } catch (e) { console.error(e); $("#app").innerHTML = `<div class="card"><h2>Something went wrong</h2><p class="lead">${esc(e.message)}</p><button class="btn pri" onclick="location.reload()">Try again</button></div>`; }
})();
})();
