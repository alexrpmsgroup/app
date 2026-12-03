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
  if (!account) { await pca.loginRedirect({ scopes: SCOPES }); return false; }
  pca.setActiveAccount(account);
  const u = await sp("/_api/web/currentuser?$select=Title,Email");
  me = { name: u.Title, email: (u.Email || account.username || "").toLowerCase() };
  return true;
}
async function token() {
  try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken; }
  catch (e) { await pca.acquireTokenRedirect({ scopes: SCOPES, account }); throw e; }
}
async function sp(path, opt = {}) {
  const h = { Accept: "application/json;odata=nometadata", Authorization: "Bearer " + await token(), ...(opt.headers || {}) };
  let body = opt.body;
  if (body && !(body instanceof ArrayBuffer) && !(body instanceof Blob)) { h["Content-Type"] = "application/json;odata=nometadata"; body = JSON.stringify(body); }
  const r = await fetch(C.site + path, { method: opt.method || (body ? "POST" : "GET"), headers: h, body });
  if (!r.ok) { const t = await r.text(); throw new Error(r.status + " " + t.slice(0, 300)); }
  if (r.status === 204) return null;
  const tx = await r.text(); return tx ? JSON.parse(tx) : null;
}
const L = n => `/_api/web/lists/getbytitle('${n}')`;
const DB = {
  mem: { Listings: [], Sellers: [], seq: 1 },
  async create(list, f) {
    if (PREVIEW) { const it = { ID: this.mem.seq++, ...f }; this.mem[list].push(it); return it; }
    return sp(L(list) + "/items", { body: f });
  },
  async update(list, id, f) {
    if (PREVIEW) { Object.assign(this.mem[list].find(x => x.ID === id), f); return; }
    await sp(L(list) + `/items(${id})`, { body: f, headers: { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } });
  },
  async query(list, q) {
    if (PREVIEW) return [];
    return (await sp(L(list) + "/items?" + q)).value;
  },
  async attach(list, id, file) {
    if (PREVIEW) return;
    const name = file.name.replace(/[^\w.\- ]/g, "_");
    await sp(L(list) + `/items(${id})/AttachmentFiles/add(FileName='${encodeURIComponent(name)}')`, { body: await file.arrayBuffer() });
  },
  async attachments(list, id) {
    if (PREVIEW || !id) return [];
    return (await sp(L(list) + `/items(${id})/AttachmentFiles`)).value.map(a => a.FileName);
  }
};
let SUBURBS = ["Cashan", "Safari Gardens", "Safari Tuine", "Waterval East", "Protea Park", "Geelhoutpark", "Rustenburg Central", "Kroondal", "Mooinooi", "Derby", "Koster"];
async function loadSuburbs() {
  if (PREVIEW) return;
  const v = await DB.query("Suburbs", "$select=Title&$top=1000");
  SUBURBS = v.map(x => x.Title).filter(Boolean).sort();
}

/* ---------------- intake model ---------------- */
const TOWNS = ["Rustenburg", "Derby", "Koster", "Mooinooi", "Swartruggens", "Northam", "Thabazimbi", "Buffelspoort", "Kroondal", "Marikana", "Phokeng", "Boitekong", "Mogwase"];
const PTYPES = ["House", "Townhouse", "Apartment", "Vacant land", "Farm or smallholding", "Commercial", "Industrial"];
const STEPS = [
  { id: "prep", t: "Before the visit" },
  { id: "consent", t: "1 · Seller & consent" },
  { id: "seller", t: "2 · Seller details" },
  { id: "property", t: "3 · Property", soon: 1 },
  { id: "mandate", t: "4 · Mandate & price", soon: 1 },
  { id: "features", t: "5 · Features", soon: 1 },
  { id: "media", t: "6 · Photos & description", soon: 1 },
  { id: "disclosure", t: "7 · Disclosure", soon: 1 },
  { id: "fica", t: "8 · FICA", soon: 1 },
  { id: "sign", t: "9 · Sign mandate", soon: 1 },
  { id: "pack", t: "10 · MOON pack", soon: 1 }
];
let S; // current intake
function blank() {
  return {
    step: 0, id: null, files: [], dirty: false,
    L: { StreetNumber: "", StreetName: "", Complex: "", UnitNo: "", Suburb: "", Town: "Rustenburg", ErfNumber: "", PropertyType: "House", SellerName: "", SellerType: "Individual", SigningMode: "Seller with agent" },
    X: { jur: { name: "", reg: "", sign: "", others: "" }, est: { dec: "", estno: "", master: "", exec: "", letters: "", type: "Letters of executorship", poa: false, spouse: false } },
    sellers: [seller(1)]
  };
}
function seller(n) { return { id: null, OwnerNo: n, SellerTitle: "Mr", FirstNames: "", Surname: "", IDNumber: "", MaritalStatus: "Unmarried", Cell: "", HomePhone: "", Email: "", ResidentialAddress: "", PopiaConsent: false, PopiaSignedAt: null, sig: null }; }
const title = () => { const l = S.L; return [l.UnitNo && "Unit " + l.UnitNo, l.Complex, (l.StreetNumber + " " + l.StreetName).trim()].filter(Boolean).join(", "); };

function idCheck(v) { v = (v || "").replace(/\s/g, ""); if (!v) return "ID number needed"; if (!/^\d{13}$/.test(v)) return "ID number must be 13 digits"; let s = 0; for (let i = 0; i < 13; i++) { let d = +v[i]; if (i % 2) { d *= 2; if (d > 9) d -= 9; } s += d; } return s % 10 ? "This ID number fails the check digit. Please re-check it." : ""; }
function idInfo(v) { v = (v || "").replace(/\s/g, ""); if (idCheck(v)) return ""; const yy = +v.slice(0, 2), cent = yy > (today.getFullYear() % 100) ? 1900 : 2000; return `Born ${v.slice(4, 6)}/${v.slice(2, 4)}/${cent + yy} · ${+v[6] >= 5 ? "male" : "female"} · ${v[10] === "0" ? "SA citizen" : "permanent resident"}`; }
const spouseNeeded = s => s.MaritalStatus === "Married in community of property";

/* ---------------- saving ---------------- */
async function saveListing() {
  const l = S.L;
  if (!l.StreetNumber || !l.StreetName || !l.Suburb) { toast("Fill in the street number, street name and suburb first", 1); return false; }
  if (!SUBURBS.includes(l.Suburb)) { toast("Pick the suburb from the list", 1); return false; }
  const f = { Title: title(), StreetNumber: l.StreetNumber, StreetName: l.StreetName, Complex: l.Complex, UnitNo: l.UnitNo, Suburb: l.Suburb, Town: l.Town, ErfNumber: l.ErfNumber, PropertyType: l.PropertyType, SellerName: l.SellerName, SellerType: l.SellerType, SigningMode: l.SigningMode, IntakeData: JSON.stringify(S.X), AgentName: me.name, AgentEmail: me.email };
  try {
    if (!S.id) { const it = await DB.create("Listings", { ...f, ListingStatus: "Draft" }); S.id = it.ID || it.Id; }
    else await DB.update("Listings", S.id, f);
    for (const file of S.files) await DB.attach("Listings", S.id, file);
    S.files = [];
    S.attached = await DB.attachments("Listings", S.id);
    return true;
  } catch (e) { console.error(e); toast("Could not save: " + e.message.slice(0, 120), 1); return false; }
}
async function saveSellers(withSig) {
  try {
    for (const s of S.sellers.slice(0, ownerCount())) {
      const f = { Title: (s.FirstNames + " " + s.Surname).trim() || ("Owner " + s.OwnerNo + " (details to follow)"), ListingId: S.id, OwnerNo: s.OwnerNo, SellerTitle: s.SellerTitle, FirstNames: s.FirstNames, Surname: s.Surname, IDNumber: s.IDNumber, MaritalStatus: s.MaritalStatus, Cell: s.Cell, HomePhone: s.HomePhone, Email: s.Email, ResidentialAddress: s.ResidentialAddress, PopiaConsent: s.PopiaConsent, CapturedBy: me.name };
      if (withSig && s.sig && !s.sigSaved) { f.PopiaSignature = s.sig; f.PopiaSignedAt = s.PopiaSignedAt; }
      if (!s.id) { const it = await DB.create("Sellers", f); s.id = it.ID || it.Id; } else await DB.update("Sellers", s.id, f);
      if (f.PopiaSignature) s.sigSaved = true;
    }
    return true;
  } catch (e) { console.error(e); toast("Could not save the seller: " + e.message.slice(0, 120), 1); return false; }
}
const ownerCount = () => +(S.X.owners || 1);

/* ---------------- views ---------------- */
let view = "home";
function F(obj, k, label, o = {}) {
  const id = "f" + Math.random().toString(36).slice(2, 8);
  const v = obj[k] ?? "";
  const input = o.opts ? `<select id="${id}">${o.opts.map(x => `<option ${x === v ? "selected" : ""}>${esc(x)}</option>`).join("")}</select>`
    : o.area ? `<textarea id="${id}">${esc(v)}</textarea>`
    : `<input id="${id}" value="${esc(v)}" ${o.type ? `type="${o.type}"` : ""} ${o.num ? 'inputmode="numeric"' : ""} ${o.ph ? `placeholder="${esc(o.ph)}"` : ""} autocomplete="off">`;
  binders.push(() => { const el = document.getElementById(id); el.addEventListener("input", () => { obj[k] = el.value; S.dirty = true; o.on && o.on(el); }); el.addEventListener("change", () => { obj[k] = el.value; o.change && o.change(el); }); o.on && o.on(el); });
  return `<label class="f ${o.full ? "full" : ""}" for="${id}">${esc(label)}${o.h ? ` <span class="h">${esc(o.h)}</span>` : ""}${input}${o.after || ""}</label>`;
}
let binders = [];
function mount(html) { binders = []; $("#app").innerHTML = typeof html === "function" ? html() : html; }
function bind() { binders.forEach(f => f()); binders = []; }

async function home() {
  view = "home"; $("#hSub").textContent = "Office app"; document.querySelector(".navbar")?.remove();
  $("#app").innerHTML = `<div class="stack">
    <button class="btn acc wide" id="new">+ New listing</button>
    <div class="card"><h2 style="font-size:20px">My draft listings</h2><p class="lead" style="margin:4px 0 12px">Listings you started that are not submitted yet.</p><div class="stack" id="drafts"><p class="audit">Loading…</p></div></div>
  </div>`;
  $("#new").onclick = () => { S = blank(); intake(); };
  let rows = [];
  try { rows = PREVIEW ? DB.mem.Listings.filter(x => x.ListingStatus === "Draft") : await DB.query("Listings", `$select=ID,Title,Suburb,Modified&$filter=ListingStatus eq 'Draft' and AgentEmail eq '${me.email}'&$orderby=Modified desc&$top=50`); }
  catch (e) { console.error(e); }
  $("#drafts").innerHTML = rows.length ? rows.map(r => `<div class="item" data-id="${r.ID}"><div><b>${esc(r.Title)}</b><small>${esc(r.Suburb || "")}</small></div><span class="pill">Draft</span></div>`).join("") : `<p class="audit">No drafts yet. Tap “New listing” to start.</p>`;
  document.querySelectorAll("#drafts .item").forEach(el => el.onclick = () => openDraft(+el.dataset.id));
}
async function openDraft(id) {
  toast("Opening draft…");
  S = blank();
  try {
    const it = PREVIEW ? DB.mem.Listings.find(x => x.ID === id) : await sp(L("Listings") + `/items(${id})?$select=ID,StreetNumber,StreetName,Complex,UnitNo,Suburb,Town,ErfNumber,PropertyType,SellerName,SellerType,SigningMode,IntakeData`);
    S.id = id;
    for (const k of Object.keys(S.L)) if (it[k] != null) S.L[k] = it[k];
    if (it.IntakeData) { try { Object.assign(S.X, JSON.parse(it.IntakeData)); } catch (e) {} }
    const ss = PREVIEW ? DB.mem.Sellers.filter(x => x.ListingId === id) : await DB.query("Sellers", `$select=ID,OwnerNo,SellerTitle,FirstNames,Surname,IDNumber,MaritalStatus,Cell,HomePhone,Email,ResidentialAddress,PopiaConsent,PopiaSignedAt&$filter=ListingId eq ${id}&$orderby=OwnerNo`);
    if (ss.length) S.sellers = ss.map(x => ({ ...seller(x.OwnerNo || 1), ...x, id: x.ID, sigSaved: !!x.PopiaConsent }));
    S.attached = await DB.attachments("Listings", id);
    S.step = 1;
  } catch (e) { console.error(e); toast("Could not open the draft", 1); return; }
  intake();
}

function intake() {
  view = "intake";
  const st = STEPS[S.step];
  $("#hSub").textContent = S.id ? title() : "New listing";
  mount(() => `<nav class="rail" id="rail">${STEPS.map((s, i) => `<button data-go="${i}" class="${i === S.step ? "cur" : ""} ${s.soon ? "soon" : ""}">${esc(s.t)}</button>`).join("")}</nav>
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
  <div class="grid">
    ${F(l, "StreetNumber", "Street number", { ph: "e.g. 14" })}
    ${F(l, "StreetName", "Street name", { ph: "e.g. Kremetart Avenue" })}
    ${F(l, "Complex", "Estate or complex", { h: "if any" })}
    ${F(l, "UnitNo", "Unit number", { h: "if any" })}
    ${suburbField()}
    ${F(l, "Town", "Town", { opts: TOWNS })}
    ${F(l, "ErfNumber", "Erf number", { ph: "e.g. Erf 2219 Cashan Ext 3" })}
    ${F(l, "PropertyType", "Property type", { opts: PTYPES })}
    ${F(l, "SellerName", "Seller name", { h: "as on the property report / title deed", full: 1 })}
  </div>
  <h3 style="margin:22px 0 6px">Property report</h3>
  <label class="f">Attach the PDF from Loom <input type="file" id="rep" accept="application/pdf,image/*" multiple></label>
  <div class="files" id="files"></div>`;
};
function renderFiles() { const el = $("#files"); if (!el) return; el.innerHTML = [...(S.attached || []).map(n => `<div>✓ ${esc(n)} <span class="audit">saved</span></div>`), ...S.files.map(f => `<div>${esc(f.name)} <span class="audit">saves when you tap Save</span></div>`)].join(""); }
SAVE.prep = async () => { const ok = await saveListing(); if (ok) toast("Draft saved"); return ok; };

/* ---- 1 Seller & consent ---- */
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
  const who = l.SellerType === "Deceased estate" ? "Executor signature (as executor)" : l.SellerType === "Company or CC" ? "Signature of authorised director" : l.SellerType === "Trust" ? "Signature of authorised trustee" : "Seller signature";
  return `<h2>Who is selling?</h2><p class="lead">The seller type decides which FICA documents and signatories the pack needs. Consent comes first, before personal details.</p>
  <div class="seg">${types.map(([k, b, t]) => `<button type="button" data-st="${k}" aria-pressed="${l.SellerType === k}"><b>${b}</b><span>${t}</span></button>`).join("")}</div>
  ${l.SellerType === "Deceased estate" ? estatePanel() : ""}${l.SellerType === "Company or CC" || l.SellerType === "Trust" ? jurPanel() : ""}
  <h3 style="margin:22px 0 8px">Is the seller with you?</h3>
  <div class="seg">${modes.map(([k, b, t]) => `<button type="button" data-mode="${k}" aria-pressed="${l.SigningMode === k}"><b>${b}</b><span>${t}</span></button>`).join("")}</div>
  ${l.SigningMode === "Seller with agent" ? `<h3 style="margin:22px 0 8px">POPIA consent</h3>
    <div class="legal">I consent to ${esc(C.legal)} collecting and processing my personal information, and that of my property, to market and sell the property, to comply with the Financial Intelligence Centre Act, and to share it with buyers, conveyancers, bond originators and portals as needed for the sale. My information is kept securely for at least five years as the law requires, and I may ask to see or correct it at any time.</div>
    <p class="audit">Sample wording until the office POPIA form is final.</p>
    <b style="display:block;margin:14px 0 6px">${esc(who)}</b>
    ${s1.sigSaved ? `<div class="note ok">POPIA consent signed${s1.PopiaSignedAt ? " " + new Date(s1.PopiaSignedAt).toLocaleString("en-ZA") : ""}.</div>` : `<div class="sigbox"><canvas id="sig1"></canvas><span class="ph">Sign here with a finger</span></div><div class="row" style="margin-top:8px"><button type="button" class="btn" id="sig1c">Clear</button><span class="audit">The SMS code check is added with the send-link option.</span></div>`}`
  : l.SigningMode === "Send link" ? `<div class="note" style="margin-top:14px">The seller will receive a link at the end to check their details and sign POPIA consent, disclosure and mandate on their own phone. Carry on with what you know. <b>Sending the link is being built next.</b></div>`
  : `<div class="note" style="margin-top:14px">Upload the signed paper forms at the end of the intake. <b>The upload step is being built next.</b></div>`}`;
};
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
  if (!S.id) { toast("Save the draft in ‘Before the visit’ first", 1); return false; }
  const s1 = S.sellers[0];
  if (S.L.SigningMode === "Seller with agent" && !s1.sigSaved && !s1.sig) { toast("The seller needs to sign the POPIA consent first", 1); return false; }
  if (!(await saveListing())) return false;
  if (!(await saveSellers(true))) return false;
  toast("Consent saved"); return true;
};

/* ---- 2 Seller details ---- */
VIEW.seller = () => {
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
    ${F(s, "ResidentialAddress", "Residential address", { full: 1 })}
  </div>${spouseNeeded(s) ? `<div class="note" style="margin-top:12px">Married in community of property: the spouse must also consent and sign the mandate. Add the spouse as a registered owner / signatory.</div>` : ""}`;
  binders.push(() => { const o = $("#owners"); o.onchange = () => { S.X.owners = o.value; intake(); }; });
  return `<h2>Seller details</h2><p class="lead">Captured once, then filled into the listing form, disclosure and mandate automatically.</p>
  <label class="f" style="max-width:260px;margin-bottom:16px">Registered owners<select id="owners">${[1, 2, 3, 4].map(k => `<option ${k === n ? "selected" : ""}>${k}</option>`).join("")}</select></label>
  ${S.sellers.slice(0, n).map(block).join("")}
  ${n > 1 ? `<p class="audit" style="margin-top:12px">Each owner signs the consent, disclosure and mandate.</p>` : ""}`;
};
SAVE.seller = async () => {
  if (!S.id) { toast("Save the draft in ‘Before the visit’ first", 1); return false; }
  for (const s of S.sellers.slice(0, ownerCount())) {
    if (!s.FirstNames || !s.Surname) { toast("Fill in first names and surname for each owner", 1); return false; }
    const er = idCheck(s.IDNumber); if (er) { toast((s.FirstNames || "Owner") + ": " + er, 1); return false; }
    if (!s.Cell && !s.Email) { toast("Add a cell number or email for " + s.FirstNames, 1); return false; }
  }
  if (!(await saveListing())) return false;
  if (!(await saveSellers(false))) return false;
  toast("Seller details saved"); return true;
};

/* ---------------- start ---------------- */
(async () => {
  try {
    if (!(await initAuth())) return;
    $("#who").innerHTML = `${esc(me.name)}${PREVIEW ? "" : `<br><button id="out">Sign out</button>`}`;
    const o = $("#out"); if (o) o.onclick = () => pca.logoutRedirect();
    await loadSuburbs().catch(console.error);
    home();
  } catch (e) { console.error(e); $("#app").innerHTML = `<div class="card"><h2>Something went wrong</h2><p class="lead">${esc(e.message)}</p><button class="btn pri" onclick="location.reload()">Try again</button></div>`; }
})();
})();
