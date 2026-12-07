/* Tenant's online rental application (no login). The agent sends a link: apply.html#a=<id>.<code>
   The page loads the invite from the office service (CFG.applyApi), the tenant fills it in, adds documents,
   signs and submits. Progress (not documents) is kept on the tenant's phone until they submit. */
(function () {
const C = window.CFG, API = (C.applyApi || "").replace(/\/$/, "");
const $ = s => document.querySelector(s);
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const num = v => +String(v || "").replace(/[^\d.]/g, "") || 0;
const R = n => "R " + Math.round(num(n)).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ");
const tomorrow = () => { const d = new Date(); d.setDate(d.getDate() + 1); return d.toISOString().slice(0, 10); };
let tt; const toast = (m, bad) => { const t = $("#toast"); t.textContent = m; t.className = "toast show" + (bad ? " bad" : ""); clearTimeout(tt); tt = setTimeout(() => t.className = "toast", 4200); };
const code = (location.hash.match(/a=([\w.\-]+)/) || [])[1] || "";
const KEY = "c21apply:" + code.split(".")[0];

const DOCS = { Individual: ["ID document", "Payslips (last 3 months)", "Bank statements (last 3 months)"], Company: ["CIPC registration documents", "Resolution authorising the lease", "Director's ID (surety)", "Bank statements (last 3 months)", "Latest financial statements"] };
const person = () => ({ title: "Mr", first: "", surname: "", idno: "", marital: "Unmarried", cell: "", email: "", address: "", years: "", curLandlord: "", curLandlordTel: "", curRent: "", employer: "", position: "", empTel: "", empYears: "", gross: "", net: "", sig: null });
let INV = null, A = null, apps = null, files = {}, comms = "", agreed = false, proof = "";

function save() { try { localStorage.setItem(KEY, JSON.stringify({ A, apps: apps.map(({ sig, ...x }) => x), comms, proof })); } catch (e) {} }
function idCheck(id) {
  if (!/^\d{13}$/.test(id)) return "";
  let s = 0; for (let i = 0; i < 13; i++) { let d = +id[i]; if (i % 2) { d *= 2; if (d > 9) d -= 9; } s += d; }
  return s % 10 ? "This ID number doesn't look right. Please check it." : "";
}

async function start() {
  if (!API) return fail("The online application isn't switched on yet. Please contact the agent.");
  if (!code) return fail("This link is incomplete. Please open the full link from your email or WhatsApp.");
  try {
    const r = await fetch(API + "/api/app?a=" + encodeURIComponent(code));
    const j = await r.json().catch(() => ({}));
    if (!r.ok) return fail(j.error || "This link has expired or was already used. Please ask the agent for a new one.");
    INV = j;
  } catch (e) { return fail("No connection. Please check your signal and open the link again."); }
  let prev = {}; try { prev = JSON.parse(localStorage.getItem(KEY) || "{}"); } catch (e) {}
  A = Object.assign({ type: INV.type || "Individual", occupy: INV.occupy || "", lease: "12", adults: "1", children: "0", pets: "No", petsNote: "", vehicles: "", notes: "",
    company: { name: "", kind: "Company (Pty) Ltd", reg: "", vat: "", business: "", address: "", tel: "", email: "", years: "", turnover: "", profit: "", occupant: "", occupantCell: "" } }, prev.A || {});
  apps = (prev.apps && prev.apps.length ? prev.apps : [Object.assign(person(), { first: INV.first || "", surname: INV.surname || "", cell: INV.cell || "", email: INV.email || "" })]).map(a => Object.assign(person(), a, { sig: null }));
  comms = ["Yes", "No"].includes(prev.comms) ? prev.comms : ""; proof = prev.proof || "";
  form();
}
function fail(msg) { $("#app").innerHTML = `<div class="stack"><div class="card"><h2>Rental application</h2><p class="lead">${esc(msg)}</p><p class="audit">${esc(C.office)} · 014 592 1629</p></div></div>`; }

function fld(obj, k, label, o = {}) {
  const id = "f" + Math.random().toString(36).slice(2, 8), v = obj[k] == null ? "" : obj[k];
  const input = o.opts ? `<select id="${id}">${o.opts.map(x => `<option${x === v ? " selected" : ""}>${esc(x)}</option>`).join("")}</select>`
    : o.area ? `<textarea id="${id}" rows="3">${esc(v)}</textarea>`
    : `<input id="${id}" type="${o.type || "text"}"${o.num ? ' inputmode="decimal"' : ""}${o.min ? ` min="${o.min}"` : ""} value="${esc(v)}" autocomplete="${o.ac || "off"}">`;
  BIND.push(() => { const el = document.getElementById(id); if (!el) return; const up = () => { obj[k] = el.value.trim(); save(); if (o.on) o.on(el); el.parentElement.classList.remove("miss"); }; el.addEventListener("input", up); el.addEventListener("change", () => { up(); if (o.redraw) form(); }); if (o.on) o.on(el); });
  return `<label class="f${o.full ? " full" : ""}${o.opt ? "" : " req"}">${esc(label)}${o.h ? ` <span class="h">${esc(o.h)}</span>` : ""}${input}${o.after || ""}</label>`;
}
let BIND = [];
function form() {
  BIND = []; const co = A.type === "Company";
  if (co) { apps = apps.slice(0, 1); if (!["Director", "Member (CC)", "Trustee"].includes(apps[0].position)) apps[0].position = "Director"; }
  const block = (a, i) => `<h3 style="margin:22px 0 8px">${co ? "Director / trustee (signs for the company / trust and as surety)" : i ? "Co-applicant / spouse" : "Your details"}</h3><div class="grid">
    ${fld(a, "title", "Title", { opts: ["Mr", "Mrs", "Ms", "Dr", "Adv", "Prof"] })}${fld(a, "first", "First names", { ac: "given-name" })}${fld(a, "surname", "Surname", { ac: "family-name" })}
    ${fld(a, "idno", "SA ID or passport number", { on: el => { const m = el.parentElement.querySelector(".idm"); const er = idCheck(el.value); m.textContent = er; }, after: `<span class="idm err"></span>` })}
    ${fld(a, "marital", "Marital status", { opts: ["Unmarried", "Married in community of property", "Married out of community of property", "Divorced", "Widowed"] })}
    ${fld(a, "cell", "Cell", { type: "tel", ac: "tel" })}${fld(a, "email", "Email", { type: "email", ac: "email" })}
    ${fld(a, "address", co ? "Residential address" : "Current address", { full: 1 })}${fld(a, "years", "Years at this address", { num: 1 })}
    ${co ? `${fld(a, "position", "Position", { opts: ["Director", "Member (CC)", "Trustee"] })}${fld(a, "empYears", "Years as director / trustee", { num: 1 })}${fld(a, "gross", "Personal gross monthly income (R)", { num: 1 })}${fld(a, "net", "Personal net monthly income (R)", { num: 1 })}`
    : `${fld(a, "renting", "Are you renting at the moment?", { opts: ["", "Yes", "No"], redraw: 1 })}${a.renting === "Yes" ? `${fld(a, "curLandlord", "Current landlord / agent")}${fld(a, "curLandlordTel", "Their phone", { type: "tel" })}${fld(a, "curRent", "Current rent (R)", { num: 1 })}` : ""}
    ${fld(a, "employer", "Employer", { h: "or own business" })}${fld(a, "position", "Position")}${fld(a, "empTel", "Employer phone", { type: "tel" })}${fld(a, "empYears", "Years employed", { num: 1 })}
    ${fld(a, "gross", "Gross monthly income (R)", { num: 1 })}${fld(a, "net", "Net monthly income (R)", { num: 1 })}`}
  </div>
  <h4 style="margin:14px 0 6px">${esc(a.first || (co ? "Director" : i ? "Co-applicant" : "Your"))}${a.first ? "'s" : ""} signature</h4>
  <div class="sigbox"><canvas id="sig${i}"></canvas><span class="ph">Sign here with your finger</span></div><div class="row" style="margin-top:8px"><button type="button" class="btn" id="sig${i}c">Clear</button></div>`;
  const docs = DOCS[co ? "Company" : "Individual"];
  $("#app").innerHTML = `<div class="stack"><div class="card step">
  <h2>${INV.pre ? "Rental pre-qualification" : "Rental application"}</h2><p class="lead">${INV.pre ? `We check whether you qualify to rent at up to <b>${R(INV.rent)}</b> a month, before you choose a property.` : `For <b>${esc(INV.property)}</b>${INV.rent ? ` at <b>${R(INV.rent)}</b> a month` : ""}.`} ${INV.agent ? `Your agent is ${esc(INV.agent)}.` : ""} It takes about 10 minutes. Have your ID and ${co ? "company documents" : "payslips and bank statements"} ready.</p>
  <h3 style="margin:18px 0 8px">Who is renting?</h3>
  <div class="seg">${[["Individual", "A person", "ID, payslips, bank statements"], ["Company", "A company or trust", "CIPC, resolution, financials"]].map(([k, a, h]) => `<button type="button" data-tt="${k}" aria-pressed="${A.type === k}"><b>${a}</b><span>${h}</span></button>`).join("")}</div>
  <h3 style="margin:22px 0 8px">${INV.pre ? "Who will live there" : "The move"}</h3><div class="grid">
    ${INV.pre ? "" : `${fld(A, "occupy", "When would you like to move in?", { type: "date", min: tomorrow() })}${fld(A, "lease", "Lease period", { opts: ["6", "12", "24"], h: "months" })}`}
    ${fld(A, "adults", "Adults who will live there", { num: 1 })}${fld(A, "children", "Children", { num: 1, h: "0 if none" })}${fld(A, "pets", "Pets", { opts: ["No", "Yes"], redraw: 1 })}${A.pets === "Yes" ? fld(A, "petsNote", "Which pets", { h: "number and type" }) : ""}${fld(A, "vehicles", "Vehicles", { h: "make and registration, or None" })}
  </div>
  ${co ? `<h3 style="margin:22px 0 8px">Company / trust details</h3><div class="grid">${fld(A.company, "name", "Registered name", { full: 1 })}${fld(A.company, "kind", "Type", { opts: ["Company (Pty) Ltd", "Close corporation (CC)", "Trust", "Other"] })}${fld(A.company, "reg", "Registration / IT number")}${fld(A.company, "vatReg", "VAT registered?", { opts: ["", "Yes", "No"], redraw: 1 })}${A.company.vatReg === "Yes" ? fld(A.company, "vat", "VAT number") : ""}${fld(A.company, "business", "Nature of business")}${fld(A.company, "years", "Years trading", { num: 1 })}
    ${fld(A.company, "address", "Business address", { full: 1 })}${fld(A.company, "tel", "Company phone", { type: "tel" })}${fld(A.company, "email", "Company email", { type: "email" })}
    ${fld(A.company, "turnover", "Monthly turnover (R)", { num: 1 })}${fld(A.company, "profit", "Monthly net profit (R)", { num: 1 })}
    ${fld(A.company, "occupant", "Who will live there", { h: "name, e.g. an employee" })}${fld(A.company, "occupantCell", "Their cell", { type: "tel" })}</div>` : ""}
  ${apps.map(block).join("")}
  ${co ? "" : apps.length < 2 ? `<button type="button" class="btn wide" id="addco" style="margin-top:12px">+ Add a co-applicant or spouse</button>` : `<button type="button" class="linkb" id="remco" style="margin-top:8px">Remove the co-applicant</button>`}
  <h3 style="margin:22px 0 8px">Documents</h3><p class="audit">Take a photo or upload a file (photo or PDF) for each. Add more pages if needed.</p>
  <div class="disc">${docs.map(d => `<div class="q"><p><b>${esc(d)}</b></p><div class="docrow"><label class="btn cam">📷 Take photo<input type="file" accept="image/*" capture="environment" data-doc="${esc(d)}" hidden></label><label class="btn">📎 Upload<input type="file" accept="image/*,application/pdf" multiple data-doc="${esc(d)}" hidden></label></div><div class="thumbs" data-th="${esc(d)}"></div></div>`).join("")}</div>
  <h3 style="margin:22px 0 8px">Consent</h3><div class="legal" style="margin-bottom:6px">${esc(co ? TC.company : TC.person)}</div>
  <label class="chk"><input type="checkbox" id="agree"${agreed ? " checked" : ""}> <span>I agree to the consent above${co ? ", including signing as surety if the application is approved" : ""}.</span></label>
  <h3 style="margin:22px 0 8px">${esc(TC.commsTitle)}</h3><p class="lead" style="margin:0 0 8px">${esc(TC.commsQ)}</p>
  <div class="seg" id="commsSeg">${["Yes", "No"].map(k => `<button type="button" data-cm="${k}" aria-pressed="${comms === k}"><b>${k === "Yes" ? "Yes, keep me informed" : "No, thank you"}</b></button>`).join("")}</div>
  <div style="margin-top:14px">${fld(A, "notes", "Anything else we should know?", { area: 1, h: "optional", opt: 1 })}</div>
  ${INV.otp ? `<h3 style="margin:22px 0 8px">Confirm your cell number</h3><div id="otpBox"></div>` : ""}
  <button class="btn acc wide big" id="send" style="margin-top:18px">Submit my application</button>
  <p class="audit" style="margin-top:10px">Your information goes only to ${esc(C.office)} and is kept securely.</p>
  </div></div>`;
  BIND.forEach(f => f());
  document.querySelectorAll("[data-tt]").forEach(b => b.onclick = () => { A.type = b.dataset.tt; save(); form(); });
  const ad = $("#addco"); if (ad) ad.onclick = () => { apps.push(person()); form(); };
  const rm = $("#remco"); if (rm) rm.onclick = () => { apps = apps.slice(0, 1); save(); form(); };
  apps.forEach((a, i) => pad(document.getElementById("sig" + i), a));
  document.querySelectorAll("[data-doc]").forEach(inp => inp.onchange = () => addFiles(inp.dataset.doc, [...inp.files]).then(() => { inp.value = ""; }));
  docs.forEach(drawThumbs);
  $("#agree").onchange = e => { agreed = e.target.checked; };
  document.querySelectorAll("[data-cm]").forEach(b => b.onclick = () => { comms = b.dataset.cm; save(); $("#commsSeg").classList.remove("miss"); document.querySelectorAll("[data-cm]").forEach(x => x.setAttribute("aria-pressed", x === b)); });
  $("#send").onclick = submit;
  if (INV.otp) otpDraw();
}
async function post(path, body) { const r = await fetch(API + path, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) }); const j = await r.json().catch(() => ({})); if (!r.ok) throw new Error(j.error || "Something went wrong (" + r.status + ")"); return j; }
function otpDraw(sent) {
  const box = $("#otpBox"); if (!box) return;
  if (proof) { box.innerHTML = `<p class="okt" style="margin:0">✓ ${esc(INV.otpTo)} confirmed</p>`; return; }
  box.innerHTML = `<p class="lead" style="margin:0 0 8px">We'll SMS a 6-digit code to <b>${esc(INV.otpTo)}</b>, the number your agent has for you. It shows us that you are the person applying.</p>
    ${sent ? `<label class="f">Code from the SMS<input id="otpCode" inputmode="numeric" autocomplete="one-time-code" maxlength="6" placeholder="6 digits"></label><div class="row" style="gap:8px;margin-top:8px"><button type="button" class="btn acc" id="otpOk" style="flex:2">Confirm</button><button type="button" class="btn" id="otpGo" style="flex:1">New code</button></div>`
      : `<button type="button" class="btn wide" id="otpGo">📱 Send me the code</button>`}
    <p class="audit" style="margin-top:8px">Wrong number? Ask your agent to send you a new link.</p>`;
  $("#otpGo").onclick = async () => { const b = $("#otpGo"); b.disabled = true; try { const j = await post("/api/otp", { a: code, reset: !!INV.otpDone && !proof }); INV.otpDone = false; if (j.done) { toast("Already confirmed"); } toast("Code sent. It can take a minute."); otpDraw(true); const c = $("#otpCode"); if (c) c.focus(); } catch (e) { b.disabled = false; toast(e.message, 1); } };
  const ok = $("#otpOk"); if (ok) ok.onclick = async () => { const c = ($("#otpCode").value || "").replace(/\D/g, ""); if (c.length !== 6) return toast("Enter the 6 digits from the SMS", 1); ok.disabled = true;
    try { const j = await post("/api/otp/verify", { a: code, code: c }); proof = j.proof || proof; save(); toast("Cell number confirmed"); otpDraw(); } catch (e) { ok.disabled = false; toast(e.message, 1); } };
}
function pad(cv, s) {
  const box = cv.parentElement, r = box.getBoundingClientRect(), dpr = window.devicePixelRatio || 1;
  cv.width = r.width * dpr; cv.height = r.height * dpr; const x = cv.getContext("2d"); x.scale(dpr, dpr); x.lineWidth = 2.4; x.lineCap = "round"; x.lineJoin = "round"; x.strokeStyle = "#0d1530";
  let on = false, drew = false; const p = e => { const b = cv.getBoundingClientRect(); return [e.clientX - b.left, e.clientY - b.top]; };
  cv.onpointerdown = e => { on = true; cv.setPointerCapture(e.pointerId); const [a, b] = p(e); x.beginPath(); x.moveTo(a, b); };
  cv.onpointermove = e => { if (!on) return; const [a, b] = p(e); x.lineTo(a, b); x.stroke(); drew = true; };
  cv.onpointerup = () => { if (!on) return; on = false; if (drew) { s.sig = cv.toDataURL("image/png"); box.querySelector(".ph").textContent = "Signed"; } };
  const c = document.getElementById(cv.id + "c"); if (c) c.onclick = () => { x.clearRect(0, 0, cv.width, cv.height); s.sig = null; drew = false; box.querySelector(".ph").textContent = "Sign here with your finger"; };
}
async function shrink(f) {
  if (!/^image\//.test(f.type) || f.size < 600000) return f;
  try {
    const img = await createImageBitmap(f), sc = Math.min(1, 1800 / Math.max(img.width, img.height)), c = document.createElement("canvas");
    c.width = Math.round(img.width * sc); c.height = Math.round(img.height * sc); c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
    const b = await new Promise(r => c.toBlob(r, "image/jpeg", 0.82)); return b ? new File([b], f.name.replace(/\.\w+$/, "") + ".jpg", { type: "image/jpeg" }) : f;
  } catch (e) { return f; }
}
async function addFiles(doc, list) {
  for (const f0 of list) {
    if (!/^image\/|application\/pdf/.test(f0.type)) { toast("Only photos and PDF files, please", 1); continue; }
    const f = await shrink(f0); if (f.size > 12e6) { toast(`${f0.name} is too big (max 12 MB)`, 1); continue; }
    (files[doc] = files[doc] || []).push(f);
  }
  drawThumbs(doc);
}
function drawThumbs(doc) {
  const el = document.querySelector(`[data-th="${CSS.escape(doc)}"]`); if (!el) return;
  el.innerHTML = (files[doc] || []).map((f, i) => `<span>✓ ${f.type === "application/pdf" ? "PDF" : "Photo"} ${i + 1} <button type="button" data-rm="${i}">✕</button></span>`).join("");
  el.querySelectorAll("[data-rm]").forEach(b => b.onclick = () => { files[doc].splice(+b.dataset.rm, 1); drawThumbs(doc); });
}
const b64 = f => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(",")[1]); r.onerror = rej; r.readAsDataURL(f); });
async function submit() {
  const co = A.type === "Company", a = apps[0];
  let first = null, n = 0;
  document.querySelectorAll("label.req").forEach(l => { const i = l.querySelector("input,select,textarea"), e = i && !String(i.value || "").trim(); l.classList.toggle("miss", !!e); if (e) { n++; first = first || l; } });
  if (n) { first.scrollIntoView({ behavior: "smooth", block: "center" }); return toast(`${n} field${n > 1 ? "s are" : " is"} still empty (marked in red)`, 1); }
  if (apps.some(p => !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(p.email))) return toast("Please check the email address", 1);
  const miss = [];
  if (INV.pre) {} else if (!A.occupy) miss.push("move-in date"); else if (A.occupy < tomorrow()) return toast("The move-in date must be tomorrow or later", 1);
  if (co && (!A.company.name || !A.company.reg)) miss.push("company name and registration number");
  if (co && !num(A.company.turnover)) miss.push("company turnover");
  apps.forEach((p, i) => { const who = co ? "director" : i ? "co-applicant" : "your";
    if (!p.first || !p.surname) miss.push(`${who} name`); if (!p.idno) miss.push(`${who} ID number`); else if (idCheck(p.idno)) return;
    if (!p.cell && !p.email) miss.push(`${who} cell or email`); if (!co && !num(p.gross)) miss.push(`${who} income`); if (!p.sig) miss.push(`${who} signature`); });
  if (apps.some(p => idCheck(p.idno))) return toast("Please check the ID number", 1);
  if (miss.length) return toast("Still needed: " + miss.join(", "), 1);
  const need = DOCS[co ? "Company" : "Individual"].filter(d => !(files[d] || []).length);
  if (need.length && !confirm(`These documents are missing: ${need.join(", ")}.\n\nSubmit anyway? The agent will ask you for them.`)) return;
  if (!$("#agree").checked) return toast("Please tick that you agree to the consent", 1);
  if (INV.otp && !proof) { $("#otpBox").scrollIntoView({ block: "center" }); return toast("Please confirm your cell number with the SMS code", 1); }
  if (!comms) { $("#commsSeg").classList.add("miss"); $("#commsSeg").scrollIntoView({ block: "center" }); return toast("Please answer Yes or No about future property-related communication", 1); }
  const btn = $("#send"); btn.disabled = true; btn.textContent = "Sending… please keep this page open";
  try {
    const up = [];
    for (const [doc, list] of Object.entries(files)) for (const [i, f] of list.entries()) up.push({ doc, name: `${doc.replace(/[^\w ]/g, "").trim().replace(/\s+/g, "-").toLowerCase()}-${i + 1}.${f.type === "application/pdf" ? "pdf" : "jpg"}`, type: f.type, b64: await b64(f) });
    const body = { a: code, proof, A, apps: apps.map(({ sig, ...p }) => p), sigs: apps.map(p => p.sig.split(",")[1]), files: up, comms: comms === "Yes", consent: co ? TC.company : TC.person, commsText: `${TC.commsQ} Answer: ${comms}` };
    const r = await fetch(API + "/api/app", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(j.error || "Something went wrong (" + r.status + ")");
    try { localStorage.removeItem(KEY); } catch (e) {}
    $("#app").innerHTML = `<div class="stack"><div class="card"><h2>Thank you${a.first ? ", " + esc(a.first.split(" ")[0]) : ""}</h2><p class="lead">Your ${INV.pre ? "pre-qualification application" : `application for <b>${esc(INV.property)}</b>`} has been sent to ${esc(C.office)}. We sent you a confirmation${a.email ? " by email" : ""}.</p><p class="lead">Our Rental Administrator will check it and let you know the outcome. If you have questions, phone the office on 014 592 1629.</p></div></div>`;
    scrollTo(0, 0);
  } catch (e) { btn.disabled = false; btn.textContent = "Submit my application"; toast(/Failed to fetch|NetworkError/i.test(e.message) ? "No connection. Your details are kept; try again when you have signal." : e.message, 1); }
}
start();
})();
