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
let DTAB = "Pending";
// the same deal under another name? (erf or street number plus the street or estate name)
const dKey = t => { const A = String(t || "").toUpperCase(), n = (A.match(/\b\d{1,6}[A-Z]?\b/) || [""])[0], w = (A.match(/[A-Z]{4,}/g) || []).filter(x => !/^(STREET|AVENUE|ROAD|DRIVE|EXTENSION|ESTATE|PARK|UNIT|PORTION|FARM|SECTION|VILLAGE|NATURE|RIDGE)$/.test(x))[0] || ""; return n && w ? n + " " + w : ""; };

async function deals() {
  view = "deals"; cardBack = deals; $("#hSub").textContent = "Deals register"; document.querySelector(".navbar")?.remove();
  mount(`<div class="stack">${adminTabs("deals")}<button class="btn wide" id="dback">← Admin</button>
    <div class="card" id="dnew" hidden><h2 style="font-size:20px">Accepted OTPs to add</h2><p class="lead" style="margin:4px 0 12px">Signed by the buyer and the seller in the app. Once you have sent the OTP to the conveyancer, open it and add it to the register.</p><div class="stack" id="dnewL"></div></div>
    <div class="card"><h2 style="font-size:22px">Deals register</h2><p class="lead" style="margin:4px 0 12px">Every sale from the OTP to registration. The email scan keeps the Bond and Attorney feedback up to date and drafts Rouxne's follow-ups; tap a deal to tick a step yourself.</p>
      <button class="btn acc wide" id="dadd">+ Add a deal by hand</button>
      <nav class="tabs" id="dtab" style="margin-top:12px"></nav>
      <div id="dmonW" hidden><nav class="tabs" id="dmon" style="margin-top:8px"></nav></div>
      <div class="stack" id="dL" style="margin-top:12px"><p class="audit">Loading…</p></div>
      <button class="btn wide" id="dxl" style="margin-top:12px" hidden>Download in Ooba's layout (Excel)</button></div>
    <div class="card" id="dseed" hidden></div><div class="card" id="dseed2" hidden></div></div>`);
  bindTabs(); $("#dback").onclick = adminHub; $("#dadd").onclick = () => dealOpen(null);
  let rows = [];
  try { rows = await dealRows(true); }
  catch (e) { $("#dL").innerHTML = `<p class="err">${/does not exist/i.test(e.message) ? "The Deals register is being set up in the vault. Close the app, open it again, and give it a minute." : "Could not load: " + esc(e.message.slice(0, 140))}</p>`; return; }
  if (view !== "deals") return;
  try {
    const nw = await newOtps(rows);
    if (nw.length && view === "deals") { $("#dnew").hidden = false;
      $("#dnewL").innerHTML = nw.map(o => { const d = oData(o); return `<div class="item" data-no="${o.ID}"><div><b>${esc(String(o.Title || "").split(" – ")[0])}</b><small>${esc(bName(d.B || { type: "Individual", people: [{}] }))} · ${esc(o.AgentName || "")} · ${esc(R(o.OfferPrice))}</small><small>Accepted ${esc(fmtD(o.Modified))} · ${esc(((d.v || {}).fin) || "")}</small></div><span class="pill wait">Add</span></div>`; }).join("");
      document.querySelectorAll("[data-no]").forEach(el => el.onclick = () => dealFromOffer(nw.find(o => o.ID === +el.dataset.no))); }
  } catch (e) { console.warn("accepted OTPs", e); }
  const P = rows.map(r => ({ r, ...dPlan(r) })), stageOf = o => o.x.cancelled || o.r.DealStatus === "Collapsed" ? "Cancelled" : o.p.stage;
  const groups = { Pending: P.filter(o => stageOf(o) === "Pending"), "In transfer": P.filter(o => stageOf(o) === "In transfer"), "Deeds Office": P.filter(o => stageOf(o) === "In the Deeds Office"),
    "Call list": P.filter(o => (o.x.calls || []).length || (o.x.flags || []).some(f => !f.ok)), Registered: P.filter(o => stageOf(o) === "Registered"), Cancelled: P.filter(o => stageOf(o) === "Cancelled") };
  let un = []; try { un = ((await dealMailState()).unmatched || []).filter(u => !rows.some(r => (dData(r).conv || []).includes(u.conv)) && !u.done); } catch (e) {}
  const tabs = [...Object.keys(groups).map(k => [k, groups[k].length]), ["Not matched", un.length], ["By month", 0]];
  if (!tabs.some(t => t[0] === DTAB)) DTAB = "Pending";
  $("#dtab").innerHTML = tabs.map(([k, n]) => `<button type="button" data-dt="${k}" class="${DTAB === k ? "cur" : ""}">${esc(k)}${n ? `<span class="tn"${k === "Call list" || k === "Not matched" ? "" : ' style="background:var(--soft)"'}>${n}</span>` : ""}</button>`).join("");
  document.querySelectorAll("[data-dt]").forEach(b => b.onclick = () => { DTAB = b.dataset.dt; deals(); });
  const open = id => dealOpen(rows.find(r => r.ID === +id));
  const card = o => { const r = o.r, x = o.x, p = o.p, nx = p.next, late = nx && nx.late > 0;
    return `<div class="item deal" data-dl="${r.ID}"><div style="flex:1;min-width:0"><b>${esc(r.Title)}</b><small>${esc(r.AgentName || "")}${r.Buyer ? " · " + esc(r.Buyer) : ""} · ${esc(r.Finance === "Cash" ? "Cash" : finTxt(r) || "Bond")}</small>${pbar(p.progress)}
      ${feedLine(lastOf(x, "bond"), "Bond")}${feedLine(lastOf(x, "att"), "Attorneys")}
      ${nx ? `<small class="${late ? "late" : ""}">Next: ${esc(nx.t)} · due ${esc(shortD(nx.due))}${late ? ` · ${nx.late} working day${nx.late > 1 ? "s" : ""} late` : ""}</small>` : ""}
      ${DTAB === "Call list" ? (x.flags || []).filter(f => !f.ok).map(f => `<small class="late"><b>Check by phone:</b> ${esc(f.t)}</small>`).join("") + (x.calls || []).map(c => `<small><b>Phone ${esc(c.who)}${c.phone ? " " + esc(c.phone) : ""}</b>: ${esc(c.what)}${c.n > 1 ? ` (${c.n} emails unanswered)` : ""}</small>`).join("") : ""}</div>
      <span class="pill">${p.progress}%</span></div>`; };
  const mx = $("#dxl");
  if (DTAB === "Not matched") {
    $("#dL").innerHTML = un.length ? `<p class="audit">Emails about deals that the scan couldn't place. Pick the deal; later emails in the same thread then go there by themselves.</p>` + un.slice().reverse().map(u => `<div class="item ro"><div style="flex:1;min-width:0"><b>${esc(u.subj)}</b><small>${u.out ? "Rouxne to" : "From"} ${esc(u.who)} · ${esc(shortD(u.at))}</small>
      <select data-um="${esc(u.id)}" style="margin-top:8px;width:100%"><option value="">Belongs to…</option>${rows.filter(r => DOPEN(r.DealStatus)).sort((a, b) => String(a.Title).localeCompare(b.Title)).map(r => `<option value="${r.ID}">${esc(r.Title)}</option>`).join("")}<option value="x">Not a deal: hide it</option></select></div></div>`).join("") : `<p class="audit">Nothing waiting. The scan placed every deal email.</p>`;
    document.querySelectorAll("[data-um]").forEach(s => s.onchange = () => dealAssign(un.find(u => u.id === s.dataset.um), s.value, rows));
  } else if (DTAB === "By month") {
    $("#dmonW").hidden = false;
    const months = [...new Set(rows.map(r => ymOf(r.DealDate)).filter(Boolean))].sort().reverse(); if (!months.includes(DMON)) DMON = months[0] || "all";
    $("#dmon").innerHTML = [...months.slice(0, 13).map(m => [m, ymLabel(m)]), ["all", "All"]].map(([k, l]) => `<button type="button" data-dm="${k}" class="${DMON === k ? "cur" : ""}">${esc(l)}</button>`).join("");
    document.querySelectorAll("[data-dm]").forEach(b => b.onclick = () => { DMON = b.dataset.dm; deals(); });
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
}
async function dealSave(logWhat, sent) {
  const v = DL.v;
  if (markMissing()) return toast("Fill in the marked fields first", 1);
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
    if (v.id) await DB.update("Deals", v.id, f); else { const r = await DB.create("Deals", f); v.id = r.ID || r.Id; }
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
