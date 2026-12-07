/* C21 Rustenburg – commercial property: pricing & returns maths and the one-page summary PDF.
   Pure functions (no page or vault access), so the numbers can be tested on their own.
   Everything here is an ESTIMATE for discussion, not a formal valuation. */
(() => {
"use strict";
const n = v => { const x = +String(v ?? "").replace(/[^\d.\-]/g, ""); return isFinite(x) ? x : 0; };
const pct = v => n(v) / 100;

// monthly rent of one unit: the typed monthly rent wins, otherwise m² × rent per m²
const unitRent = u => n(u.rent) || n(u.m2) * n(u.rate);

/* A = { units: [{ name, m2, rate, rent, esc, expiry }], vac, rates, levies, ins, maint, other (all monthly R), mgmt (% of collected rent),
         costEsc (% a year), price, cap (%), bondPct (%), bondRate (% a year), term (years) } */
function calc(A) {
  const units = (A.units || []).filter(u => unitRent(u) > 0);
  const grossM = units.reduce((s, u) => s + unitRent(u), 0), grossA = grossM * 12;
  const vacA = grossA * pct(A.vac), egi = grossA - vacA;
  const fixedM = n(A.rates) + n(A.levies) + n(A.ins) + n(A.maint) + n(A.other), mgmtA = egi * pct(A.mgmt);
  const opexA = fixedM * 12 + mgmtA, noi = egi - opexA;
  const price = n(A.price), cap = pct(A.cap);
  const value = cap > 0 ? noi / cap : 0;
  const grossYield = price > 0 ? grossA / price : 0, netYield = price > 0 ? noi / price : 0;
  const loan = price * pct(A.bondPct), r = pct(A.bondRate) / 12, k = Math.round(n(A.term) * 12);
  const bondM = loan > 0 && k > 0 ? (r > 0 ? loan * r / (1 - Math.pow(1 + r, -k)) : loan / k) : 0;
  const debtA = bondM * 12, equity = price - loan, cashFlow = noi - debtA;
  const coc = equity > 0 ? cashFlow / equity : 0;
  // 5 years: each lease escalates at its own rate; fixed costs at the cost escalation; vacancy and management stay the same %
  const years = [];
  for (let y = 1; y <= 5; y++) {
    const g = units.reduce((s, u) => s + unitRent(u) * 12 * Math.pow(1 + pct(u.esc), y - 1), 0);
    const e = g * (1 - pct(A.vac)), o = fixedM * 12 * Math.pow(1 + pct(A.costEsc), y - 1) + e * pct(A.mgmt), ni = e - o;
    years.push({ y, gross: g, egi: e, opex: o, noi: ni, netYield: price > 0 ? ni / price : 0, cash: ni - debtA });
  }
  // leases that end inside the 5 years (income at risk)
  const now = new Date(A.asOf || Date.now()), lim = new Date(now); lim.setFullYear(lim.getFullYear() + 5);
  const expiring = units.filter(u => u.expiry && new Date(u.expiry) <= lim).map(u => ({ name: u.name || "Unit", expiry: u.expiry, rentM: unitRent(u) }));
  return { units: units.length, grossM, grossA, vacA, egi, fixedM, mgmtA, opexA, noi, value, grossYield, netYield, loan, bondM, debtA, equity, cashFlow, coc, years, expiring };
}

// recent commercial sales from the register as comparables (price per m² of erf size)
function comps(rows, subj, o = {}) {
  const C = { k: 0, id: 1, ext: 2, erf: 3, ptn: 4, unit: 5, stno: 7, street: 8, addr: 9, zoning: 10, category: 11, size: 12, value: 13, lastSale: 14, lastPrice: 15, purchDate: 17, purchPrice: 18 };
  const since = new Date(o.asOf || Date.now()); since.setFullYear(since.getFullYear() - (o.years || 3));
  const sale = r => r[C.lastSale] && r[C.lastPrice] > 0 ? [r[C.lastSale], r[C.lastPrice]] : r[C.purchDate] && r[C.purchPrice] > 0 ? [r[C.purchDate], r[C.purchPrice]] : null;
  const kind = r => /industrial/i.test(r[C.zoning] + " " + r[C.category]) ? "Industrial" : "Business";
  const out = [];
  for (const r of rows) {
    if (subj && String(r[C.id]) === String(subj.id)) continue;
    const s = sale(r); if (!s || new Date(s[0]) < since || !(r[C.size] > 0) || r[C.unit]) continue;
    if (subj && subj.kind && kind(r) !== subj.kind) continue;
    out.push({ k: r[C.k], id: r[C.id], addr: r[C.addr], ext: r[C.ext], zoning: r[C.zoning], size: r[C.size], date: s[0], price: s[1], perM2: s[1] / r[C.size], same: subj ? r[C.k] === subj.k : false, value: r[C.value] });
  }
  const sz = subj && subj.size > 0 ? subj.size : 0;
  out.sort((a, b) => (b.same - a.same) || (sz ? Math.abs(Math.log(a.size / sz)) - Math.abs(Math.log(b.size / sz)) : 0) || (b.date > a.date ? 1 : -1));
  const top = out.slice(0, o.n || 8), m = top.map(x => x.perM2).sort((a, b) => a - b);
  const median = m.length ? (m.length % 2 ? m[(m.length - 1) / 2] : (m[m.length / 2 - 1] + m[m.length / 2]) / 2) : 0;
  return { list: top, median, implied: sz && median ? median * sz : 0 };
}

const th = x => Math.round(x || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ");
const Rz = x => "R " + Math.round(x || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ");
const P = (x, d = 1) => (x * 100).toFixed(d).replace(".", ",") + "%";

// one-page summary PDF (A4). A = inputs, K = calc(A), CP = comps result, meta = { title, addr, erf, zoning, size, municipal, agent, agentEmail, date }
async function pdf(PDFLib, A, K, CP, meta) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const doc = await PDFDocument.create(), pg = doc.addPage([595.28, 841.89]);
  const f = await doc.embedFont(StandardFonts.Helvetica), b = await doc.embedFont(StandardFonts.HelveticaBold);
  const W = 595.28, M = 40, gold = rgb(0.745, 0.686, 0.529), ink = rgb(0.1, 0.1, 0.1), soft = rgb(0.38, 0.38, 0.38), line = rgb(0.85, 0.85, 0.85);
  const clip = (s, w, fn, sz) => { s = String(s ?? "").replace(/[\u00a0\u202f]/g, " ").replace(/[^\x20-\x7e\xa1-\xff\u2013\u2014\u2018\u2019\u201c\u201d\u2022]/g, ""); while (s && fn.widthOfTextAtSize(s, sz) > w) s = s.slice(0, -1); return s; };
  const t = (s, x, y, o = {}) => { const fn = o.b ? b : f, sz = o.s || 9; s = clip(s, o.w || (o.r ? x - M : W - x - M), fn, sz); const xx = o.r ? x - fn.widthOfTextAtSize(s, sz) : x; pg.drawText(s, { x: xx, y, size: sz, font: fn, color: o.c || ink }); };
  let y = 800;
  pg.drawRectangle({ x: 0, y: 812, width: W, height: 30, color: rgb(0.1, 0.1, 0.1) });
  t("CENTURY 21 Rustenburg", M, 822, { b: 1, s: 12, c: gold }); t("Commercial property · investment summary", W - M, 822, { r: 1, s: 10, c: rgb(1, 1, 1) });
  y = 790; t(meta.title || meta.addr || "Commercial property", M, y, { b: 1, s: 15 }); y -= 15;
  t([meta.addr && meta.addr !== meta.title && meta.addr !== meta.erf ? meta.addr : "", meta.erf, meta.zoning, meta.size ? th(meta.size) + " sqm erf" : "", meta.municipal ? "municipal value " + Rz(meta.municipal) : ""].filter(Boolean).join("  ·  "), M, y, { s: 8.5, c: soft }); y -= 12;
  t(`Prepared by ${meta.agent || ""}${meta.agentEmail ? " (" + meta.agentEmail + ")" : ""} · ${meta.date || ""}`, M, y, { s: 8.5, c: soft }); y -= 10;
  const hr = () => { pg.drawLine({ start: { x: M, y }, end: { x: W - M, y }, thickness: 0.6, color: line }); };
  hr(); y -= 18;
  // headline boxes
  const box = (x, w, label, val, sub) => { pg.drawRectangle({ x, y: y - 34, width: w, height: 44, borderColor: line, borderWidth: 0.8 }); t(label, x + 8, y + 1, { s: 7.5, c: soft, w: w - 16 }); t(val, x + 8, y - 14, { b: 1, s: 13, w: w - 16 }); if (sub) t(sub, x + 8, y - 27, { s: 7, c: soft, w: w - 16 }); };
  const bw = (W - 2 * M - 30) / 4;
  box(M, bw, "Asking / offer price", Rz(n(A.price)), n(A.price) ? "" : "not entered");
  box(M + (bw + 10), bw, "Value at " + P(pct(A.cap)) + " cap rate", Rz(K.value), "net income ÷ cap rate");
  box(M + 2 * (bw + 10), bw, "Net yield on price", n(A.price) ? P(K.netYield) : "–", "gross " + (n(A.price) ? P(K.grossYield) : "–"));
  box(M + 3 * (bw + 10), bw, "Cash-on-cash return", n(A.bondPct) ? P(K.coc) : P(K.netYield), n(A.bondPct) ? `with ${n(A.bondPct)}% bond` : "cash purchase");
  y -= 52;
  // two columns: income statement | tenants
  const col = (x, w, title, rows) => { let yy = y; t(title, x, yy, { b: 1, s: 10 }); yy -= 14; for (const [a, v, bold] of rows) { t(a, x, yy, { s: 8.5, w: w - 90, b: bold }); t(v, x + w, yy, { r: 1, s: 8.5, b: bold }); yy -= 12; } return yy; };
  const half = (W - 2 * M - 20) / 2;
  const yl = col(M, half, "Income and costs (year 1)", [
    ["Gross rent (" + K.units + (K.units === 1 ? " unit" : " units") + ")", Rz(K.grossA)],
    ["Less vacancy allowance " + P(pct(A.vac), 0), "– " + Rz(K.vacA)],
    ["Rent collected", Rz(K.egi), 1],
    ["Rates and taxes", "– " + Rz(n(A.rates) * 12)], ["Levies", "– " + Rz(n(A.levies) * 12)], ["Insurance", "– " + Rz(n(A.ins) * 12)],
    ["Maintenance", "– " + Rz(n(A.maint) * 12)], ["Management " + P(pct(A.mgmt), 0), "– " + Rz(K.mgmtA)], ["Other costs", "– " + Rz(n(A.other) * 12)],
    ["Net operating income (NOI)", Rz(K.noi), 1],
    ...(n(A.bondPct) ? [["Bond " + n(A.bondPct) + "% · " + n(A.bondRate) + "% · " + n(A.term) + " yrs", "– " + Rz(K.debtA)], ["Cash flow after bond", Rz(K.cashFlow), 1], ["Own cash in (deposit)", Rz(K.equity)]] : [])]);
  const units = (A.units || []).filter(u => unitRent(u) > 0);
  let yr = col(M + half + 20, half, "Tenants / units", units.slice(0, 10).map(u => [`${u.name || "Unit"}${n(u.m2) ? " · " + th(n(u.m2)) + " sqm" : ""}${n(u.esc) ? " · +" + n(u.esc) + "% pa" : ""}${u.expiry ? " · to " + u.expiry : ""}`, Rz(unitRent(u)) + " pm"]));
  if (units.length > 10) { t(`+ ${units.length - 10} more`, M + half + 20, yr, { s: 8, c: soft }); yr -= 12; }
  if (K.expiring.length) { yr -= 4; t("Leases ending within 5 years: " + K.expiring.map(e => e.name).join(", "), M + half + 20, yr, { s: 8, c: rgb(0.6, 0.2, 0.1), w: half }); yr -= 12; }
  y = Math.min(yl, yr) - 10; hr(); y -= 16;
  // 5-year projection
  t("Five-year projection (leases escalate at their own rate, costs at " + P(pct(A.costEsc), 0) + " a year)", M, y, { b: 1, s: 10 }); y -= 14;
  const cx = [M, M + 150, M + 240, M + 330, M + 410, W - M], bond = n(A.bondPct) > 0;
  ["Year", "Gross rent", "Costs", "NOI", "Net yield", bond ? "After bond" : ""].forEach((h, i) => t(h, cx[i], y, { s: 8, b: 1, r: i > 0, c: soft })); y -= 12;
  for (const r of K.years) { [String(r.y), Rz(r.gross), Rz(r.opex), Rz(r.noi), n(A.price) ? P(r.netYield) : "–", bond ? Rz(r.cash) : ""].forEach((v, i) => t(v, cx[i], y, { s: 8.5, r: i > 0 })); y -= 11; }
  y -= 6; hr(); y -= 16;
  // comparables
  t("Recent commercial sales in the register (last 3 years)", M, y, { b: 1, s: 10 }); y -= 13;
  if (CP && CP.list.length) {
    t(`Median ${Rz(CP.median)} per sqm of erf${CP.implied ? " · at this erf size: about " + Rz(CP.implied) : ""} (land and buildings together, so use as a guide only)`, M, y, { s: 8, c: soft }); y -= 12;
    for (const c of CP.list) { t(c.addr || c.ext, M, y, { s: 8, w: 215 }); t(c.zoning || "", M + 220, y, { s: 8, w: 62, c: soft }); t(String(c.date).slice(0, 10), M + 285, y, { s: 8, c: soft, w: 55 }); t(th(c.size) + " sqm", M + 400, y, { s: 8, r: 1 }); t(Rz(c.price), M + 465, y, { s: 8, r: 1 }); t(Rz(c.perM2) + "/sqm", W - M, y, { s: 8, r: 1 }); y -= 10.5; }
  } else { t("No recent comparable sales found in the register.", M, y, { s: 8, c: soft }); y -= 12; }
  // disclaimer
  y = Math.max(y - 10, 70);
  const disc = "ESTIMATE ONLY – NOT A FORMAL VALUATION. Figures are based on the rents, costs and assumptions entered by the agent and on public valuation-roll and deeds data; they have not been verified. Cap rate, vacancy, escalation and bond terms are assumptions. A registered valuer should value the property for lending or legal purposes. CENTURY 21 Rustenburg (Rustenburg Property Management Services) · 261 Beyers Naude Drive, Rustenburg · 014 592 1629.";
  const words = disc.split(" "); let ln = "";
  for (const w of words) { if (f.widthOfTextAtSize(ln + " " + w, 7.5) > W - 2 * M) { t(ln, M, y, { s: 7.5, c: soft }); y -= 10; ln = w; } else ln = ln ? ln + " " + w : w; }
  if (ln) t(ln, M, y, { s: 7.5, c: soft });
  return doc.save();
}
window.Comm = { calc, comps, pdf, unitRent };
})();
