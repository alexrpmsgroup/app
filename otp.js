/* Fills the CENTURY 21 Rustenburg Offer to Purchase (otp-2026.pdf, 19 pages, flattened) for wet-ink signing.
   Uses pdf-lib. Positions below are taken from the template: [page (1-based), x, top, width], where
   "top" is the top of the label text on that row (PDF origin top-left); line fields use the dotted line's top. */
(function (root) {
"use strict";
const H = 841.92;
// table cells: text sits on the label's row
const T = {
  // page 1 — parties
  s1_name: [1, 254, 252, 296], s1_id: [1, 254, 270, 118], s1_tax: [1, 436, 270, 115],
  s2_name: [1, 254, 288, 296], s2_id: [1, 254, 306, 118], s2_tax: [1, 436, 306, 115],
  sj_name: [1, 254, 324, 296], sj_reg: [1, 254, 342, 118], sj_tax: [1, 436, 342, 115],
  p1_name: [1, 254, 406, 296], p1_id: [1, 254, 424, 118], p1_tax: [1, 436, 424, 115],
  p2_name: [1, 254, 442, 296], p2_id: [1, 254, 460, 118], p2_tax: [1, 436, 460, 115],
  pj_name: [1, 254, 478, 296], pj_reg: [1, 254, 496, 118], pj_tax: [1, 436, 496, 115],
  // page 1 — property
  erf: [1, 256, 571, 294], township: [1, 256, 590, 294], address: [1, 256, 608, 294], size: [1, 256, 626, 294],
  rates: [1, 256, 644, 100], hoa: [1, 455, 644, 95], unit: [1, 256, 680, 110], door: [1, 436, 680, 115],
  scheme: [1, 256, 698, 294], levies: [1, 256, 716, 294], euse: [1, 256, 734, 294],
  // page 1 — "represented and authorised by" line for a company or trust (line under the party table)
  rep_seller: [1, 108, 364, 415], rep_buyer: [1, 108, 518, 415],
  // page 2 — price, deposit, bond
  price: [2, 210, 171, 340], price_w: [2, 210, 189, 340], dep: [2, 210, 207, 340], dep_w: [2, 210, 225, 340],
  bal: [2, 210, 243, 340], bal_w: [2, 210, 261, 340], bond: [2, 210, 523, 340], bond_w: [2, 210, 541, 340],
  // page 3 — purchaser's own property (subject to sale)
  sub_erf: [3, 256, 456, 294], sub_town: [3, 256, 475, 294], sub_addr: [3, 256, 493, 294], sub_unit: [3, 256, 528, 294], sub_scheme: [3, 256, 546, 294],
  // page 5 — occupation
  occ_date: [5, 272, 324, 250], occ_rent: [5, 272, 342, 250],
  // page 13 — acceptance deadline
  acc_date: [13, 160, 214, 150], acc_time: [13, 362, 214, 150],
  // page 14 — purchaser information
  b1_first: [14, 206, 199, 345], b1_sur: [14, 206, 220, 185], b1_dob: [14, 446, 220, 106], b1_id: [14, 206, 242, 142], b1_tax: [14, 446, 242, 106],
  b1_email: [14, 206, 264, 185], b1_cell: [14, 446, 264, 106], b1_addr: [14, 206, 364, 345],
  b2_first: [14, 206, 427, 345], b2_sur: [14, 206, 448, 185], b2_dob: [14, 446, 448, 106], b2_id: [14, 206, 470, 142], b2_tax: [14, 446, 470, 106],
  b2_email: [14, 206, 492, 185], b2_cell: [14, 446, 492, 106], b2_addr: [14, 206, 592, 345],
  fin_name: [14, 156, 707, 395], fin_inst: [14, 156, 728, 395], fin_email: [14, 156, 750, 230], fin_cell: [14, 446, 750, 106],
  // page 15 — seller information
  v1_first: [15, 206, 190, 345], v1_sur: [15, 206, 211, 185], v1_dob: [15, 446, 211, 106], v1_id: [15, 206, 233, 142], v1_tax: [15, 446, 233, 106],
  v1_email: [15, 206, 254, 185], v1_cell: [15, 446, 254, 106], v1_addr: [15, 206, 355, 345],
  v2_first: [15, 206, 417, 345], v2_sur: [15, 206, 439, 185], v2_dob: [15, 446, 439, 106], v2_id: [15, 206, 461, 142], v2_tax: [15, 446, 461, 106],
  v2_email: [15, 206, 482, 185], v2_cell: [15, 446, 482, 106], v2_addr: [15, 206, 582, 345],
  conv_name: [15, 156, 648, 205], conv_firm: [15, 384, 648, 166], conv_email: [15, 156, 670, 215], conv_tel: [15, 386, 670, 165],
  bh_bank: [15, 178, 729, 372], bh_acc: [15, 177, 750, 373],
};
// dotted / underscored write-in lines: [page, x, lineTop, width]
const LN = {
  dep_days: [2, 112, 363, 56],
  cond_date1: [3, 288, 612, 140], cond_date2: [3, 133, 647, 185],
  levies_special: [6, 110, 343, 410],
  lease_tenant: [8, 258, 631, 262], lease_exp: [8, 258, 643, 262], lease_rent: [8, 258, 655, 262],
  brokerage: [9, 126, 352, 112],
  split_c21: [9, 380, 695, 140], agency2: [9, 178, 713, 150], split_2: [9, 380, 713, 140],
  annexA_prop: [16, 84, 283, 274],
  b_seller1: [19, 86, 212, 392], b_seller2: [19, 86, 234, 392], b_prop: [19, 74, 288, 226],
  b_price: [19, 152, 355, 155], b_brok: [19, 152, 377, 155], b_nett: [19, 152, 399, 155],
};
// multi-line areas: [page, x, width, [lineTops...]]
const AREA = {
  plans: [9, 110, 410, [186, 205]],
  removed: [8, 125, 392, [273, 291, 309, 328]],
  included: [8, 125, 392, [369, 387, 405, 424]],
  special: [12, 110, 410, [537, 555, 572, 590, 607, 624, 642, 660, 677, 695, 712, 729, 747, 765]],
  disc_notes: [17, 76, 474, [647, 661, 674, 688, 702, 716, 729, 743]],
};
// tick boxes (☐ glyph left/top)
const BOX = {
  vat_inc: [2, 195, 287], vat_exc: [2, 288, 287], vat_na: [2, 396, 287],
  occ_before: [5, 108, 270], occ_reg: [5, 108, 283],
};
const MAR = ["unmarried", "icop", "anc", "customary", "muslim", "foreign"], RES = ["citizen", "pr", "abroad", "temporary", "asylum", "foreigner"];
const MARX = [[208, 0], [260, 0], [369, 0], [208, 1], [302, 1], [376, 1]], RESX = [[208, 0], [260, 0], [350, 0], [208, 1], [298, 1], [372, 1]];
for (const [who, pg, m1, m2, r1, r2] of [["b1", 14, 287, 302, 326, 341], ["b2", 14, 515, 529, 554, 569], ["v1", 15, 278, 292, 317, 331], ["v2", 15, 506, 520, 545, 559]]) {
  MAR.forEach((m, i) => BOX[`${who}_m_${m}`] = [pg, MARX[i][0], MARX[i][1] ? m2 : m1]);
  RES.forEach((m, i) => BOX[`${who}_r_${m}`] = [pg, RESX[i][0], RESX[i][1] ? r2 : r1]);
}
// Annexure A statements (page 17): YES / NO / N/A column centres and row centres (11 statements, PPRA order)
const DCOL = { yes: 413, no: 460.5, na: 514 }, DROW = [191.5, 218, 251.5, 292, 325.5, 379, 432.5, 459.5, 493, 546, 599.5];
// "Delete if not applicable" clauses: [page, heading top, heading end x, block end top]
const NAB = { solar: [6, 575, 361, 736], gas: [7, 153, 315, 210], efence: [7, 222, 355, 268], borehole: [7, 280, 350, 510] };
// "SALE or REGISTRATION": strike the one that does not apply (page 3)
const STRIKE = { sale: [3, 260, 287, 437], registration: [3, 298, 369, 437] };

function wrap(font, s, size, max) {
  const out = [];
  for (const para of String(s).split(/\n/)) {
    let t = para.trim(); if (!t) { out.push(""); continue; }
    while (t) { let n = t.length; while (n > 1 && font.widthOfTextAtSize(t.slice(0, n), size) > max) n--; const cut = n < t.length && t.lastIndexOf(" ", n) > 0 ? t.lastIndexOf(" ", n) : n; out.push(t.slice(0, cut)); t = t.slice(cut).trim(); }
  }
  return out;
}

/* vals: keys of T / LN / AREA; marks: keys of BOX, "d<i>_<yes|no|na>" for the disclosure, "strike_sale" / "strike_registration";
   opt.agent {name, ppra}: written over the practitioner name and PPRA number in the page header when it is not the principal. */
/* Adaptive layout: pages 1, 14 and 15 are rebuilt from pieces of the original page, so the party tables and the
   information sheets show only the people (or the entity and its representative) that are on this offer.
   L = { sellers: party, buyers: party }, party = { people: [{ name, id, tax }] } or { entity: { kind, name, reg, tax, rep, repId, cap } }.
   Returns how far later fields moved: { p1: dy for the property section, p14: dy, p15: dy for the section after the co-party }. */
async function layout(doc, PDFLib, font, bold, L) {
  const { rgb } = PDFLib, W = 595.32, grey = rgb(0.65, 0.65, 0.65), black = rgb(0, 0, 0), ink = rgb(0.05, 0.1, 0.35);
  const src = doc.getPages();
  const piece = async (np, sp, top, bottom, destTop) => { const e = await doc.embedPage(sp, { left: 0, right: W, top: H - top, bottom: H - bottom }); np.drawPage(e, { x: 0, y: H - destTop - (bottom - top), width: W, height: bottom - top }); };
  const fit = (s, max, size, f = font) => { s = String(s || ""); while (size > 6 && f.widthOfTextAtSize(s, size) > max) size -= 0.25; return [s, size]; };
  // additional signatory of an entity: the heir / family member who signs with the executor, or a second director / trustee
  const addLab = e => e.kind === "estate" ? "HEIR / FAMILY MEMBER" : "SECOND SIGNATORY";
  const ENT = { company: ["COMPANY / CC NAME:", "REGISTRATION NUMBER:"], trust: ["TRUST NAME:", "MASTER'S REF. (IT NO.):"], estate: ["ESTATE LATE:", "ESTATE NO. (MASTER):"] };
  // rows for one party on page 1: [label, value, taxValue|null]
  const rows = (party, who) => {
    if (party.entity) { const e = party.entity, lb = ENT[e.kind] || ENT.company;
      const r = [[lb[0], e.name], [lb[1], e.reg, e.tax || ""], ["REPRESENTED BY:", e.rep], ["REPRESENTATIVE ID NO.:", e.repId], ["CAPACITY / AUTHORITY:", e.cap]];
      if (e.add && e.add.name) r.push([addLab(e) + ":", e.add.name + (e.add.cap ? " – " + e.add.cap : "")], [addLab(e) + " ID NO.:", e.add.id]);
      return r; }
    const ps = party.people.length ? party.people : [{}]; const out = [];
    ps.forEach((p, i) => { const n = ps.length > 1 ? `${who} ${i + 1}` : who; out.push([`${n} – NAME:`, p.name], [`${n} – ID NUMBER:`, p.id, p.tax || ""]); });
    return out;
  };
  const sR = rows(L.sellers, "SELLER"), bR = rows(L.buyers, "PURCHASER");
  let rh = 18; const extra = (sR.length + bR.length) * rh - 216; if (extra > 12) rh = Math.max(14, 18 - (extra - 12) / (sR.length + bR.length));
  const table = (np, top, R) => {
    R.forEach(([lab, val, tax], i) => { const t = top + i * rh, y = H - t;
      np.drawLine({ start: { x: 102, y }, end: { x: 554, y }, thickness: 0.6, color: grey });
      np.drawLine({ start: { x: 102, y }, end: { x: 102, y: y - rh }, thickness: 0.6, color: grey });
      np.drawLine({ start: { x: 249, y }, end: { x: 249, y: y - rh }, thickness: 0.6, color: grey });
      np.drawLine({ start: { x: 554, y }, end: { x: 554, y: y - rh }, thickness: 0.6, color: grey }); // closed on the right (Alex, 8 Dec 2026)
      if (tax != null) for (const xx of [380, 430]) np.drawLine({ start: { x: xx, y }, end: { x: xx, y: y - rh }, thickness: 0.6, color: grey });
      const by = y - rh + (rh - 7) / 2 + 0.5; let [s, z] = fit(lab, 136, 9.2); np.drawText(s, { x: 108, y: by, size: z, font, color: black });
      if (tax != null) { np.drawText("TAX NO:", { x: 384, y: by, size: 9.2, font, color: black }); if (tax) { [s, z] = fit(tax, 112, 9); np.drawText(s, { x: 436, y: by, size: z, font, color: ink }); } }
      if (val) { [s, z] = fit(val, tax != null ? 126 : 298, 9); np.drawText(s, { x: 254, y: by, size: z, font, color: ink }); } });
    const b = top + R.length * rh; np.drawLine({ start: { x: 102, y: H - b }, end: { x: 554, y: H - b }, thickness: 0.6, color: grey }); return b;
  };
  // page 1
  const p1 = doc.insertPage(1, [W, H]);
  await piece(p1, src[0], 0, 243, 0);
  let cur = table(p1, 244, sR);
  await piece(p1, src[0], 353, 397, cur + 1); cur = cur + 1 + 44;
  cur = table(p1, cur + 1, bR);
  await piece(p1, src[0], 507, 762, cur + 1); const dy1 = cur + 1 - 507;
  await piece(p1, src[0], 768, 842, 768);
  doc.removePage(0);
  // pages 14 and 15: drop the co-party section, or put the entity block in its place
  const sheet = async (idx, party, cut, rest) => {
    const pp = party.entity ? null : party.people; if (pp && pp.length >= 2) return 0;
    const sp = doc.getPages()[idx], np = doc.insertPage(idx + 1, [W, H]);
    await piece(np, sp, 0, cut[0], 0);
    let t = cut[0] + 6;
    if (party.entity) { const e = party.entity, lb = ENT[e.kind] || ENT.company;
      np.drawText((e.kind === "estate" ? "DECEASED ESTATE" : e.kind === "trust" ? "TRUST" : "COMPANY / CC") + " – REPRESENTED AND AUTHORISED BY:", { x: 72, y: H - t - 10, size: 10, font: bold, color: black }); t += 22;
      const er = [[lb[0].replace(":", ""), e.name], [lb[1].replace(":", ""), e.reg], ["REPRESENTED BY", e.rep], ["ID NUMBER", e.repId], ["CAPACITY / AUTHORITY", e.cap]];
      if (e.add && e.add.name) er.push([addLab(e), e.add.name + (e.add.cap ? " – " + e.add.cap : "")], [addLab(e) + " – ID NO.", e.add.id]);
      for (const [lab, val] of er) {
        np.drawRectangle({ x: 82, y: H - t - 21.5, width: 472, height: 21.5, borderColor: grey, borderWidth: 0.7 }); np.drawLine({ start: { x: 203, y: H - t }, end: { x: 203, y: H - t - 21.5 }, thickness: 0.7, color: grey });
        let [s, z] = fit(lab, 112, 8.6); np.drawText(s, { x: 88, y: H - t - 14, size: z, font, color: black });
        if (val) { [s, z] = fit(val, 344, 9); np.drawText(s, { x: 207, y: H - t - 14, size: z, font, color: ink }); } t += 21.5; }
      t += 12; }
    await piece(np, sp, rest[0], rest[1], t); await piece(np, sp, 768, 842, 768);
    doc.removePage(idx); return t - rest[0];
  };
  const d14 = await sheet(13, L.buyers, [386, 618], [618, 768]), d15 = await sheet(14, L.sellers, [376, 610], [610, 768]);
  // page 13: one signing block per party, in the order and with the labels of page 1 (Alex, 8 Dec 2026)
  const after = await sigPage(doc, PDFLib, font, bold, L, ENT, addLab, fit, piece);
  return { p1: dy1, p14: d14, p15: d15, rh, after };
}
// who signs for one side: people as on page 1; an entity's representative, plus its additional signatory if there is one
function signers(party, who) {
  if (party.entity) { const e = party.entity, est = e.kind === "estate", on = est ? "Estate late " + (e.name || "") : "for and on behalf of " + (e.name || "");
    const out = [{ name: e.rep, cap: [e.cap || (est ? "Executor, duly authorised" : "Duly authorised"), on] }];
    if (e.add && e.add.name) out.push({ name: e.add.name, cap: [e.add.cap || (est ? "Heir / family member" : "Duly authorised"), on] });
    return out.map((x, i) => ({ ...x, lab: out.length > 1 ? `${who} ${i + 1}` : who })); }
  const ps = (party.people || []).filter(p => p.name); const list = ps.length ? ps : [{ name: "" }];
  return list.map((p, i) => ({ name: p.name, cap: [], lab: list.length > 1 ? `${who} ${i + 1}` : who }));
}
async function sigPage(doc, PDFLib, font, bold, L, ENT, addLab, fit, piece) {
  const { rgb } = PDFLib, W = 595.32, black = rgb(0, 0, 0), ink = rgb(0.05, 0.1, 0.35), dash = rgb(0.62, 0.62, 0.62), white = rgb(1, 1, 1);
  const sp = doc.getPages()[12];
  const E = async (top, bottom) => ({ e: await doc.embedPage(sp, { left: 0, right: W, top: H - top, bottom: H - bottom }), h: bottom - top });
  const P = { head: await E(0, 132), acc: await E(132, 286), thus: await E(286, 318), signedAt: await E(330, 354), accepted: await E(426, 448), rest: await E(544, 736), foot: await E(768, 842) };
  const draw = (pg, p, t) => pg.drawPage(p.e, { x: 0, y: H - t - p.h, width: W, height: p.h });
  const B = signers(L.buyers, "PURCHASER"), S = signers(L.sellers, "SELLER");
  // a row = the "Signed at … On this … Day of … 20 …" line and up to two signature lines next to each other
  const wr = (txt, w, z) => { const out = []; let ln = ""; for (const wd of String(txt || "").split(/\s+/)) { const t = ln ? ln + " " + wd : wd; if (font.widthOfTextAtSize(t, z) > w && ln) { out.push(ln); ln = wd; } else ln = t; } if (ln) out.push(ln); return out; };
  const capLines = x => x.cap.flatMap(c => wr(c, 130, 7.4)).slice(0, 4);
  const rowH = r => 24 + 40 + 24 + Math.max(0, ...r.map(x => capLines(x).length)) * 9.5;
  const pairs = a => { const o = []; for (let i = 0; i < a.length; i += 2) o.push(a.slice(i, i + 2)); return o; };
  const items = [["p", P.thus, P.thus.h]];
  for (const r of pairs(B)) items.push(["r", r, rowH(r)]);
  items.push(["p", P.accepted, P.accepted.h + 6]);
  for (const r of pairs(S)) items.push(["r", r, rowH(r)]);
  items.push(["p", P.rest, P.rest.h]);
  const row = (pg, r, t) => {
    draw(pg, P.signedAt, t); const ly = H - (t + 24 + 40);
    r.forEach((x, i) => { const x0 = i ? 372.5 : 215, x1 = i ? 511 : 347.5;
      pg.drawLine({ start: { x: x0, y: ly }, end: { x: x1, y: ly }, thickness: 0.6, color: dash, dashArray: [2.2, 2] });
      pg.drawText(x.lab, { x: x0 + 4, y: ly - 10, size: 9.2, font: bold, color: black });
      let yy = ly - 21; if (x.name) { const [s, z] = fit(x.name, x1 - x0, 8.8); pg.drawText(s, { x: x0 + 4, y: yy, size: z, font, color: ink }); }
      for (const c of capLines(x)) { yy -= 9.5; pg.drawText(c, { x: x0 + 4, y: yy, size: 7.4, font, color: ink }); } });
  };
  // page 13 itself (rebuilt in place); what does not fit goes on a "13A" page after it, added once the form is filled
  const np = doc.insertPage(13, [W, H]); draw(np, P.head, 0); draw(np, P.acc, 132);
  let t = 286, i = 0;
  for (; i < items.length; i++) { const [k, v, h] = items[i]; if (t + h > 764) break; k === "p" ? draw(np, v, t + (v === P.accepted ? 6 : 0)) : row(np, v, t); t += h; }
  draw(np, P.foot, 768); doc.removePage(12);
  const left = items.slice(i);
  if (!left.length) return null;
  return () => { const xp = doc.insertPage(13, [W, H]); draw(xp, P.head, 0); let tt = 150;
    xp.drawText("SIGNATURES (CONTINUED)", { x: 72, y: H - 146, size: 10, font: bold, color: black });
    for (const [k, v, h] of left) { k === "p" ? draw(xp, v, tt + (v === P.accepted ? 6 : 0)) : row(xp, v, tt); tt += h; }
    draw(xp, P.foot, 768); xp.drawRectangle({ x: 70, y: H - 792, width: 80, height: 16, color: white });
    xp.drawText("PAGE 13A OF 19", { x: 72, y: H - 788.5, size: 10, font, color: black }); };
}
async function fill(PDFLib, baseBytes, vals, marks, opt = {}) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const doc = await PDFDocument.load(baseBytes);
  const font = await doc.embedFont(StandardFonts.Helvetica), bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const LY = opt.layout ? await layout(doc, PDFLib, font, bold, opt.layout) : null;
  const pages = doc.getPages(), ink = rgb(0.05, 0.1, 0.35), white = rgb(1, 1, 1), over = [];
  // with the adaptive layout: party rows are drawn by layout(); later fields on pages 1, 14 and 15 move with their section
  const PARTY = /^(s[12j]_|p[12j]_|rep_)/, REST14 = /^fin_/, REST15 = /^(conv_|bh_)/, CO = /^(b2_|v2_)/;
  const shiftT = (k, p, t) => !LY ? t : p === 1 && t >= 520 ? t + LY.p1 : p === 14 && REST14.test(k) ? t + LY.p14 : p === 15 && REST15.test(k) ? t + LY.p15 : t;
  const skip = k => LY && (PARTY.test(k) || (CO.test(k) && (k[0] === "b" ? LY.p14 : LY.p15) !== 0));
  const put = (pg, x, y, s, max, size = 9) => {
    s = String(s); while (size > 6 && font.widthOfTextAtSize(s, size) > max) size -= 0.25;
    if (font.widthOfTextAtSize(s, size) > max) { over.push(s); while (s.length > 3 && font.widthOfTextAtSize(s + "…", size) > max) s = s.slice(0, -1); s += "…"; }
    pages[pg - 1].drawText(s, { x, y, size, font, color: ink });
  };
  for (const [k, v] of Object.entries(vals || {})) {
    if (v == null || v === "") continue;
    if (skip(k)) continue;
    if (T[k]) { const [p, x, t, w] = T[k]; put(p, x, H - shiftT(k, p, t) - 8.6, v, w); }
    else if (LN[k]) { const [p, x, t, w] = LN[k]; put(p, x, H - t + 2, v, w); }
    else if (AREA[k]) {
      const [p, x, w, tops] = AREA[k]; let size = 9, lines = wrap(font, v, size, w);
      while (lines.length > tops.length && size > 7) { size -= 0.5; lines = wrap(font, v, size, w); }
      if (lines.length > tops.length) { lines = lines.slice(0, tops.length - 1).concat("(continued on the annexure at the back)"); (opt.cont = opt.cont || []).push([k, v]); }
      lines.forEach((ln, i) => ln && pages[p - 1].drawText(ln, { x, y: H - tops[i] + 2, size, font, color: ink }));
    }
  }
  // four small boxes for wet-ink initials: purchaser 1 and 2, seller 1 and 2
  const initials = (pg, x, y, w = 27) => ["P1", "P2", "S1", "S2"].forEach((l, i) => { const bx = x + i * w; pg.drawRectangle({ x: bx, y, width: w - 3, height: 13, borderColor: ink, borderWidth: 0.7 }); pg.drawText(l, { x: bx + 1.5, y: y + 14.5, size: 5, font, color: ink }); });
  for (const m of marks || []) {
    let d = /^d(\d+)_(yes|no|na)$/.exec(m);
    if (d) { const y = H - DROW[+d[1]] - 3.4; pages[16].drawText("X", { x: DCOL[d[2]] - 3.3, y, size: 10, font: bold, color: ink }); continue; }
    d = /^na_(\w+)$/.exec(m);
    if (d && NAB[d[1]]) { const [p, t, hx, end] = NAB[d[1]], pg = pages[p - 1], y0 = H - t - 12, y1 = H - end;
      pg.drawLine({ start: { x: 90, y: y0 }, end: { x: 523, y: y1 }, thickness: 1, color: ink }); pg.drawLine({ start: { x: 90, y: y1 }, end: { x: 523, y: y0 }, thickness: 1, color: ink });
      pg.drawLine({ start: { x: 90, y: H - t - 4 }, end: { x: hx, y: H - t - 4 }, thickness: 0.9, color: ink });
      pg.drawText("NOT APPLICABLE", { x: hx + 5, y: H - t - 8.2, size: 8, font: bold, color: ink }); initials(pg, 438, H - t - 10); continue; }
    if (m === "init_subj") { initials(pages[2], 66, H - 437 - 10, 24); continue; }
    d = /^strike_(sale|registration)$/.exec(m);
    if (d) { const [p, x0, x1, t] = STRIKE[d[1]], y = H - t - 5; pages[p - 1].drawLine({ start: { x: x0, y }, end: { x: x1, y }, thickness: 1.2, color: ink }); continue; }
    if (LY && /^(b2|v2)_/.test(m) && (m[0] === "b" ? LY.p14 : LY.p15) !== 0) continue;
    const b = BOX[m]; if (b) pages[b[0] - 1].drawText("X", { x: b[1] + 1.4, y: H - b[2] - 8.4, size: 9.5, font: bold, color: ink });
  }
  // company / trust / deceased estate: a neat "represented and authorised by" block in place of the co-purchaser / co-seller section
  for (const [pgNo, blk] of Object.entries(LY ? {} : opt.blocks || {})) {
    const area = { 14: [390, 618], 15: [380, 609] }[pgNo]; if (!area || !blk) continue;
    const pg = pages[+pgNo - 1], black = rgb(0, 0, 0);
    pg.drawRectangle({ x: 66, y: H - area[1], width: 495, height: area[1] - area[0], color: white });
    pg.drawText(blk.title, { x: 72, y: H - area[0] - 12, size: 9.5, font: bold, color: black });
    let t = area[0] + 24;
    for (const [lab, val] of blk.rows) {
      pg.drawRectangle({ x: 82, y: H - t - 21.5, width: 472, height: 21.5, borderColor: black, borderWidth: 0.7 });
      pg.drawLine({ start: { x: 203, y: H - t }, end: { x: 203, y: H - t - 21.5 }, thickness: 0.7, color: black });
      pg.drawText(lab, { x: 88, y: H - t - 14, size: 8.5, font: bold, color: black });
      if (val) { let s = String(val), z = 9; while (z > 6 && font.widthOfTextAtSize(s, z) > 344) z -= 0.25; pg.drawText(s, { x: 207, y: H - t - 14, size: z, font, color: ink }); }
      t += 21.5;
    }
  }
  // classic layout: the original party tables on page 1 are open on the right; close them (Alex, 8 Dec 2026)
  if (!LY) for (const [a, b] of [[244, 352], [398.3, 506.3]]) pages[0].drawLine({ start: { x: 553.9, y: H - a }, end: { x: 553.9, y: H - b }, thickness: 0.6, color: rgb(0.65, 0.65, 0.65) });
  if (LY && LY.after) LY.after(); // signature page overflow ("13A"), after the form is filled so page numbers above stay right
  // header on every page: practitioner name and PPRA number
  if (opt.agent && opt.agent.name && !/^alex conradie$/i.test(opt.agent.name.trim())) {
    for (const pg of doc.getPages()) {
      pg.drawRectangle({ x: 297, y: H - 86.5, width: 160, height: 11.6, color: white });
      pg.drawRectangle({ x: 297, y: H - 115.4, width: 60, height: 11.6, color: white });
      let s = opt.agent.name, size = 10; while (size > 6 && font.widthOfTextAtSize(s, size) > 155) size -= 0.25;
      pg.drawText(s, { x: 298, y: H - 83.6, size, font, color: rgb(0, 0, 0) });
      if (opt.agent.ppra) { let t = String(opt.agent.ppra), z = 10; while (z > 6 && font.widthOfTextAtSize(t, z) > 58) z -= 0.25; pg.drawText(t, { x: 298, y: H - 112.4, size: z, font, color: rgb(0, 0, 0) }); }
    }
  }
  // continuation page for anything that did not fit
  if (opt.cont && opt.cont.length) {
    const NAMES = { special: "24. Special conditions (continued)", removed: "12.1.3 Items removed by the seller (continued)", included: "12.1.4 Items included in the sale (continued)", plans: "14. Building plans (continued)", disc_notes: "Annexure A – Additional information (continued)" };
    const pg = doc.addPage([595.32, 841.92]); let y = 780;
    pg.drawText("ANNEXURE C – CONTINUATION", { x: 72, y, size: 13, font: bold, color: rgb(0, 0, 0) }); y -= 16;
    pg.drawText("Forms part of the Offer to Purchase. Initial at the foot of this page.", { x: 72, y, size: 9, font, color: rgb(0.3, 0.3, 0.3) }); y -= 24;
    for (const [k, v] of opt.cont) {
      pg.drawText(NAMES[k] || k, { x: 72, y, size: 10, font: bold, color: rgb(0, 0, 0) }); y -= 14;
      for (const ln of wrap(font, v, 9.5, 450)) { pg.drawText(ln, { x: 72, y, size: 9.5, font, color: ink }); y -= 13; }
      y -= 10;
    }
    pg.drawText("Initials:   ________   ________   ________   ________   ________", { x: 72, y: 60, size: 9, font, color: rgb(0, 0, 0) });
  }
  doc.setTitle("Offer to Purchase" + (opt.title ? " – " + opt.title : "")); doc.setAuthor("CENTURY 21 Rustenburg"); doc.setProducer("C21 Rustenburg office app");
  return { bytes: await doc.save(), over };
}

// Rand amount in words, as conveyancers expect: "One Million Two Hundred and Fifty Thousand Rand"
function words(n) {
  n = Math.round(Number(n) || 0); if (!n) return "";
  const U = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"];
  const TT = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];
  const h = x => { const a = Math.floor(x / 100), r = x % 100, t = r < 20 ? U[r] : TT[Math.floor(r / 10)] + (r % 10 ? "-" + U[r % 10] : ""); return [a ? U[a] + " Hundred" : "", a && r ? "and" : "", t].filter(Boolean).join(" "); };
  const parts = []; const sc = [[1e9, "Billion"], [1e6, "Million"], [1e3, "Thousand"]];
  for (const [v, nm] of sc) if (n >= v) { parts.push(h(Math.floor(n / v)) + " " + nm); n %= v; }
  if (n) parts.push((parts.length && n < 100 ? "and " : "") + h(n));
  return parts.join(" ") + " Rand";
}
root.OTP = { fill, words, T, LN, AREA, BOX };
if (typeof module !== "undefined") module.exports = root.OTP;
})(typeof window !== "undefined" ? window : globalThis);
