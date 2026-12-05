/* Fills the TPN Residential Lease (Natural Person, v8.7) and signs it.
   Lease.fill(PDFLib, baseBytes, v)  -> unsigned lease bytes (schedule filled + annexure page 20)
   Lease.sign(PDFLib, bytes, slot, sigPng, iniPng, info) -> bytes with that party's signature, date and initials on every page
   slot: "t1" | "t2" | "t3" | "landlord". Coordinates are PDF points on A4 (595 x 842), origin bottom-left. */
(function (root) {
const B = bot => 841.9 - bot + 2; // baseline from pdfplumber "bottom"
// [pageIndex, x, y, width]
const F = {
  landlord: [2, 217, B(127.4), 340], landlord_id: [2, 320, B(151.4), 238], landlord_vat: [2, 320, B(175.5), 238],
  t1_name: [2, 93, 619, 140], t2_name: [2, 244, 619, 140], t3_name: [2, 395, 619, 165],
  t1_id: [2, 93, 571, 140], t2_id: [2, 244, 571, 140], t3_id: [2, 395, 571, 165],
  t1_vat: [2, 93, 523, 140], t2_vat: [2, 244, 523, 140], t3_vat: [2, 395, 523, 165],
  unit: [2, 217, B(368.4), 95], complex: [2, 432, B(368.4), 130], streetno: [2, 217, B(392.5), 95], street: [2, 432, B(392.5), 130],
  suburb: [2, 217, B(416.7), 95], city: [2, 432, B(416.7), 130], province: [2, 217, B(440.7), 95], postal: [2, 432, B(440.7), 130],
  parking_no: [2, 217, B(488.9), 340], store_no: [2, 217, B(537.2), 340], pets_details: [2, 432, B(585.4), 130],
  rent: [2, 228, B(633.5), 330], deposit: [2, 228, B(685.3), 85],
  tb_holder: [3, 217, B(270.9), 340], tb_bank: [3, 217, B(295.1), 340], tb_branch: [3, 217, B(319.2), 340], tb_code: [3, 217, B(343.3), 340], tb_acc: [3, 217, B(367.3), 340], tb_ref: [3, 217, B(391.5), 340],
  agency_ref: [3, 217, B(560.2), 340],
  t_phys: [4, 217, B(101.5), 340], t_postal: [4, 217, B(125.6), 340], t_home: [4, 217, B(149.8), 340], t_work: [4, 217, B(173.9), 340], t_cell: [4, 217, B(198), 340], t_email: [4, 217, B(222.1), 340],
  t_nok: [4, 217, B(246.1), 95], t_nok_cell: [4, 432, B(246.1), 130], pp_cell: [4, 217, B(390.7), 340], pp_email: [4, 217, B(414.9), 340],
  months: [4, 245, B(463.1), 140], effective: [4, 217, B(487.2), 340], termination: [4, 217, B(511.4), 340], key_return: [4, 217, B(607.7), 340],
  max_occ: [4, 217, B(656), 340], vehicles: [4, 217, B(680), 340], occupants: [4, 217, B(704.1), 340], occupant_ids: [4, 217, B(728.2), 340],
  spec1: [5, 93, 565, 468], spec2: [5, 93, 541, 468], spec3: [5, 93, 517, 468]
};
// printed values we replace: [page, x, yBottom, w, h]
const COVER = { key_deposit: [3, 213, 764, 350, 18], admin_fee: [3, 213, 738, 350, 24], insp_in: [3, 213, 687, 350, 17], insp_out: [3, 213, 663, 350, 17], escalation: [3, 213, 640, 350, 17] };
// yes/no ticks: [page, x, baseline]
const TICK = { disc_yes: [2, 343, B(103.3)], disc_no: [2, 392, B(103.3)], parking_yes: [2, 239, B(464.8)], parking_no: [2, 286, B(464.8)], store_yes: [2, 239, B(513)], store_no: [2, 286, B(513)], smoke_yes: [2, 239, B(561.3)], smoke_no: [2, 286, B(561.3)], pets_yes: [2, 239, B(585.4)], pets_no: [2, 283, B(585.4)] };
// signature blocks: page, line y (signature sits on it), dated row baseline
const SIG = { landlord: [17, 454, B(331.7)], t1: [17, 267, B(518.6)], t2: [18, 748, B(49.3)], t3: [18, 574, B(223.9)] };
const INI = { t1: 324, t2: 380, t3: 436, landlord: 492 }; // initial box x 321-550, y 78-106
const clean = s => String(s == null ? "" : s).replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/≤/g, "<=").replace(/≥/g, ">=").replace(/[^\x20-\x7E -ÿ–—•€]/g, "");
async function fonts(doc, PDFLib) { return [await doc.embedFont(PDFLib.StandardFonts.Helvetica), await doc.embedFont(PDFLib.StandardFonts.HelveticaBold)]; }

async function fill(PDFLib, baseBytes, v) {
  const { PDFDocument, rgb } = PDFLib, doc = await PDFDocument.load(baseBytes), [font, bold] = await fonts(doc, PDFLib);
  const pages = doc.getPages(), ink = rgb(0.08, 0.1, 0.25), white = rgb(1, 1, 1), grey = rgb(0.2, 0.2, 0.2);
  const put = (p, x, y, w, s, size) => { s = clean(s); size = size || 9.5; while (size > 6.5 && font.widthOfTextAtSize(s, size) > w) size -= 0.25; while (s.length > 3 && font.widthOfTextAtSize(s, size) > w) s = s.slice(0, -2) + "…"; pages[p].drawText(s, { x, y, size, font, color: ink }); };
  for (const [k, at] of Object.entries(F)) { const val = v[k]; if (val == null || val === "") continue; put(at[0], at[1], at[2], at[3], val); }
  for (const [k, at] of Object.entries(COVER)) {
    if (v[k] == null || v[k] === "") continue; const [p, x, y, w, h] = at;
    pages[p].drawRectangle({ x, y, width: w, height: h, color: white });
    put(p, x + 4, y + (h - 9.5) / 2 + 1.5, w - 8, v[k]);
  }
  for (const k of v.ticks || []) { const t = TICK[k]; if (t) pages[t[0]].drawText("X", { x: t[1], y: t[2], size: 10, font: bold, color: ink }); }
  // annexure: additional special conditions (page 20, continues on 21 if long)
  let pg, y; const annexPages = [];
  const newPage = () => { pg = doc.addPage([595.32, 841.92]); annexPages.push(pg); y = 790; };
  const wrap = (t, x, w, size, f) => { const out = []; let line = ""; for (const wd of clean(t).split(/\s+/)) { const tt = line ? line + " " + wd : wd; if ((f || font).widthOfTextAtSize(tt, size) > w) { out.push(line); line = wd; } else line = tt; } if (line) out.push(line); for (const l of out) { if (y < 120) newPage(); pg.drawText(l, { x, y, size, font: f || font, color: grey }); y -= size + 3.5; } };
  newPage();
  pg.drawText("ANNEXURE: ADDITIONAL SPECIAL CONDITIONS", { x: 40, y, size: 13, font: bold, color: grey }); y -= 16;
  wrap(`Residential Lease Agreement for ${v.premisesLine || "the Premises"} between ${v.landlord || "the Landlord"} and ${[v.t1_name, v.t2_name, v.t3_name].filter(Boolean).join(", ") || "the Tenant"}. This annexure forms part of the Lease Agreement and is referred to in item 1.32. Where it differs from the Schedule, this annexure applies.`, 40, 515, 8.5);
  y -= 10;
  (v.annex || []).forEach(([h, t], i) => { if (y < 150) newPage(); pg.drawText(clean(`${i + 1}. ${h}`), { x: 40, y, size: 9.8, font: bold, color: grey }); y -= 13; wrap(t, 54, 500, 8.8); y -= 7; });
  if (y < 195) newPage();
  pg.drawRectangle({ x: 40, y: 118, width: 515, height: 62, borderColor: rgb(0.7, 0.7, 0.7), borderWidth: 0.6 });
  pg.drawText("Signing record", { x: 46, y: 168, size: 8.5, font: bold, color: grey });
  const total = 19 + annexPages.length;
  annexPages.forEach((p, i) => {
    p.drawRectangle({ x: 321, y: 78, width: 229, height: 28, borderColor: rgb(0.3, 0.3, 0.3), borderWidth: 0.6 });
    p.drawText("Initial", { x: 531.5, y: 70, size: 8, font, color: grey });
    p.drawText(`Page ${20 + i} of ${total} (annexure)`, { x: 40, y: 72, size: 7.5, font: bold, color: rgb(0.5, 0.5, 0.5) });
    p.drawText("CENTURY 21 Rustenburg · Additional special conditions to the Residential Lease Agreement", { x: 40, y: 60, size: 7, font, color: rgb(0.5, 0.5, 0.5) });
  });
  doc.setTitle("Residential Lease Agreement"); doc.setAuthor("CENTURY 21 Rustenburg"); doc.setProducer("C21 Rustenburg office app");
  return doc.save();
}

async function sign(PDFLib, bytes, slot, sigPng, iniPng, info) {
  const { PDFDocument, rgb } = PDFLib, doc = await PDFDocument.load(bytes), [font, bold] = await fonts(doc, PDFLib);
  const pages = doc.getPages(), ink = rgb(0.08, 0.1, 0.25), grey = rgb(0.2, 0.2, 0.2), d = info.date || new Date();
  const [p, lineY, dY] = SIG[slot];
  if (sigPng) { const img = await doc.embedPng(sigPng), sc = Math.min(150 / img.width, 42 / img.height); pages[p].drawImage(img, { x: 40, y: lineY + 2, width: img.width * sc, height: img.height * sc }); }
  const months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  const txt = (x, s, w) => { s = clean(s); let size = 9.5; while (size > 6.5 && font.widthOfTextAtSize(s, size) > w) size -= 0.25; pages[p].drawText(s, { x, y: dY, size, font, color: ink }); };
  txt(143, info.place || "Rustenburg", 120); txt(326, `${d.getDate()} ${months[d.getMonth()]}`, 120); txt(522, String(d.getFullYear()).slice(2), 30);
  if (iniPng) { const img = await doc.embedPng(iniPng), sc = Math.min(50 / img.width, 22 / img.height); for (const pg of pages) pg.drawImage(img, { x: INI[slot], y: 81, width: img.width * sc, height: img.height * sc }); }
  if (info.record) { const order = { t1: 0, t2: 1, t3: 2, landlord: 3 }[slot], last = pages[pages.length - 1]; let s = clean(info.record); while (s.length > 3 && font.widthOfTextAtSize(s, 7.2) > 500) s = s.slice(0, -2) + "…"; last.drawText(s, { x: 46, y: 156 - order * 11, size: 7.2, font, color: grey }); }
  return doc.save();
}
root.Lease = { fill, sign, F, SIG };
if (typeof module !== "undefined") module.exports = root.Lease;
})(typeof window !== "undefined" ? window : globalThis);
