/* Fills the branded CENTURY 21 Rustenburg mandates (mandate-open.pdf / mandate-sole.pdf)
   with the listing intake and places the initials and signatures. Uses pdf-lib.
   Field positions come from hidden markers in the templates (PDF points, origin bottom-left). */
(function (root) {
"use strict";
const POS = {"open":{"s1_name":{"p":0,"x":161.6,"y":646.3},"s1_id":{"p":0,"x":405.2,"y":646.3},"s1_cell":{"p":0,"x":161.6,"y":627.3},"s1_email":{"p":0,"x":405.2,"y":627.3},"s2_name":{"p":0,"x":161.6,"y":588.6},"s2_id":{"p":0,"x":405.2,"y":588.6},"s2_cell":{"p":0,"x":161.6,"y":569.6},"s2_email":{"p":0,"x":405.2,"y":569.6},"co_name":{"p":0,"x":161.6,"y":530.9},"co_reg":{"p":0,"x":161.6,"y":511.9},"co_vat":{"p":0,"x":405.2,"y":511.9},"co_signatory":{"p":0,"x":161.6,"y":492.9},"co_capacity":{"p":0,"x":405.2,"y":492.9},"co_resolution":{"p":0,"x":161.6,"y":473.9},"co_cell":{"p":0,"x":405.2,"y":473.9},"agent_name":{"p":0,"x":161.6,"y":401.8},"agent_cell":{"p":0,"x":405.2,"y":401.8},"property":{"p":0,"x":161.6,"y":382.8},"price":{"p":0,"x":161.6,"y":329.7},"comm_pct":{"p":0,"x":405.2,"y":329.7},"comm_ex":{"p":0,"x":161.6,"y":310.7},"comm_vat":{"p":0,"x":405.2,"y":310.7},"comm_inc":{"p":0,"x":161.6,"y":291.7},"nett":{"p":0,"x":405.2,"y":291.7},"signed_line":{"p":0,"x":54.1,"y":117.1,"x1":456.2,"top":125.0},"sig_s1":{"p":0,"x":58.1,"y":78.3},"sig_s2":{"p":0,"x":220.6,"y":78.3},"sig_agent":{"p":0,"x":382.9,"y":78.3}},"sole":{"s1_name":{"p":0,"x":161.6,"y":646.3},"s1_id":{"p":0,"x":405.2,"y":646.3},"s1_cell":{"p":0,"x":161.6,"y":627.3},"s1_email":{"p":0,"x":405.2,"y":627.3},"s2_name":{"p":0,"x":161.6,"y":588.6},"s2_id":{"p":0,"x":405.2,"y":588.6},"s2_cell":{"p":0,"x":161.6,"y":569.6},"s2_email":{"p":0,"x":405.2,"y":569.6},"co_name":{"p":0,"x":161.6,"y":530.9},"co_reg":{"p":0,"x":161.6,"y":511.9},"co_vat":{"p":0,"x":405.2,"y":511.9},"co_signatory":{"p":0,"x":161.6,"y":492.9},"co_capacity":{"p":0,"x":405.2,"y":492.9},"co_resolution":{"p":0,"x":161.6,"y":473.9},"co_cell":{"p":0,"x":405.2,"y":473.9},"agent_name":{"p":0,"x":161.6,"y":401.8},"agent_cell":{"p":0,"x":405.2,"y":401.8},"property":{"p":0,"x":161.6,"y":382.8},"price":{"p":0,"x":161.6,"y":329.7},"comm_pct":{"p":0,"x":405.2,"y":329.7},"comm_ex":{"p":0,"x":161.6,"y":310.7},"comm_vat":{"p":0,"x":405.2,"y":310.7},"comm_inc":{"p":0,"x":161.6,"y":291.7},"nett":{"p":0,"x":405.2,"y":291.7},"start":{"p":0,"x":161.6,"y":272.7},"expiry":{"p":0,"x":405.2,"y":272.7},"atty":{"p":0,"x":161.6,"y":253.7},"cpa":{"p":0,"x":405.2,"y":253.7},"ini_s1":{"p":0,"x":58.1,"y":104.5},"ini_s2":{"p":0,"x":220.6,"y":104.5},"ini_agent":{"p":0,"x":382.9,"y":104.5},"signed_line":{"p":1,"x":54.1,"y":149.6,"x1":482.6,"top":157.5},"sig_s1":{"p":1,"x":58.1,"y":110.8},"sig_s2":{"p":1,"x":220.6,"y":110.8},"sig_agent":{"p":1,"x":382.9,"y":110.8},"sig_w1":{"p":1,"x":58.1,"y":78.6},"sig_w2":{"p":1,"x":220.6,"y":78.6}},"annex":{"deeds":{"p":0,"x":161.8,"y":607.0},"property":{"p":0,"x":161.8,"y":588.0},"sellers":{"p":0,"x":161.8,"y":569.0},"land":{"p":0,"x":54.1,"y":211.1},"q0_yes":{"p":0,"x":462.8,"y":175.2,"xc":466.6},"q0_no":{"p":0,"x":493.2,"y":175.2,"xc":496.6},"q0_na":{"p":0,"x":523.2,"y":175.2,"xc":526.6},"q1_yes":{"p":0,"x":462.8,"y":158.5,"xc":466.6},"q1_no":{"p":0,"x":493.2,"y":158.5,"xc":496.6},"q1_na":{"p":0,"x":523.2,"y":158.5,"xc":526.6},"q2_yes":{"p":0,"x":462.8,"y":141.8,"xc":466.6},"q2_no":{"p":0,"x":493.2,"y":141.8,"xc":496.6},"q2_na":{"p":0,"x":523.2,"y":141.8,"xc":526.6},"q3_yes":{"p":0,"x":462.8,"y":120.3,"xc":466.6},"q3_no":{"p":0,"x":493.2,"y":120.3,"xc":496.6},"q3_na":{"p":0,"x":523.2,"y":120.3,"xc":526.6},"q4_yes":{"p":0,"x":462.8,"y":98.8,"xc":466.6},"q4_no":{"p":0,"x":493.2,"y":98.8,"xc":496.6},"q4_na":{"p":0,"x":523.2,"y":98.8,"xc":526.6},"q5_yes":{"p":0,"x":462.8,"y":71.6,"xc":466.6},"q5_no":{"p":0,"x":493.2,"y":71.6,"xc":496.6},"q5_na":{"p":0,"x":523.2,"y":71.6,"xc":526.6},"ini_owner":{"p":1,"x":406.4,"y":21.2},"q6_yes":{"p":1,"x":462.8,"y":776.2,"xc":466.6},"q6_no":{"p":1,"x":493.2,"y":776.2,"xc":496.6},"q6_na":{"p":1,"x":523.2,"y":776.2,"xc":526.6},"q7_yes":{"p":1,"x":462.8,"y":754.7,"xc":466.6},"q7_no":{"p":1,"x":493.2,"y":754.7,"xc":496.6},"q7_na":{"p":1,"x":523.2,"y":754.7,"xc":526.6},"q8_yes":{"p":1,"x":462.8,"y":733.2,"xc":466.6},"q8_no":{"p":1,"x":493.2,"y":733.2,"xc":496.6},"q8_na":{"p":1,"x":523.2,"y":733.2,"xc":526.6},"q9_yes":{"p":1,"x":462.8,"y":706.0,"xc":466.6},"q9_no":{"p":1,"x":493.2,"y":706.0,"xc":496.6},"q9_na":{"p":1,"x":523.2,"y":706.0,"xc":526.6},"q10_yes":{"p":1,"x":462.2,"y":674.0,"xc":466.6},"q10_no":{"p":1,"x":492.6,"y":674.0,"xc":496.6},"q10_na":{"p":1,"x":522.6,"y":674.0,"xc":526.6},"notes":{"p":1,"x":59.4,"y":629.3},"other":{"p":1,"x":54.1,"y":424.1},"dby":{"p":1,"x":147.4,"y":424.1},"sig_dby":{"p":1,"x":58.1,"y":398.6},"dby_date":{"p":1,"x":220.6,"y":398.6},"signed_line":{"p":1,"x":54.1,"y":173.5,"x1":472.6,"top":181.0},"sig_s1":{"p":1,"x":58.1,"y":142.8},"sig_s2":{"p":1,"x":220.6,"y":142.8},"sig_agent":{"p":1,"x":382.9,"y":142.8},"buyer_line":{"p":1,"x":54.1,"y":107.9,"x1":511.7,"top":115.4},"sig_b1":{"p":1,"x":58.1,"y":77.1},"sig_b2":{"p":1,"x":220.6,"y":77.1},"sig_bagent":{"p":1,"x":382.9,"y":77.1}}};
// value cells: half cells are ~128pt wide, the property row spans the full table
const WIDE = { property: 370, co_name: 370, sellers: 370, deeds: 370, dby: 140 };
const INITIALS_FOOTER = [[431, 19], [471, 19], [511, 19]]; // open mandate footer: "Initials: ____ ____ ____"

async function fill(PDFLib, baseBytes, kind, vals, imgs, rec, marks) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const doc = await PDFDocument.load(baseBytes);
  const font = await doc.embedFont(StandardFonts.Helvetica), bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const pages = doc.getPages(), P = POS[kind], ink = rgb(0.06, 0.08, 0.19), grey = rgb(0.145, 0.145, 0.15), white = rgb(1, 1, 1);
  const text = (k, v, o = {}) => {
    const at = P[k]; if (!at || v == null || v === "") return;
    let s = String(v), size = o.size || 9; const max = o.w || WIDE[k] || 128;
    while (size > 6.5 && font.widthOfTextAtSize(s, size) > max) size -= 0.25;
    while (s.length > 3 && font.widthOfTextAtSize(s, size) > max) s = s.slice(0, -2) + "…";
    const pg = pages[at.p];
    if (o.cover) pg.drawRectangle({ x: at.x - 1, y: at.y - 3, width: max + 2, height: 12, color: white });
    pg.drawText(s, { x: at.x, y: at.y + 0.5, size, font, color: grey });
  };
  for (const [k, v] of Object.entries(vals)) if (!/^(co_capacity|cpa|notes)$/.test(k)) text(k, v);
  // ticks: disclosure answers (q3_yes ...) and tick boxes (land, other)
  for (const k of marks || []) { const at = P[k]; if (!at) continue; const x = at.xc != null ? at.xc - 3.2 : at.x + 1.2; pages[at.p].drawText("X", { x, y: at.y - (at.xc != null ? 1 : 0.5), size: 9.5, font: bold, color: ink }); }
  // notes: wrapped into the box under "Additional information"
  if (vals.notes && P.notes) {
    const at = P.notes, pg = pages[at.p], max = 470, NH = kind === "annex" ? 54 : 24; let size = 8, lines = [];
    const wrap = sz => { const out = []; for (const para of String(vals.notes).split(/\n+/)) { let s = para.trim(); while (s) { let n = s.length; while (n > 1 && font.widthOfTextAtSize(s.slice(0, n), sz) > max) n--; const cut = n < s.length && s.lastIndexOf(" ", n) > 0 ? s.lastIndexOf(" ", n) : n; out.push(s.slice(0, cut)); s = s.slice(cut).trim(); } } return out; };
    for (size = 8; size >= 6; size -= 0.5) { lines = wrap(size); if (lines.length * (size + 1.5) <= NH) break; }
    const fit = Math.floor(NH / (size + 1.5)); if (lines.length > fit) { lines = lines.slice(0, fit - 1); lines.push("(continued on the signing record page)"); if (rec) rec.lines = [...(rec.lines || []), ["Additional information (full)", vals.notes]]; }
    lines.forEach((ln, i) => pg.drawText(ln, { x: at.x, y: at.y - 2 - i * (size + 1.5), size, font, color: grey }));
  }
  if (vals.co_capacity) text("co_capacity", vals.co_capacity, { cover: 1 });
  if (vals.cpa) text("cpa", vals.cpa, { cover: 1 });
  // signed line: replace the blanks with the real place, date and time
  const sl = P.signed_line;
  if (sl && rec && rec.place) {
    const pg = pages[sl.p];
    pg.drawRectangle({ x: sl.x - 1, y: sl.y - 3, width: sl.x1 - sl.x + 4, height: sl.top - sl.y + 6, color: white });
    pg.drawText(`${rec.prefix || ""}SIGNED AT ${rec.place.toUpperCase()} ON ${rec.date} AT ${rec.time}.`, { x: sl.x, y: sl.y + 1, size: 9.5, font: bold, color: grey });
  }
  // signatures and initials
  const emb = {};
  for (const [k, bytes] of Object.entries(imgs)) if (bytes) emb[k] = await doc.embedPng(bytes);
  const place = (img, pg, x, y, w, h) => { const s = Math.min(w / img.width, h / img.height); pg.drawImage(img, { x, y, width: img.width * s, height: img.height * s }); };
  const sh = Math.max(16, Math.min(34, (sl ? sl.y - P.sig_s1.y - 9 : 30)));
  for (const k of ["sig_s1", "sig_s2", "sig_agent"]) if (emb[k] && P[k]) place(emb[k], pages[P[k].p], P[k].x, P[k].y - 1, 150, sh);
  if (emb.ini_owner && P.ini_owner) for (const pg of pages) place(emb.ini_owner, pg, P.ini_owner.x + 2, P.ini_owner.y - 2, 34, 13);
  for (const k of ["ini_s1", "ini_s2", "ini_agent"]) {
    const img = emb[k]; if (!img) continue;
    if (P[k]) place(img, pages[P[k].p], P[k].x, P[k].y - 1, 90, 26);
    else { const i = ["ini_s1", "ini_s2", "ini_agent"].indexOf(k), [x, y] = INITIALS_FOOTER[i]; place(img, pages[0], x, y, 30, 15); }
  }
  // signing record page
  if (rec && rec.lines && rec.lines.length) {
    const pg = doc.addPage([595.3, 841.9]); let y = 780;
    pg.drawText("Electronic signing record", { x: 54, y, size: 15, font: bold, color: grey }); y -= 18;
    pg.drawText("Kept with the mandate as proof of how and when it was signed. It is not part of the mandate terms.", { x: 54, y, size: 9, font, color: rgb(0.45, 0.45, 0.45) }); y -= 26;
    for (const [a, b] of rec.lines) {
      pg.drawText(a, { x: 54, y, size: 9.5, font: bold, color: grey });
      let s = String(b || ""); const parts = []; while (s.length) { let n = s.length; while (font.widthOfTextAtSize(s.slice(0, n), 9.5) > 330) n--; const cut = n < s.length ? (s.lastIndexOf(" ", n) > 0 ? s.lastIndexOf(" ", n) : n) : n; parts.push(s.slice(0, cut)); s = s.slice(cut).trim(); }
      for (const ln of parts.length ? parts : [""]) { pg.drawText(ln, { x: 210, y, size: 9.5, font, color: grey }); y -= 14; }
      y -= 4;
    }
  }
  doc.setTitle(kind === "sole" ? "Sole and Exclusive Mandate to Sell Property" : kind === "annex" ? "Property Condition Report (Annexure A)" : "Open Mandate to Sell Property");
  doc.setAuthor("CENTURY 21 Rustenburg"); doc.setProducer("C21 Rustenburg office app");
  return doc.save();
}
root.Mandate = { fill, POS };
if (typeof module !== "undefined") module.exports = root.Mandate;
})(typeof window !== "undefined" ? window : globalThis);

/* PayProp rental mandates (procurement / managing): fill the schedule and signature pages of the office's own forms.
   Positions in PDF points: T text [page, x, baseline, width], M ticks [page, x, baseline], S signatures [page, x, y, w, h],
   D signing date blanks {day, month, year} [page, x, baseline], A disclosure annexure rows on page A.p. */
(function (root) {
"use strict";
const SPEC = {
  rproc: {
    T: { landlord: [0, 229, 532, 325], landlord_id: [0, 229, 506, 325], premises: [0, 229, 481, 325], start: [0, 229, 455, 155], end: [0, 428, 455, 128], paydate: [0, 229, 430, 325], penalty: [0, 229, 404, 325], proc_comm: [0, 229, 379, 325], sales_comm: [0, 229, 353, 325], admin_fee: [0, 229, 328, 325], phys: [0, 229, 277, 325], postal: [0, 229, 251, 325], contact: [0, 229, 226, 325], email: [0, 229, 200, 325], pp_contact: [1, 229, 698, 325], pp_email: [1, 229, 673, 325], notes: [1, 229, 492, 325, "multi", 170] },
    M: { appr_yes: [1, 497, 648], appr_no: [1, 536, 648], xpello_yes: [1, 494, 301], xpello_no: [1, 530, 301] },
    S: { sig_landlord: [8, 40, 687, 150, 40], sig_agent: [8, 40, 387, 150, 40] },
    D: { landlord: { day: [8, 166, 746], month: [8, 272, 746], year: [8, 381, 746] }, agent: { day: [8, 217, 446], month: [8, 323, 446], year: [8, 432, 446] } },
    A: { p: 9, rows: [707, 679, 651, 622, 594, 561, 506, 478, 450, 413], yes: 482, no: 513, na: 544 }
  },
  rman: {
    T: { landlord: [0, 246, 532, 310], landlord_id: [0, 246, 506, 310], contact: [0, 246, 481, 310], levy_agent: [0, 246, 455, 310], levy_value: [0, 246, 430, 310], muni: [0, 246, 379, 310], rates_value: [0, 246, 353, 310], premises: [0, 246, 328, 310], start: [0, 246, 302, 140], end: [0, 444, 302, 112], paydate: [0, 246, 277, 310, "cover"], penalty: [0, 246, 250, 310], mgmt_comm: [0, 246, 223, 310], admin_fee: [0, 246, 172, 310, "cover"],
      bank_holder: [1, 246, 731, 310], bank_name: [1, 246, 706, 310], bank_branch: [1, 246, 680, 310], bank_code: [1, 246, 655, 310], bank_acc: [1, 246, 629, 310],
      phys: [1, 246, 549, 310], postal: [1, 246, 523, 310], contact2: [1, 246, 498, 310], email: [1, 246, 472, 310], pp_contact: [1, 246, 370, 310], pp_email: [1, 246, 345, 310], payprop_amt: [1, 190, 254, 54] },
    M: { rates_yes: [0, 280, 404], rates_no: [0, 321, 404], appr_yes: [1, 499, 319], appr_no: [1, 538, 319], payprop_yes: [1, 499, 287], payprop_no: [1, 538, 287], xpello_yes: [1, 497, 221], xpello_no: [1, 536, 221] },
    S: { sig_landlord: [9, 40, 702, 150, 40], sig_agent: [9, 40, 402, 150, 40] },
    D: { landlord: { day: [9, 166, 761], month: [9, 272, 761], year: [9, 381, 761] }, agent: { day: [9, 217, 461], month: [9, 323, 461], year: [9, 432, 461] } },
    A: { p: 10, rows: [696, 668, 639, 611, 583, 550, 495, 467, 438, 401], yes: 482, no: 513, na: 544 }
  }
};
async function fillRental(PDFLib, baseBytes, kind, vals, marks, imgs, rec) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib, P = SPEC[kind];
  const doc = await PDFDocument.load(baseBytes);
  const font = await doc.embedFont(StandardFonts.Helvetica), bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const pages = doc.getPages(), ink = rgb(0.06, 0.08, 0.19), grey = rgb(0.145, 0.145, 0.15), white = rgb(1, 1, 1);
  const fit = (s, max, size) => { while (size > 6.5 && font.widthOfTextAtSize(s, size) > max) size -= 0.25; while (s.length > 3 && font.widthOfTextAtSize(s, size) > max) s = s.slice(0, -2) + "…"; return [s, size]; };
  for (const [k, v] of Object.entries(vals)) {
    const at = P.T[k]; if (!at || v == null || v === "") continue;
    const [p, x, y, w, mode, h] = at, pg = pages[p];
    if (mode === "multi") {
      const words = String(v).split(/\s+/); let line = "", yy = y; const size = 8.5;
      for (const wd of words) { const t = line ? line + " " + wd : wd; if (font.widthOfTextAtSize(t, size) > w) { pg.drawText(line, { x, y: yy, size, font, color: grey }); yy -= 11; line = wd; if (y - yy > h) break; } else line = t; }
      if (line && y - yy <= h) pg.drawText(line, { x, y: yy, size, font, color: grey });
      continue;
    }
    if (mode === "cover") pg.drawRectangle({ x: x - 2, y: y - 4, width: w + 2, height: 14, color: white });
    const [s, size] = fit(String(v), w, 9.5);
    pg.drawText(s, { x, y: y + 1, size, font, color: grey });
  }
  for (const k of marks || []) {
    const q = /^q(\d+)_(yes|no|na)$/.exec(k);
    if (q && P.A) { const row = P.A.rows[+q[1]]; if (row != null) pages[P.A.p].drawText("X", { x: P.A[q[2]] - 3, y: row - 1, size: 10, font: bold, color: ink }); continue; }
    const at = P.M[k]; if (at) pages[at[0]].drawText("X", { x: at[1], y: at[2] - 1, size: 10, font: bold, color: ink });
  }
  for (const [k, bytes] of Object.entries(imgs || {})) {
    const at = P.S[k]; if (!at || !bytes) continue;
    const img = await doc.embedPng(bytes), [p, x, y, w, h] = at, sc = Math.min(w / img.width, h / img.height);
    pages[p].drawImage(img, { x, y, width: img.width * sc, height: img.height * sc });
  }
  // additional provisions page, inserted right after the schedule (pages 1-2), signed with the mandate
  if (rec && rec.extra) {
    const pg = doc.insertPage(2, [595.3, 841.9]); let y = 790;
    const wrap = (t, x, w, size, f, col) => { const out = []; let line = ""; for (const wd of String(t).split(/\s+/)) { const tt = line ? line + " " + wd : wd; if ((f || font).widthOfTextAtSize(tt, size) > w) { out.push(line); line = wd; } else line = tt; } if (line) out.push(line); out.forEach(l => { pg.drawText(l, { x, y, size, font: f || font, color: col || grey }); y -= size + 4; }); };
    pg.drawText("ADDITIONAL PROVISIONS TO THE SCHEDULE", { x: 36, y, size: 13, font: bold, color: grey }); y -= 16;
    pg.drawText("These provisions form part of the Schedule to this Mandate and are signed with it.", { x: 36, y, size: 8.5, font, color: rgb(0.45, 0.45, 0.45) }); y -= 22;
    for (const [a, b] of rec.extra.rows) {
      pg.drawRectangle({ x: 36, y: y - 8, width: 523, height: 22, borderColor: rgb(0.75, 0.75, 0.75), borderWidth: 0.6 });
      pg.drawLine({ start: { x: 226, y: y - 8 }, end: { x: 226, y: y + 14 }, color: rgb(0.75, 0.75, 0.75), thickness: 0.6 });
      pg.drawText(a, { x: 42, y, size: 8.5, font, color: rgb(0.35, 0.35, 0.35) });
      pg.drawText(String(b || ""), { x: 232, y, size: 9.5, font, color: grey }); y -= 22;
    }
    y -= 14;
    for (const [h, t] of rec.extra.clauses) { pg.drawText(h, { x: 36, y, size: 10, font: bold, color: grey }); y -= 14; wrap(t, 36, 523, 9, font); y -= 8; }
    y -= 30;
    const sx = [36, 320], who = [["landlord", "Signature of Landlord"], ["agent", "Signature of Property Practitioner"]];
    who.forEach(([k, lab], i) => {
      pg.drawLine({ start: { x: sx[i], y }, end: { x: sx[i] + 200, y }, color: grey, thickness: 0.6 });
      pg.drawText(lab, { x: sx[i], y: y - 12, size: 8.5, font, color: rgb(0.45, 0.45, 0.45) });
      const d = rec.dates && rec.dates[k]; if (d) pg.drawText(`Date: ${d.day} ${d.month} 20${d.year}`, { x: sx[i], y: y - 24, size: 8.5, font, color: grey });
    });
    pg.drawText("CENTURY 21 Rustenburg  ·  Additional provisions to the Schedule of the Mandate", { x: 36, y: 52, size: 7, font, color: rgb(0.45, 0.45, 0.45) });
    rec.extra.sigY = y;
    rec.extra.page = pg;
  }
  if (rec && rec.extra && imgs) for (const [k, i] of [["sig_landlord", 0], ["sig_agent", 1]]) {
    if (!imgs[k]) continue; const img = await doc.embedPng(imgs[k]), sc = Math.min(180 / img.width, 36 / img.height);
    rec.extra.page.drawImage(img, { x: [36, 320][i], y: rec.extra.sigY + 1, width: img.width * sc, height: img.height * sc });
  }
  if (rec && rec.dates) for (const who of ["landlord", "agent"]) {
    const d = rec.dates[who], at = P.D[who]; if (!d) continue;
    for (const part of ["day", "month", "year"]) { const [p, x, y] = at[part]; pages[p].drawText(String(d[part]), { x, y, size: 9.5, font: bold, color: grey }); }
  }
  if (rec && rec.lines && rec.lines.length) {
    const pg = doc.addPage([595.3, 841.9]); let y = 780;
    pg.drawText("Electronic signing record", { x: 54, y, size: 15, font: bold, color: grey }); y -= 18;
    pg.drawText("Kept with the mandate as proof of how and when it was signed. It is not part of the mandate terms.", { x: 54, y, size: 9, font, color: rgb(0.45, 0.45, 0.45) }); y -= 26;
    for (const [a, b] of rec.lines) {
      pg.drawText(a, { x: 54, y, size: 9.5, font: bold, color: grey });
      let s = String(b || ""); const parts = []; while (s.length) { let n = s.length; while (font.widthOfTextAtSize(s.slice(0, n), 9.5) > 330) n--; const cut = n < s.length ? (s.lastIndexOf(" ", n) > 0 ? s.lastIndexOf(" ", n) : n) : n; parts.push(s.slice(0, cut)); s = s.slice(cut).trim(); }
      for (const ln of parts.length ? parts : [""]) { pg.drawText(ln, { x: 210, y, size: 9.5, font, color: grey }); y -= 14; }
      y -= 4;
    }
  }
  doc.setAuthor("CENTURY 21 Rustenburg"); doc.setProducer("C21 Rustenburg office app");
  return doc.save();
}
root.Mandate = Object.assign(root.Mandate || {}, { fillRental, SPEC });
if (typeof module !== "undefined") module.exports = root.Mandate;
})(typeof window !== "undefined" ? window : globalThis);
