/* ---------------- Deal process rules (shared by the office app and the Cloudflare service) ----------------
   One source for the 14 milestones (plus 2b), the steps inside each, when each is due, who it waits on,
   what Rouxne asks when it is late, and how much of the progress bar it carries.
   From "Deal process and follow-up blueprint", agreed by Alex on 9 Dec 2026. Times are working days.
   The service keeps a copy of this block between the DEAL-RULES markers: run tools/sync-rules.py after a change. */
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
if (typeof window !== "undefined") window.DR = DR;
