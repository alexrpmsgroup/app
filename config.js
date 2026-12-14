// C21 Rustenburg office app – settings
// clientId is filled in once the app is registered in Microsoft Entra.
// While it is empty the app runs in PREVIEW mode: it works on screen but saves nothing.
window.CFG = {
  clientId: "993f5428-076e-4803-ba00-5df11055dca9",
  tenantId: "fe7b5a42-3bec-4aa8-bed8-09fbaee9be40",
  spHost: "https://rpmsgroup.sharepoint.com",
  site: "https://rpmsgroup.sharepoint.com/sites/vault",
  office: "CENTURY 21 Rustenburg",
  // commercial pricing & returns: starting values on a new calculation (agents can change them per property)
  // who sees the Commercial section (admins always do)
  commAccess: ["martin.schultz@century21.co.za"],
  commCap: 11, commEsc: 7, commVac: 5, commBondRate: 11.5,
  otpAdaptive: false, // true once the adaptive OTP layout is approved: it then becomes the default
  // Online rental applications: the address of the Cloudflare service (filled in once it is set up)
  applyApi: "https://c21-apply.alex-9da.workers.dev",
  legal: "Rustenburg Property Management Services t/a CENTURY 21 Rustenburg",
  // Who replies reach, by stage. Change a name here and every email follows.
  firstAppId: 4754, // listings before this came from the old system; their mandate dates are not reliable
  // "My deals" for agents: on once the Cloudflare service has the deals update (Alex, Dec 2026)
  myDeals: false,
  // who may change deals (tick milestones, notes, stages, cancel). Other admins see the register view only; agents only see My deals (read only).
  dealEditors: ["alex.conradie@century21.co.za", "alex@rpmsgroup.co.za", "rouxne.leroux@century21.co.za"],
  pilot: true, // trial with a small group: no reminder emails to agents; set to false when the app goes to everyone
  // Pilot group (not invited yet – they get access only when Alex says go)
  pilotAgents: {
    sales: ["martin.schultz@century21.co.za", "angelique.kotze@century21.co.za", "virginia.tshoma@century21.co.za"],
    rentals: ["carlin.nel@century21.co.za"]
  },
  team: {
    office: "rustenburg@century21.co.za",            // sends client email; always copied on replies
    listings: "cathy.dirker@century21.co.za",        // Cathy (Catherine): listing stage up to the OTP
    sales: "rouxne.leroux@century21.co.za",          // Rouxne: from the OTP to registration
    rentals: "bernadette.coetzer@century21.co.za"    // Bernadette: all rentals
  }
};
