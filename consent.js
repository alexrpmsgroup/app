// Consent wording for rental applications. Used by the office app and by the tenant's online form (apply.html), so both always show the same text.
(function () {
  const C = window.CFG;
  window.TC = {
    person: `I/we apply to rent the property above. I/we confirm the information is true and complete. I/we consent to ${C.legal} processing my/our personal information to assess this application, including a credit check and checks with my/our employer and current landlord, and sharing a summary with the landlord. If the application succeeds, it is shared as needed with our rental management system (WeconnectU) and Xpello for the lease. Information is kept securely for at least five years as the law requires.`,
    company: `I apply to rent the property above on behalf of the company / trust named in this application. I confirm that I am a director / trustee authorised to sign for it and that the information is true and complete. The company / trust, and I in my personal capacity, consent to ${C.legal} processing our personal information to assess this application, including a credit check on the company / trust and a credit check on me personally as the director / trustee who will sign as surety for the lease, checks with the current landlord, and sharing a summary with the landlord. I understand that if the application is approved, I must sign as surety and co-principal debtor for all the tenant's obligations under the lease. If the application succeeds, the information is shared as needed with our rental management system (WeconnectU) and Xpello for the lease. Information is kept securely for at least five years as the law requires.`,
    commsTitle: "Future property-related communication",
    commsQ: "May we contact you about future property matters, such as properties to rent or buy and property news, by email, SMS or WhatsApp? You can opt out at any time.",
    comms: `Yes, ${C.office} may contact me about future property matters, such as properties to rent or buy and property news, by email, SMS or WhatsApp. I can opt out at any time.`
  };
})();
