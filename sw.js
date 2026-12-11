/* Keeps a copy of the app on the phone so it opens without signal.
   App files: try the internet first (so updates arrive), fall back to the phone copy.
   Vault (SharePoint) and sign-in requests are never cached. */
const V = "c21-app-v88";
const SHELL = ["./", "index.html", "app.js", "style.css", "config.js", "consent.js", "apply.html", "apply.js", "manifest.json", "logo.png", "icon-180.png", "icon-192.png", "icon-512.png", "mandate.js", "mandate-open.pdf", "mandate-sole.pdf", "annexure-a.pdf", "mandate-rproc.pdf", "mandate-rman.pdf", "lease.js", "lease-np.pdf", "otp.js", "otp-2026.pdf", "commercial.js", "deal-rules.js",
  "https://cdn.jsdelivr.net/npm/@azure/msal-browser@3.27.0/lib/msal-browser.min.js", "https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js"];
self.addEventListener("install", e => e.waitUntil(caches.open(V).then(c => Promise.all(SHELL.map(u => c.add(new Request(u, u.startsWith("http") ? { mode: "cors" } : { cache: "reload" })).catch(() => {})))).then(() => self.skipWaiting())));
self.addEventListener("activate", e => e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== V && k !== "c21-register").map(k => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET") return;
  if (/sharepoint\.com|login\.microsoftonline\.com|microsoftonline/.test(u.host)) return;
  const own = u.origin === location.origin;
  const fonts = /fonts\.(googleapis|gstatic)\.com|cdn\.jsdelivr\.net/.test(u.host);
  if (!own && !fonts) return;
  if (own) {
    // App files open from the phone straight away (no waiting for the network). Updates come as a new version of
    // this file: the browser checks it on every open, downloads the new files in the background and switches over.
    e.respondWith(caches.open(V).then(c => c.match(e.request, { ignoreSearch: true })).then(hit => hit ||
      fetch(e.request, { cache: "no-cache" }).then(r => { if (r.ok && !u.search) { const c = r.clone(); caches.open(V).then(x => x.put(e.request, c)); } return r; })
        .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match("index.html")))));
  } else {
    e.respondWith(caches.match(e.request).then(r => r || fetch(e.request).then(n => { const c = n.clone(); caches.open(V).then(x => x.put(e.request, c)); return n; })));
  }
});
