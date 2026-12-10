import { defineDurable } from "@zapier/zapier-durable";
import { createZapierSdk } from "@zapier/zapier-sdk";
import { z } from "zod";

/* Deals: catch up from Rouxne's mailbox (CENTURY 21 Rustenburg) – run by hand
   Goes through the last few weeks of Rouxne's mail, a day at a time and oldest first, so the deals register
   catches up with what has happened: steps ticked from the attorneys' and originators' emails, the Bond and
   Attorney feedback lines, her questions and their answers. Her Inbox deal emails are filed into
   Inbox > Deals > <property>. It drafts nothing: the hourly scan does the follow-ups. */

const sdk = createZapierSdk();
const OUTLOOK = "MicrosoftOutlookCLIAPI";
const ROUXNE = "rouxne_outlook";
const SHAREPOINT = "MicrosoftSharePointCLIAPI";
const VAULT = "vault_sharepoint";
const HOOKS = "WebHookCLIAPI";
const SERVICE = "https://c21-apply.alex-9da.workers.dev";
const DRIVE = "b!VuDS5RF4A0WVtponOfWAqdzKDIhj20dLvplMtAzAoP2s05_MnDNzSKql1g4d4zL6";
const DIR = "Property Register/5 Owners (restricted)";
const GRAPH = "https://graph.microsoft.com/v1.0";
const PREFER = { Prefer: 'outlook.body-content-type="text", IdType="ImmutableId"' };
const FIELDS = "id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,uniqueBody,bodyPreview,isDraft,parentFolderId";

const InputSchema = z.object({
  days: z.number().nullable().optional(), // how far back (default 14 days)
  file: z.boolean().nullable().optional(), // file Inbox deal emails into their folders (default yes)
}).loose();

const fileUrl = (name: string) => `${GRAPH}/drives/${DRIVE}/root:/${(DIR + "/" + name).split("/").map(encodeURIComponent).join("/")}:/content`;
const bodyOf = (res: any) => { const d = res?.data?.[0] ?? {}; const b = d.response?.body ?? d.body ?? d.response; if (typeof b === "string") { try { return JSON.parse(b); } catch { return b; } } return b; };
const statusOf = (res: any) => { const d = res?.data?.[0] ?? {}; return Number(d.response?.status ?? d.status ?? 0); };
const outlook = (inputs: any) => sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE, inputs });

export default defineDurable({
  name: "deals-catch-up-rouxne-mailbox",
  inputSchema: InputSchema,
  run: async (ctx, rawInput) => {
    const input = InputSchema.parse(rawInput ?? {});
    const days = Math.min(Math.max(Number(input.days ?? 14), 1), 60), fileThem = input.file !== false;
    const start = await ctx.step("plan-days", async () => {
      const n = new Date(), list: { day: string; next: string }[] = [];
      for (let i = days; i >= 0; i--) { const d = new Date(n.getTime() - i * 86400e3), e = new Date(d.getTime() + 86400e3); list.push({ day: d.toISOString().slice(0, 10), next: e.toISOString().slice(0, 10) }); }
      return { list, nonce: crypto.randomUUID() + crypto.randomUUID(), at: n.toISOString() };
    });
    const inboxF = await ctx.step("find-inbox", async () => outlook({ url: `${GRAPH}/me/mailFolders/inbox`, fail_on_errors: "true", querystring: { $select: "id" } }));
    const sentF = await ctx.step("find-sent-items", async () => outlook({ url: `${GRAPH}/me/mailFolders/sentitems`, fail_on_errors: "true", querystring: { $select: "id" } }));
    const inboxId = bodyOf(inboxF)?.id, sentId = bodyOf(sentF)?.id;
    if (!inboxId || !sentId) throw new Error("Could not find Rouxne's Inbox or Sent Items");

    // Inbox > Deals and its folders, when filing
    const ids = new Map<string, string>(); let dealsId = "";
    if (fileThem) {
      const top = await ctx.step("find-deals-folder", async () => outlook({ url: `${GRAPH}/me/mailFolders/inbox/childFolders`, fail_on_errors: "true", querystring: { $filter: "displayName eq 'Deals'", $select: "id,displayName" } }));
      dealsId = bodyOf(top)?.value?.[0]?.id ?? "";
      if (!dealsId) { const made = await ctx.step("create-deals-folder", async () => outlook({ url: `${GRAPH}/me/mailFolders/inbox/childFolders`, method: "POST", fail_on_errors: "true", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ displayName: "Deals" }) })); dealsId = bodyOf(made)?.id ?? ""; }
      const kids = await ctx.step("list-deal-folders", async () => outlook({ url: `${GRAPH}/me/mailFolders/${dealsId}/childFolders`, fail_on_errors: "true", querystring: { $top: "999", $select: "id,displayName" } }));
      for (const f of (bodyOf(kids)?.value ?? []) as any[]) ids.set(String(f.displayName).toLowerCase(), f.id);
    }

    const totals = { days: 0, emails: 0, matched: 0, unmatched: 0, filed: 0 };
    let made = 0;
    for (const { day, next } of start.list) {
      const got = await ctx.step(`read-${day}`, async () => outlook({ url: `${GRAPH}/me/messages`, headers: PREFER, fail_on_errors: "true",
        querystring: { $filter: `receivedDateTime ge ${day}T00:00:00Z and receivedDateTime lt ${next}T00:00:00Z`, $orderby: "receivedDateTime asc", $top: "300", $select: FIELDS } }));
      const all = ((bodyOf(got)?.value ?? []) as any[]).filter(m => !m.isDraft);
      if (!all.length) continue;
      // in small groups, oldest first, so each call to the service finishes well within the time Zapier waits
      const tag = (m: any) => m.parentFolderId === inboxId ? "inbox" : m.parentFolderId === sentId ? "sent" : "messages";
      for (let g = 0; g * 20 < all.length; g++) {
        const part = all.slice(g * 20, g * 20 + 20);
        const pack: any = { inbox: [], sent: [], messages: [] }; for (const m of part) pack[tag(m)].push(m);
        const batch = `catchup-${start.at}-${day}-${g}`;
        await ctx.step(`save-${day}-${g}`, async () => sdk.runAction({ appKey: SHAREPOINT, actionType: "write", actionKey: "_zap_raw_request", connection: VAULT,
          inputs: { url: fileUrl("deals-scan-in.json"), method: "PUT", headers: { "Content-Type": "application/json" }, fail_on_errors: "true",
            body: JSON.stringify({ batch, nonce: start.nonce, at: start.at, backfill: true, ...pack }) } }));
        const ran = await ctx.step(`process-${day}-${g}`, async () => sdk.runAction({ appKey: HOOKS, actionType: "write", actionKey: "custom",
          inputs: { url: `${SERVICE}/api/deals/run`, method: "POST", data: JSON.stringify({ nonce: start.nonce }), headers: { "Content-Type": "application/json" }, unflatten: "no" } }));
        const r = ran?.data?.[0] ?? {};
        let out: any = {}; try { out = JSON.parse(r.result ?? "{}"); } catch { out = {}; }
        totals.emails += Number(r.new ?? 0); totals.matched += Number(r.matched ?? 0); totals.unmatched += Number(r.unmatched ?? 0);
        if (!fileThem || out.batch !== batch) continue;
        for (const [i, f] of ((out.files ?? []) as { mid: string; folder: string }[]).entries()) {
          const key = f.folder.toLowerCase();
          if (!ids.has(key)) {
            const nf = await ctx.step(`create-folder-${made++}`, async () => outlook({ url: `${GRAPH}/me/mailFolders/${dealsId}/childFolders`, method: "POST", fail_on_errors: "false", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ displayName: f.folder }) }));
            const id = bodyOf(nf)?.id; if (id) ids.set(key, id); else continue;
          }
          const mv = await ctx.step(`file-${day}-${g}-${i}`, async () => outlook({ url: `${GRAPH}/me/messages/${f.mid}/move`, method: "POST", fail_on_errors: "false", headers: { "Content-Type": "application/json", ...PREFER }, body: JSON.stringify({ destinationId: ids.get(key) }) }));
          if (statusOf(mv) < 300) totals.filed++;
        }
      }
      totals.days++;
    }
    return totals;
  },
});
