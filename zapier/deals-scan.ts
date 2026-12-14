import { defineDurable } from "@zapier/zapier-durable";
import { createZapierSdk } from "@zapier/zapier-sdk";
import { z } from "zod";

/* Deals: scan Rouxne's mailbox (CENTURY 21 Rustenburg)
   Every hour on weekdays, 07:15 to 16:15 (office hours 7 to 5): read the newest emails in Rouxne's Inbox and Sent Items, hand them to the office service
   through the restricted vault folder (no shared key), then do what the service asks:
   - file each deal email from her Inbox into Inbox > Deals > <property> (registered and cancelled deals move aside)
   - put follow-up drafts in her Drafts folder. Nothing is ever sent from here: Rouxne checks and sends.
   At 07:00 it also starts the morning call list for Alex (the service makes it once a day). */

const sdk = createZapierSdk();

const OUTLOOK = "MicrosoftOutlookCLIAPI";
const ROUXNE = "rouxne_outlook";
const SHAREPOINT = "MicrosoftSharePointCLIAPI";
const VAULT = "vault_sharepoint";
const HOOKS = "WebHookCLIAPI";
const SERVICE = "https://c21-apply.alex-9da.workers.dev";
const DRIVE = "b!VuDS5RF4A0WVtponOfWAqdzKDIhj20dLvplMtAzAoP2s05_MnDNzSKql1g4d4zL6"; // vault: Sales library
const DIR = "Property Register/5 Owners (restricted)";
const GRAPH = "https://graph.microsoft.com/v1.0";
// immutable ids: a message keeps its id when it is moved into a deal folder, so drafts can still reply to it
const PREFER = { Prefer: 'outlook.body-content-type="text", IdType="ImmutableId"' };
const FIELDS = "id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,uniqueBody,bodyPreview,isDraft";

const InputSchema = z.object({
  force: z.boolean().nullable().optional(), // run outside office hours (tests)
  dryRun: z.boolean().nullable().optional(), // read and report only: no filing, no drafts
}).loose();

const fileUrl = (name: string) => `${GRAPH}/drives/${DRIVE}/root:/${(DIR + "/" + name).split("/").map(encodeURIComponent).join("/")}:/content`;
// the API request actions return { request, response: { status, body (text) } }
const bodyOf = (res: any) => { const d = res?.data?.[0] ?? {}; const b = d.response?.body ?? d.body ?? d.response; if (typeof b === "string") { try { return JSON.parse(b); } catch { return b; } } return b; };
const statusOf = (res: any) => { const d = res?.data?.[0] ?? {}; return Number(d.response?.status ?? d.status ?? 0); };

export default defineDurable({
  name: "deals-scan-rouxne-mailbox",
  inputSchema: InputSchema,
  run: async (ctx, rawInput) => {
    const input = InputSchema.parse(rawInput ?? {});
    // the time (hour in South African time) and a one-time code that only this run and the vault know
    const { now, hour, nonce } = await ctx.step("capture-time", async () => { const n = new Date(); return { now: n.toISOString(), hour: new Date(n.getTime() + 2 * 3600e3).getUTCHours(), nonce: crypto.randomUUID() + crypto.randomUUID() }; });
    if (!input.force && (hour < 7 || hour > 16)) return { skipped: true, reason: "outside office hours", hour };

    const inbox = await ctx.step("read-inbox", async () =>
      sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
        inputs: { url: `${GRAPH}/me/mailFolders/inbox/messages`, headers: PREFER, fail_on_errors: "true",
          querystring: { $top: "40", $orderby: "receivedDateTime desc", $select: FIELDS + ",parentFolderId" } } }));
    const sent = await ctx.step("read-sent-items", async () =>
      sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
        inputs: { url: `${GRAPH}/me/mailFolders/sentitems/messages`, headers: PREFER, fail_on_errors: "true",
          querystring: { $top: "25", $orderby: "sentDateTime desc", $select: FIELDS } } }));
    const inboxMsgs = (bodyOf(inbox)?.value ?? []) as any[], sentMsgs = (bodyOf(sent)?.value ?? []) as any[];
    const batch = `${now}-${inboxMsgs[0]?.id?.slice(-12) ?? "x"}`;

    // hand the batch to the service through the restricted vault folder
    await ctx.step("save-batch-to-vault", async () =>
      sdk.runAction({ appKey: SHAREPOINT, actionType: "write", actionKey: "_zap_raw_request", connection: VAULT,
        inputs: { url: fileUrl("deals-scan-in.json"), method: "PUT", headers: { "Content-Type": "application/json" }, fail_on_errors: "true",
          body: JSON.stringify({ batch, nonce, at: now, dryRun: !!input.dryRun, inbox: inboxMsgs, sent: sentMsgs }) } }));
    const ran = await ctx.step("run-office-service", async () =>
      sdk.runAction({ appKey: HOOKS, actionType: "write", actionKey: "custom",
        inputs: { url: `${SERVICE}/api/deals/run`, method: "POST", data: JSON.stringify({ nonce }), headers: { "Content-Type": "application/json" }, unflatten: "no" } }));
    const summary = ran?.data?.[0] ?? {};
    let out: any = {}; try { out = JSON.parse(summary.result ?? "{}"); } catch { out = {}; }
    delete summary.result;
    // a big batch can take the service longer than the web call waits; the retry then only hears "again".
    // The service also saved its result in the restricted vault folder, so read it from there.
    if (out.batch !== batch && summary.again) {
      const saved = await ctx.step("read-service-result", async () =>
        sdk.runAction({ appKey: SHAREPOINT, actionType: "write", actionKey: "_zap_raw_request", connection: VAULT,
          inputs: { url: fileUrl("deals-scan-out.json"), fail_on_errors: "false" } }));
      const o = bodyOf(saved); if (o && typeof o === "object" && o.batch === batch) out = o;
    }
    if (out.batch !== batch) return { batch, summary, note: "no new result from the service for this batch" };
    const files = (out.files ?? []) as { mid: string; folder: string }[], archive = (out.archive ?? []) as { folder: string; to: string }[], actions = (out.actions ?? []) as any[];
    if (input.dryRun) return { batch, summary, dryRun: true, files, archive, drafts: actions.map(a => ({ deal: a.deal, step: a.step, to: a.to })) };

    // Inbox > Deals, and a folder per deal (made when the first email arrives)
    let filed = 0, moved = 0;
    if (files.length || archive.length) {
      const top = await ctx.step("find-deals-folder", async () =>
        sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
          inputs: { url: `${GRAPH}/me/mailFolders/inbox/childFolders`, fail_on_errors: "true", querystring: { $filter: "displayName eq 'Deals'", $select: "id,displayName" } } }));
      let dealsId: string = bodyOf(top)?.value?.[0]?.id ?? "";
      if (!dealsId) {
        const made = await ctx.step("create-deals-folder", async () =>
          sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
            inputs: { url: `${GRAPH}/me/mailFolders/inbox/childFolders`, method: "POST", fail_on_errors: "true", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ displayName: "Deals" }) } }));
        dealsId = bodyOf(made)?.id ?? "";
      }
      if (!dealsId) throw new Error("Could not find or create Inbox > Deals");
      const kids = await ctx.step("list-deal-folders", async () =>
        sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
          inputs: { url: `${GRAPH}/me/mailFolders/${dealsId}/childFolders`, fail_on_errors: "true", querystring: { $top: "999", $select: "id,displayName" } } }));
      const ids = new Map<string, string>(((bodyOf(kids)?.value ?? []) as any[]).map(f => [String(f.displayName).toLowerCase(), f.id]));
      const need = [...new Set([...files.map(f => f.folder), ...archive.map(a => a.to)])].filter(n => !ids.has(n.toLowerCase()));
      for (const [i, name] of need.entries()) {
        const made = await ctx.step(`create-folder-${i}`, async () =>
          sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
            inputs: { url: `${GRAPH}/me/mailFolders/${dealsId}/childFolders`, method: "POST", fail_on_errors: "false", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ displayName: name }) } }));
        const id = bodyOf(made)?.id; if (id) ids.set(name.toLowerCase(), id);
      }
      for (const [i, f] of files.entries()) {
        const dest = ids.get(f.folder.toLowerCase()); if (!dest) continue;
        const r = await ctx.step(`file-email-${i}`, async () =>
          sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
            inputs: { url: `${GRAPH}/me/messages/${f.mid}/move`, method: "POST", fail_on_errors: "false", headers: { "Content-Type": "application/json", ...PREFER }, body: JSON.stringify({ destinationId: dest }) } }));
        if (statusOf(r) < 300) filed++;
      }
      for (const [i, a] of archive.entries()) {
        const src = ids.get(a.folder.toLowerCase()), dest = ids.get(a.to.toLowerCase()); if (!src || !dest) continue;
        const r = await ctx.step(`move-deal-folder-${i}`, async () =>
          sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
            inputs: { url: `${GRAPH}/me/mailFolders/${src}/move`, method: "POST", fail_on_errors: "false", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ destinationId: dest }) } }));
        if (statusOf(r) < 300) moved++;
      }
    }

    // follow-up drafts: land in Rouxne's Drafts folder, never sent from here
    let drafted = 0;
    for (const [i, a] of actions.entries()) {
      if (a.method !== "POST" || !/^\/me\/messages(\/[^/]+\/createReply)?$/.test(a.path)) continue; // only ever create drafts
      const r = await ctx.step(`create-draft-${i}`, async () =>
        sdk.runAction({ appKey: OUTLOOK, actionType: "write", actionKey: "_zap_raw_request", connection: ROUXNE,
          inputs: { url: `${GRAPH}${a.path}`, method: "POST", fail_on_errors: "false", headers: { "Content-Type": "application/json", ...PREFER }, body: JSON.stringify(a.body) } }));
      if (statusOf(r) < 300) drafted++;
    }

    let morning: unknown = null;
    if (hour === 7) {
      const m = await ctx.step("start-morning-call-list", async () =>
        sdk.runAction({ appKey: HOOKS, actionType: "write", actionKey: "custom",
          inputs: { url: `${SERVICE}/api/deals/morning`, method: "POST", data: "{}", headers: { "Content-Type": "application/json" }, unflatten: "no" } }));
      morning = m?.data?.[0] ?? null;
    }
    return { batch, summary, filed, foldersMoved: moved, drafted, morning };
  },
});
