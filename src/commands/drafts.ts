import { Command } from "commander";
import { graphRequest, out, err, owaUrl } from "../graph.js";
import { loggedSend, failCode } from "../sendlog.js";
import { applyBodyFilesOrExit } from "../bodyfile.js";
import { parseTask, taskHeaders, ensureTaskHeader, TASK_HEADER } from "../senddraft.js";
import { recordSend, recipientDomains } from "../record.js";
import {
  loadAll,
  hasLarge,
  toFileAttachmentJson,
  attachAllToDraft,
  INLINE_LIMIT_BYTES,
} from "../attachments.js";

const collect = (v: string, acc: string[]) => { acc.push(v); return acc; };

// A draft that must carry X-GXB-Task but does not is deleted, so no half-made draft stays behind.
async function ensureOrDelete(draftId: string, task: string): Promise<void> {
  try {
    await ensureTaskHeader(draftId, task);
  } catch (e) {
    try { await graphRequest(`/me/messages/${draftId}`, { method: "DELETE" }); } catch { /* ignore */ }
    throw e;
  }
}

// The task number in the draft's X-GXB-Task header, digits only. No header, or a bad value: undefined.
function taskOfDraft(d: any): string | undefined {
  const h = (d?.internetMessageHeaders || []).find((x: any) => String(x?.name).toLowerCase() === TASK_HEADER.toLowerCase());
  if (!h) return undefined;
  try { return parseTask(String(h.value)); } catch { return undefined; }
}

export function registerDrafts(program: Command) {
  const drafts = program.command("drafts").description("Manage drafts");

  drafts
    .command("list")
    .description("List drafts")
    .option("--limit <n>", "Max results", "25")
    .option("--page-token <token>", "Pagination token")
    .action(async (opts) => {
      try {
        let url: string;
        if (opts.pageToken) {
          url = opts.pageToken;
        } else {
          const params = new URLSearchParams({ "$top": opts.limit });
          params.append("$select", "id,subject,toRecipients,createdDateTime,bodyPreview");
          params.append("$orderby", "createdDateTime desc");
          url = `/me/mailFolders/drafts/messages?${params.toString()}`;
        }
        const data = await graphRequest(url);
        out({
          drafts: data.value,
          nextPage: data["@odata.nextLink"] || null,
          count: data.value.length,
        });
      } catch (e: any) { err(e.message, "LIST_FAILED"); }
    });

  drafts
    .command("create")
    .description("Create a new draft")
    .requiredOption("--to <addresses>", "Comma-separated recipients")
    .requiredOption("--subject <subject>", "Subject line")
    .option("--text <text>", "Plain text body")
    .option("--html <html>", "HTML body")
    .option("--text-file <path>", "Plain text body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--html-file <path>", "HTML body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--cc <addresses>", "Comma-separated CC")
    .option("--bcc <addresses>", "Comma-separated BCC")
    .option("--attach <path>", "File to attach (repeatable)", collect, [])
    .option("--task <number>", "Task number: adds the header X-GXB-Task to the draft (sends keep it)")
    .action(async (opts) => {
      applyBodyFilesOrExit(opts);
      try {
        const task = parseTask(opts.task);
        const body: any = {
          subject: opts.subject,
          body: {
            contentType: opts.html ? "HTML" : "Text",
            content: opts.html || opts.text || "",
          },
          toRecipients: opts.to.split(",").map((e: string) => ({
            emailAddress: { address: e.trim() },
          })),
        };
        if (opts.cc) {
          body.ccRecipients = opts.cc.split(",").map((e: string) => ({
            emailAddress: { address: e.trim() },
          }));
        }
        if (opts.bcc) {
          body.bccRecipients = opts.bcc.split(",").map((e: string) => ({
            emailAddress: { address: e.trim() },
          }));
        }
        if (task) body.internetMessageHeaders = taskHeaders(task);

        const attachPaths: string[] = opts.attach || [];
        let loaded: ReturnType<typeof loadAll> = [];
        if (attachPaths.length > 0) {
          loaded = loadAll(attachPaths);
          const smallInline = loaded.filter((a) => a.size <= INLINE_LIMIT_BYTES);
          if (smallInline.length > 0) {
            body.attachments = smallInline.map(toFileAttachmentJson);
          }
        }

        const data = await graphRequest("/me/messages", {
          method: "POST",
          body: JSON.stringify(body),
        });
        if (task) await ensureOrDelete(data.id, task);

        // Upload any large attachments after draft creation
        if (attachPaths.length > 0 && hasLarge(attachPaths)) {
          const largePaths = loaded.filter((a) => a.size > INLINE_LIMIT_BYTES).map((a) => a.path);
          await attachAllToDraft(data.id, largePaths);
        }

        const link = await owaUrl(data.id);
        if (attachPaths.length > 0) {
          out({
            ...data,
            owaUrl: link,
            attachments: loaded.map((a) => ({ name: a.name, size: a.size })),
          });
        } else {
          out({ ...data, owaUrl: link });
        }
      } catch (e: any) { err(e.message, failCode(e, "CREATE_FAILED")); }
    });

  drafts
    .command("url")
    .description("Print the OWA browser URL for a draft (open it with: open \"$(...)\")")
    .requiredOption("--id <id>", "Draft ID")
    .option("--folder <folder>", "OWA folder segment", "drafts")
    .action(async (opts) => {
      try {
        const link = await owaUrl(opts.id, opts.folder);
        if (!link) err("Could not translate that ID to an OWA URL", "NO_URL");
        out({ id: opts.id, owaUrl: link });
      } catch (e: any) { err(e.message, "URL_FAILED"); }
    });

  drafts
    .command("reply")
    .description("Create a reply draft")
    .requiredOption("--id <id>", "Message ID to reply to")
    .option("--text <text>", "Plain text body")
    .option("--html <html>", "HTML body")
    .option("--text-file <path>", "Plain text body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--html-file <path>", "HTML body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--reply-all", "Reply to all")
    .option("--attach <path>", "File to attach (repeatable)", collect, [])
    .option("--task <number>", "Task number: adds the header X-GXB-Task to the draft (sends keep it)")
    .action(async (opts) => {
      applyBodyFilesOrExit(opts);
      try {
        const task = parseTask(opts.task);
        const endpoint = opts.replyAll ? "createReplyAll" : "createReply";
        const body: any = {};
        if (opts.text || opts.html) {
          body.comment = opts.html || opts.text;
        }
        if (task) body.message = { internetMessageHeaders: taskHeaders(task) };
        const data = await graphRequest(`/me/messages/${opts.id}/${endpoint}`, {
          method: "POST",
          body: JSON.stringify(body),
        });
        if (task) await ensureOrDelete(data.id, task);

        const attachPaths: string[] = opts.attach || [];
        if (attachPaths.length > 0) {
          const attached = await attachAllToDraft(data.id, attachPaths);
          out({ ...data, attachments: attached.map((a) => ({ name: a.name, size: a.size })) });
          return;
        }
        out(data);
      } catch (e: any) { err(e.message, failCode(e, "REPLY_DRAFT_FAILED")); }
    });

  drafts
    .command("forward")
    .description("Create a forward draft")
    .requiredOption("--id <id>", "Message ID to forward")
    .option("--to <addresses>", "Comma-separated recipients")
    .option("--text <text>", "Plain text note above the forwarded message")
    .option("--html <html>", "HTML note above the forwarded message")
    .option("--text-file <path>", "Plain text body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--html-file <path>", "HTML body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--cc <addresses>", "Comma-separated CC")
    .option("--bcc <addresses>", "Comma-separated BCC")
    .option("--attach <path>", "Extra file to attach (repeatable)", collect, [])
    .action(async (opts) => {
      applyBodyFilesOrExit(opts);
      try {
        const addrs = (s?: string) =>
          s ? s.split(",").map((e: string) => ({ emailAddress: { address: e.trim() } })) : undefined;
        const data = await graphRequest(`/me/messages/${opts.id}/createForward`, {
          method: "POST",
          body: JSON.stringify({
            comment: opts.html || opts.text || "",
            message: {
              toRecipients: addrs(opts.to),
              ccRecipients: addrs(opts.cc),
              bccRecipients: addrs(opts.bcc),
            },
          }),
        });

        const attachPaths: string[] = opts.attach || [];
        const attached = attachPaths.length > 0 ? await attachAllToDraft(data.id, attachPaths) : [];
        const owa = await owaUrl(data.id);
        out({ ...data, owaUrl: owa, attachments: attached.map((a) => ({ name: a.name, size: a.size })) });
      } catch (e: any) { err(e.message, "FORWARD_DRAFT_FAILED"); }
    });

  drafts
    .command("update")
    .description("Update a draft")
    .requiredOption("--id <id>", "Draft message ID")
    .option("--to <addresses>", "Comma-separated recipients")
    .option("--subject <subject>", "Subject line")
    .option("--text <text>", "Plain text body")
    .option("--html <html>", "HTML body")
    .option("--text-file <path>", "Plain text body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--html-file <path>", "HTML body from a file (0600, regular file, max 1 MB; not with --text/--html)")
    .option("--cc <addresses>", "Comma-separated CC")
    .option("--bcc <addresses>", "Comma-separated BCC")
    .option("--attach <path>", "File to attach (repeatable)", collect, [])
    .action(async (opts) => {
      applyBodyFilesOrExit(opts);
      try {
        const body: any = {};
        if (opts.subject) body.subject = opts.subject;
        if (opts.text || opts.html) {
          body.body = {
            contentType: opts.html ? "HTML" : "Text",
            content: opts.html || opts.text,
          };
        }
        if (opts.to) {
          body.toRecipients = opts.to.split(",").map((e: string) => ({
            emailAddress: { address: e.trim() },
          }));
        }
        if (opts.cc) {
          body.ccRecipients = opts.cc.split(",").map((e: string) => ({
            emailAddress: { address: e.trim() },
          }));
        }
        if (opts.bcc) {
          body.bccRecipients = opts.bcc.split(",").map((e: string) => ({
            emailAddress: { address: e.trim() },
          }));
        }
        const data = await graphRequest(`/me/messages/${opts.id}`, {
          method: "PATCH",
          body: JSON.stringify(body),
        });

        const attachPaths: string[] = opts.attach || [];
        if (attachPaths.length > 0) {
          const attached = await attachAllToDraft(opts.id, attachPaths);
          out({ ...data, attachments: attached.map((a) => ({ name: a.name, size: a.size, id: a.id })) });
          return;
        }
        out(data);
      } catch (e: any) { err(e.message, "UPDATE_FAILED"); }
    });

  drafts
    .command("send")
    .description("Send a draft")
    .requiredOption("--id <id>", "Draft message ID")
    .option("--at <time>", "Schedule: ISO time with offset, e.g. 2026-09-28T08:30:00-05:00. Exchange holds it in Outbox until then.")
    .action(async (opts) => {
      try {
        // Read the draft's recipients and subject for the send log (never the body), and its ids and
        // headers for the task record (X-GXB-Task, set by drafts create/reply --task).
        let d: any = null;
        try {
          d = await graphRequest(`/me/messages/${opts.id}?$select=subject,toRecipients,ccRecipients,bccRecipients,internetMessageId,conversationId,internetMessageHeaders`);
        } catch {
          /* logged with nulls below */
          console.error("Warning: could not read the draft before sending. If it carries X-GXB-Task, nothing is recorded on the task. The send goes on.");
        }
        const task = taskOfDraft(d);
        // After a good send: record it on the task. A failure is a warning, never a second send.
        const record = async () => task && d
          ? { taskRecord: await recordSend(
              task,
              { internetMessageId: d.internetMessageId, conversationId: d.conversationId ?? null, id: opts.id },
              recipientDomains(d.toRecipients, d.ccRecipients, d.bccRecipients),
            ) }
          : {};
        const info = (kind: "draft_send" | "draft_send_scheduled") => ({
          kind,
          to: d ? d.toRecipients || [] : null,
          cc: d ? d.ccRecipients || [] : null,
          bcc: d ? d.bccRecipients || [] : null,
          subject: d && typeof d.subject === "string" ? d.subject : null,
          subjectNote: "could not read the draft before sending",
          message_id: opts.id,
        });
        if (opts.at) {
          const at = new Date(opts.at);
          if (isNaN(at.getTime())) err(`--at is not a valid time: ${opts.at}`, "USAGE");
          if (at.getTime() <= Date.now()) err(`--at is in the past: ${opts.at}`, "USAGE");
          // PR_DEFERRED_SEND_TIME: Exchange keeps the sent message in Outbox and
          // delivers it at this time, even when no client is running.
          await graphRequest(`/me/messages/${opts.id}`, {
            method: "PATCH",
            body: JSON.stringify({
              singleValueExtendedProperties: [{ id: "SystemTime 0x3FEF", value: at.toISOString() }],
            }),
          });
          await loggedSend(info("draft_send_scheduled"), () =>
            graphRequest(`/me/messages/${opts.id}/send`, { method: "POST" }));
          out({ message: "Draft scheduled", sendAt: at.toISOString(), ...(await record()) });
          return;
        }
        await loggedSend(info("draft_send"), () =>
          graphRequest(`/me/messages/${opts.id}/send`, { method: "POST" }));
        out({ message: "Draft sent", ...(await record()) });
      } catch (e: any) { err(e.message, failCode(e, "SEND_FAILED")); }
    });

  drafts
    .command("delete")
    .description("Delete a draft")
    .requiredOption("--id <id>", "Draft message ID")
    .action(async (opts) => {
      try {
        await graphRequest(`/me/messages/${opts.id}`, { method: "DELETE" });
        out({ message: "Draft deleted" });
      } catch (e: any) { err(e.message, "DELETE_FAILED"); }
    });

  drafts
    .command("attach")
    .description("Attach file(s) to a draft")
    .requiredOption("--id <id>", "Draft message ID")
    .requiredOption("--file <path>", "File to attach (repeatable)", collect, [])
    .action(async (opts) => {
      try {
        const paths: string[] = opts.file || [];
        if (paths.length === 0) {
          err("At least one --file is required", "MISSING_FILE");
        }
        const attached = await attachAllToDraft(opts.id, paths);
        out({ attached });
      } catch (e: any) { err(e.message, "ATTACH_FAILED"); }
    });

  drafts
    .command("detach")
    .description("Remove an attachment from a draft")
    .requiredOption("--id <id>", "Draft message ID")
    .requiredOption("--attachment-id <attId>", "Attachment ID to remove")
    .action(async (opts) => {
      try {
        await graphRequest(`/me/messages/${opts.id}/attachments/${opts.attachmentId}`, {
          method: "DELETE",
        });
        out({ message: "Attachment removed" });
      } catch (e: any) { err(e.message, "DETACH_FAILED"); }
    });
}
