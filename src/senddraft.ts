// Send through a draft, so the message ids are known BEFORE the send.
//
// `emails send` and `emails reply` never call /sendMail, /reply or /replyAll (they return no id).
// They build a draft (POST /me/messages, or createReply / createReplyAll), read the draft's
// internetMessageId and conversationId, write them to the send log, then POST .../send.
// Exchange keeps the draft's internetMessageId on the sent copy. That id is the RFC Message-ID
// that later replies carry in In-Reply-To and References.
//
// --task ID puts the header X-GXB-Task: ID on the draft (internetMessageHeaders). It never
// touches the subject or the body. If Graph does not keep the header, nothing is sent.
import { randomBytes } from "crypto";
import { graphRequest, GraphError } from "./graph.js";
import { loggedSend, SendLogError, type SendInfo } from "./sendlog.js";

export const TASK_HEADER = "X-GXB-Task";

export class UsageError extends Error {
  code = "USAGE";
}

// A task number: digits only (a leading # is dropped). Anything else is refused before any Graph call.
export function parseTask(value?: string): string | undefined {
  if (value === undefined) return undefined;
  const n = String(value).trim().replace(/^#/, "");
  if (!/^\d{1,12}$/.test(n)) throw new UsageError(`Invalid --task: ${value} (use the task number, digits only)`);
  return n;
}

export function taskHeaders(task?: string): { name: string; value: string }[] | undefined {
  return task ? [{ name: TASK_HEADER, value: task }] : undefined;
}

export interface DraftIds {
  id: string;
  internetMessageId: string;
  conversationId: string | null;
}

function domainOf(draft: any): string {
  const addr: string | undefined = draft?.from?.emailAddress?.address || process.env.OUTLOOK_USER;
  const d = addr?.split("@")[1];
  return d || "gxb.vc";
}

// The ids of a draft Graph just returned. If Graph left the internetMessageId out, read it; if the
// draft still has none, set our own (a draft's internetMessageId can be written). No id, no send.
export async function draftIds(draft: any): Promise<DraftIds> {
  if (!draft?.id) throw new Error("Graph returned no draft id");
  let imid: string | null = draft.internetMessageId || null;
  let conv: string | null = draft.conversationId || null;
  if (!imid || !conv) {
    const got = await graphRequest(`/me/messages/${draft.id}?$select=id,internetMessageId,conversationId`);
    imid = imid || got?.internetMessageId || null;
    conv = conv || got?.conversationId || null;
  }
  if (!imid) {
    imid = `<gxb-${randomBytes(16).toString("hex")}@${domainOf(draft)}>`;
    await graphRequest(`/me/messages/${draft.id}`, { method: "PATCH", body: JSON.stringify({ internetMessageId: imid }) });
  }
  return { id: draft.id, internetMessageId: imid, conversationId: conv };
}

// The draft must carry X-GXB-Task: task. Try the draft as built; if the header is missing, PATCH it
// once; if it is still missing, refuse (the caller deletes the draft and nothing is sent).
export async function ensureTaskHeader(draftId: string, task: string): Promise<void> {
  const has = async () => {
    const m = await graphRequest(`/me/messages/${draftId}?$select=id,internetMessageHeaders`);
    return (m?.internetMessageHeaders || []).some(
      (h: any) => String(h?.name).toLowerCase() === TASK_HEADER.toLowerCase() && String(h?.value).trim() === task,
    );
  };
  if (await has()) return;
  await graphRequest(`/me/messages/${draftId}`, {
    method: "PATCH",
    body: JSON.stringify({ internetMessageHeaders: taskHeaders(task) }),
  });
  if (await has()) return;
  throw new Error(`Graph did not keep the ${TASK_HEADER} header on the draft. Nothing was sent.`);
}

// What `emails send` and `emails reply` print about the mail they sent. `id` is the Graph id the
// message had when it was sent (Exchange moves it to Sent Items, where the id can change).
// internetMessageId is the RFC Message-ID that replies will carry.
export function sentIds(s: { id: string; internetMessageId: string; conversationId: string | null; task?: string }) {
  return {
    internetMessageId: s.internetMessageId,
    conversationId: s.conversationId,
    id: s.id,
    ...(s.task ? { task: s.task } : {}),
  };
}

// 4xx from Graph, or a refused send log: the mail was not sent, so the draft is safe to delete.
function definitelyNotSent(e: unknown): boolean {
  if (e instanceof SendLogError) return true;
  return e instanceof GraphError && e.status >= 400 && e.status < 500;
}

// Run `build` (creates the draft and returns it), then send it through the log. `build` calls
// track(id) as soon as the draft exists, so a later failure in build still cleans up. On a failure
// the draft is deleted when that is safe; otherwise (the send may have gone out) the error says
// where the draft is. Returns the ids to print.
export async function sendThroughDraft(
  build: (track: (id: string) => void) => Promise<{ draft: any; info: Omit<SendInfo, "internet_message_id" | "conversation_id" | "draft_id">; task?: string }>,
): Promise<{ id: string; draftId: string; internetMessageId: string; conversationId: string | null; task?: string }> {
  const st: { draftId: string | null } = { draftId: null };
  let sendStarted = false;
  try {
    const built = await build((id) => { st.draftId = id; });
    st.draftId = built.draft?.id || st.draftId;
    if (built.task && st.draftId) await ensureTaskHeader(st.draftId, built.task);
    const ids = await draftIds(built.draft);
    sendStarted = true;
    await loggedSend(
      {
        ...built.info,
        internet_message_id: ids.internetMessageId,
        conversation_id: ids.conversationId || undefined,
        draft_id: ids.id,
        task: built.task,
      },
      () => graphRequest(`/me/messages/${ids.id}/send`, { method: "POST" }),
    );
    return {
      id: ids.id, draftId: ids.id,
      internetMessageId: ids.internetMessageId, conversationId: ids.conversationId,
      ...(built.task ? { task: built.task } : {}),
    };
  } catch (e: any) {
    const draftId = st.draftId;
    if (draftId) {
      if (!sendStarted || definitelyNotSent(e)) {
        try {
          await graphRequest(`/me/messages/${draftId}`, { method: "DELETE" });
        } catch {
          e.message += ` The draft ${draftId} could not be deleted; check Drafts.`;
        }
      } else {
        e.message += ` The send may have gone out. The draft ${draftId} was not deleted; check Sent Items.`;
      }
    }
    throw e;
  }
}
