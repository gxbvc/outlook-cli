// Record a send on a task (--task N), after the send went through.
//
// Calls `tasks-cli --profile email-recorder:outlook emails record N ...` with the internetMessageId of the
// sent mail, the Graph id, the conversation id and the recipient DOMAINS (never an address). The mail is
// already sent when this runs, so a failure is a warning (stderr and the printed result), never an error.
// GXB_TASKS_CLI names another tasks-cli program (the tests use a fake).
import { execFile } from "child_process";

export interface RecordResult {
  recorded: boolean;
  id?: string;
  warning?: string;
}

type Recipients = { emailAddress?: { address?: string } }[] | undefined;

export const RECORD_TIMEOUT_MS = 30_000;

// Lower case, once each, sorted. An address with no domain is dropped.
export function recipientDomains(...lists: Recipients[]): string[] {
  const seen = new Set<string>();
  for (const list of lists) {
    for (const r of list || []) {
      const domain = String(r?.emailAddress?.address || "").split("@")[1]?.trim().toLowerCase();
      if (domain) seen.add(domain);
    }
  }
  return [...seen].sort();
}

function warn(text: string): RecordResult {
  console.error(`Warning: ${text}. The email was sent.`);
  return { recorded: false, warning: text };
}

export async function recordSend(
  task: string,
  sent: { internetMessageId: string; conversationId: string | null; id: string },
  domains: string[],
): Promise<RecordResult> {
  if (!sent.internetMessageId || !sent.conversationId) {
    return warn("the sent mail has no Message-ID or conversation id, so nothing was recorded on the task");
  }
  const program = process.env.GXB_TASKS_CLI || "tasks-cli";
  const argv = [
    "--profile", "email-recorder:outlook", "emails", "record", task, "--account", "outlook",
    `--sent-message-id=${sent.internetMessageId}`, `--provider-message-id=${sent.id}`,
    `--thread-id=${sent.conversationId}`, `--recipient-domains=${domains.join(",")}`,
  ];
  return new Promise<RecordResult>((resolve) => {
    try {
      execFile(program, argv, { timeout: RECORD_TIMEOUT_MS, maxBuffer: 1 << 20 }, (error, stdout) => {
        try {
          const answer = JSON.parse(String(stdout || "").trim().split("\n").pop() || "");
          if (!error && answer?.ok) return resolve({ recorded: true, id: answer?.data?.id });
          resolve(warn(`tasks-cli did not record the send: ${answer?.code ?? ""} ${answer?.error ?? ""}`.trim().slice(0, 300)));
        } catch {
          resolve(warn(`could not record the send on the task: ${error ? (error as any).code || "tasks-cli failed" : "unreadable answer"}`));
        }
      });
    } catch (e: any) {
      resolve(warn(`could not record the send on the task: ${e?.code || "tasks-cli failed"}`));
    }
  });
}
