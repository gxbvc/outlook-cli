import { test, beforeEach, after } from "node:test";
import assert from "node:assert/strict";
import { Command } from "commander";
import { mkdtempSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

process.env.OUTLOOK_CLIENT_ID ||= "test";
process.env.OUTLOOK_CLIENT_SECRET ||= "test";
process.env.OUTLOOK_TENANT_ID ||= "test";

const { setTransportForTests, GraphError } = await import("../src/graph.js");
const { registerEmails } = await import("../src/commands/emails.js");
const { registerDrafts } = await import("../src/commands/drafts.js");
const { parseTask } = await import("../src/senddraft.js");

type Call = { path: string; method: string; body: any };
let calls: Call[] = [];
let lines: string[] = [];
let logPath = "";
let drafts: Record<string, any> = {};
let keepHeaders = true;       // false: Graph drops internetMessageHeaders (create and PATCH)
let withImid = true;          // false: drafts come back with no internetMessageId
let sendError: Error | null = null;
const realLog = console.log;
const realExit = process.exit;

const IMID = "<AAA111@mail.example.test>";
const SUBJECT = "Plain subject 7731";
const rcpt = (...a: string[]) => a.map((address) => ({ emailAddress: { address } }));

function makeDraft(id: string, body: any) {
  const d: any = {
    id,
    conversationId: "CONV9",
    subject: body?.subject ?? "RE: original",
    toRecipients: body?.toRecipients ?? rcpt("sender@example.test"),
    ccRecipients: body?.ccRecipients ?? [],
    bccRecipients: body?.bccRecipients ?? [],
    internetMessageHeaders: keepHeaders ? body?.internetMessageHeaders ?? body?.message?.internetMessageHeaders : undefined,
  };
  if (withImid) d.internetMessageId = IMID;
  drafts[id] = d;
  return d;
}

beforeEach(() => {
  calls = [];
  lines = [];
  drafts = {};
  keepHeaders = true;
  withImid = true;
  sendError = null;
  logPath = join(mkdtempSync(join(tmpdir(), "olsd-test-")), "state", "sends.jsonl");
  process.env.OUTLOOK_CLI_SEND_LOG = logPath;
  process.env.OUTLOOK_USER = "agent@example.test";
  setTransportForTests(async (path, options) => {
    const method = String(options.method || "GET");
    const body = options.body ? JSON.parse(String(options.body)) : undefined;
    calls.push({ path, method, body });
    const p = path.replace(/^\/users\/[^/]+/, "/me");
    if (method === "POST" && p === "/me/messages") return makeDraft("NEW1", body);
    if (method === "POST" && /\/createReply(All)?$/.test(p)) return makeDraft("RDRAFT", body);
    if (method === "POST" && /\/send$/.test(p)) {
      if (sendError) throw sendError;
      return null;
    }
    const m = p.match(/^\/me\/messages\/([^/?]+)(\?.*)?$/);
    if (m && method === "GET") return drafts[m[1]] ?? { id: m[1] };
    if (m && method === "PATCH") {
      const d = drafts[m[1]];
      if (d && body.internetMessageHeaders && keepHeaders) d.internetMessageHeaders = body.internetMessageHeaders;
      if (d && body.internetMessageId) d.internetMessageId = body.internetMessageId;
      return d ?? null;
    }
    return null;
  });
  console.log = (s: string) => { lines.push(String(s)); };
  (process as any).exit = (code?: number) => { throw new Error(`exit ${code}`); };
});

after(() => {
  console.log = realLog;
  process.exit = realExit;
  setTransportForTests(null);
  delete process.env.OUTLOOK_USER;
});

async function run(...args: string[]) {
  const program = new Command();
  program.exitOverride();
  registerEmails(program);
  registerDrafts(program);
  await program.parseAsync(["node", "outlook-cli", ...args]);
}

const last = () => JSON.parse(lines[lines.length - 1]);
const logRecs = () => readFileSync(logPath, "utf8").trim().split("\n").map((l) => JSON.parse(l));
const was = (method: string, re: RegExp) => calls.some((c) => c.method === method && re.test(c.path));

// ---- parseTask ----

test("parseTask: digits only, # dropped, anything else refused", () => {
  assert.equal(parseTask(undefined), undefined);
  assert.equal(parseTask("11498"), "11498");
  assert.equal(parseTask("#11498"), "11498");
  for (const bad of ["", "abc", "12 34", "1\r\nBcc: x@y.test", "-5", "1".repeat(13)]) {
    assert.throws(() => parseTask(bad), /Invalid --task/, bad);
  }
});

// ---- send ----

test("send: always a draft, never /sendMail; prints internetMessageId, conversationId and the Graph id", async () => {
  await run("emails", "send", "--to", "bob@example.test", "--subject", SUBJECT, "--text", "hi");
  assert.deepEqual(calls.map((c) => `${c.method} ${c.path.replace(/^\/users\/[^/]+/, "/me")}`), [
    "POST /me/messages",
    "POST /me/messages/NEW1/send",
  ]);
  assert.equal(calls[0].body.internetMessageHeaders, undefined, "no header without --task");
  assert.deepEqual(last(), {
    ok: true,
    data: { message: "Email sent", internetMessageId: IMID, conversationId: "CONV9", id: "NEW1" },
  });
});

test("send keeps the ids in the send log (attempt line), no subject text", async () => {
  await run("emails", "send", "--to", "bob@example.test", "--subject", SUBJECT, "--text", "hi", "--task", "11498");
  const [a, r] = logRecs();
  assert.equal(a.phase, "attempt");
  assert.equal(a.internet_message_id, IMID);
  assert.equal(a.conversation_id, "CONV9");
  assert.equal(a.draft_id, "NEW1");
  assert.equal(a.task, "11498");
  assert.equal(r.ok, true);
  assert.ok(!readFileSync(logPath, "utf8").includes("Plain subject"));
});

test("send --task: header on the draft, checked, subject and body unchanged", async () => {
  await run("emails", "send", "--to", "bob@example.test", "--subject", SUBJECT, "--text", "hi", "--task", "#11498");
  assert.deepEqual(calls[0].body.internetMessageHeaders, [{ name: "X-GXB-Task", value: "11498" }]);
  assert.equal(calls[0].body.subject, SUBJECT);
  assert.ok(!JSON.stringify(calls[0].body.body).includes("11498"));
  assert.ok(calls.some((c) => c.method === "GET" && c.path.includes("internetMessageHeaders")));
  assert.equal(last().data.task, "11498");
  assert.ok(was("POST", /\/NEW1\/send$/));
});

test("send --task with a bad number sends nothing and makes no Graph call", async () => {
  await assert.rejects(run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "abc"), /exit 1/);
  assert.equal(calls.length, 0);
  assert.equal(last().code, "USAGE");
});

test("send --task: Graph drops the header, the draft is deleted and nothing is sent", async () => {
  keepHeaders = false;
  await assert.rejects(run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "11498"), /exit 1/);
  assert.match(last().error, /did not keep the X-GXB-Task header/);
  assert.ok(!was("POST", /\/send$/));
  assert.ok(was("DELETE", /\/messages\/NEW1$/));
});

test("a draft with no internetMessageId gets one of ours before the send", async () => {
  withImid = false;
  await run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x");
  const patch = calls.find((c) => c.method === "PATCH")!;
  assert.match(patch.body.internetMessageId, /^<gxb-[0-9a-f]{32}@example\.test>$/);
  assert.equal(last().data.internetMessageId, patch.body.internetMessageId);
  assert.equal(logRecs()[0].internet_message_id, patch.body.internetMessageId);
  assert.ok(calls.findIndex((c) => c.method === "PATCH") < calls.findIndex((c) => /\/send$/.test(c.path)));
});

test("a failed send (4xx) deletes the draft", async () => {
  sendError = new GraphError(400, "Graph API 400: bad");
  await assert.rejects(run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x"), /exit 1/);
  assert.ok(was("DELETE", /\/messages\/NEW1$/));
  assert.deepEqual(logRecs().map((r) => r.phase + ":" + r.ok), ["attempt:undefined", "result:false"]);
});

test("a send that may have gone out (network error, 5xx) keeps the draft and says where it is", async () => {
  for (const e of [new Error("socket hang up"), new GraphError(503, "Graph API 503: down")]) {
    calls = []; lines = []; sendError = e;
    await assert.rejects(run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x"), /exit 1/);
    assert.ok(!was("DELETE", /\/messages\/NEW1$/));
    assert.match(last().error, /draft NEW1 was not deleted; check Sent Items/);
  }
});

// ---- reply ----

test("reply --task: header in createReply, checked, thread kept, ids printed", async () => {
  await run("emails", "reply", "--id", "MSG1", "--text", "Thanks", "--task", "11498");
  const create = calls[0];
  assert.match(create.path, /\/MSG1\/createReply$/);
  assert.deepEqual(create.body.message.internetMessageHeaders, [{ name: "X-GXB-Task", value: "11498" }]);
  assert.ok(!create.body.comment.includes("11498"));
  assert.ok(was("POST", /\/RDRAFT\/send$/));
  assert.deepEqual(last().data, {
    message: "Reply sent", internetMessageId: IMID, conversationId: "CONV9", id: "RDRAFT", task: "11498",
  });
});

test("reply --task: header not kept by createReply, one PATCH puts it on the draft", async () => {
  // createReply ignores message.internetMessageHeaders; PATCH keeps it
  setTransportForTests(async (path, options) => {
    const method = String(options.method || "GET");
    const body = options.body ? JSON.parse(String(options.body)) : undefined;
    calls.push({ path, method, body });
    const p = path.replace(/^\/users\/[^/]+/, "/me");
    if (/\/createReply$/.test(p)) { drafts.RDRAFT = { id: "RDRAFT", internetMessageId: IMID, conversationId: "CONV9", toRecipients: [], ccRecipients: [], bccRecipients: [] }; return drafts.RDRAFT; }
    if (method === "PATCH") { drafts.RDRAFT.internetMessageHeaders = body.internetMessageHeaders; return null; }
    if (method === "GET") return drafts.RDRAFT;
    return null;
  });
  await run("emails", "reply", "--id", "MSG1", "--text", "x", "--task", "11498");
  assert.equal(calls.filter((c) => c.method === "PATCH").length, 1);
  assert.ok(was("POST", /\/RDRAFT\/send$/));
});

test("reply --task: Graph never keeps the header, the draft is deleted and nothing is sent", async () => {
  keepHeaders = false;
  await assert.rejects(run("emails", "reply", "--id", "MSG1", "--text", "x", "--task", "11498"), /exit 1/);
  assert.ok(!was("POST", /\/send$/));
  assert.ok(was("DELETE", /\/messages\/RDRAFT$/));
});

test("reply --task with added recipients: recipients PATCH and header both on the draft", async () => {
  await run("emails", "reply", "--id", "MSG1", "--text", "x", "--cc", "added@example.test", "--task", "11498");
  assert.ok(calls.some((c) => c.method === "PATCH" && c.body.ccRecipients));
  assert.deepEqual(logRecs()[0].cc, ["added@example.test"]);
  assert.equal(logRecs()[0].task, "11498");
  assert.ok(was("POST", /\/RDRAFT\/send$/));
});

test("reply without --task: no header, no extra Graph call", async () => {
  await run("emails", "reply", "--id", "MSG1", "--text", "x");
  assert.equal(calls[0].body.message, undefined);
  assert.equal(calls.length, 2);
});

// ---- drafts ----

test("drafts create --task and drafts reply --task put the header on the draft", async () => {
  await run("drafts", "create", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "11498");
  assert.deepEqual(calls[0].body.internetMessageHeaders, [{ name: "X-GXB-Task", value: "11498" }]);
  calls = [];
  await run("drafts", "reply", "--id", "MSG1", "--text", "x", "--task", "11498");
  assert.deepEqual(calls[0].body.message.internetMessageHeaders, [{ name: "X-GXB-Task", value: "11498" }]);
  assert.ok(!was("POST", /\/send$/), "drafts are never sent here");
});

test("drafts reply --task: header lost, the draft is deleted", async () => {
  keepHeaders = false;
  await assert.rejects(run("drafts", "reply", "--id", "MSG1", "--text", "x", "--task", "11498"), /exit 1/);
  assert.ok(was("DELETE", /\/messages\/RDRAFT$/));
});
