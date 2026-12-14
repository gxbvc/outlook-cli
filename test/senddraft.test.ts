import { test, beforeEach, after } from "node:test";
import assert from "node:assert/strict";
import { Command } from "commander";
import { mkdtempSync, readFileSync, writeFileSync, chmodSync, existsSync } from "node:fs";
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
let failRead = false;         // true: GET of a draft fails (the read before drafts send)
let recLog = "";               // the fake tasks-cli appends its arguments here, one per line
let recStderr: string[] = [];
const realError = console.error;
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
  failRead = false;
  const tmp = mkdtempSync(join(tmpdir(), "olsd-test-"));
  logPath = join(tmp, "state", "sends.jsonl");
  // A fake tasks-cli: logs its arguments and prints FAKE_OUT (default: a recorded row), exits FAKE_EXIT.
  recLog = join(tmp, "record-args.txt");
  const fake = join(tmp, "fake-tasks-cli");
  writeFileSync(fake, `#!/bin/sh\nprintf '%s\\n' "$@" >> "${recLog}"\necho "$FAKE_OUT"\nexit \${FAKE_EXIT:-0}\n`);
  chmodSync(fake, 0o755);
  process.env.GXB_TASKS_CLI = fake;
  process.env.FAKE_OUT = JSON.stringify({ ok: true, data: { id: "row1" } });
  process.env.FAKE_EXIT = "0";
  recStderr = [];
  console.error = (s: string) => { recStderr.push(String(s)); };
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
    if (m && method === "GET" && failRead) throw new Error("Graph read failed");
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
  console.error = realError;
  delete process.env.GXB_TASKS_CLI;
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
    taskRecord: { recorded: true, id: "row1" },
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

// ---- recording the send on the task (--task) ----

const recArgs = () => (existsSync(recLog) ? readFileSync(recLog, "utf8").trim().split("\n") : []);

test("send --task records the internetMessageId, ids and recipient domains only", async () => {
  await run("emails", "send", "--to", "Bob@Example.test,ann@gxb.vc", "--cc", "dan@Other.test", "--bcc", "hid@gxb.vc",
    "--subject", SUBJECT, "--text", "hi", "--task", "#11498");
  assert.deepEqual(recArgs(), [
    "--profile", "email-recorder:outlook", "emails", "record", "11498", "--account", "outlook",
    `--sent-message-id=${IMID}`, "--provider-message-id=NEW1", "--thread-id=CONV9",
    "--recipient-domains=example.test,gxb.vc,other.test",
  ]);
  assert.ok(!recArgs().some((a) => /bob|ann|dan|hid/i.test(a)), "no address reaches the record call");
  assert.deepEqual(last().data.taskRecord, { recorded: true, id: "row1" });
  assert.ok(logRecs()[0].phase === "attempt");
});

test("send without --task calls nothing", async () => {
  await run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x");
  assert.deepEqual(recArgs(), []);
  assert.equal(last().data.taskRecord, undefined);
});

test("reply --task records the domains of the reply recipients, added ones included", async () => {
  await run("emails", "reply", "--id", "MSG1", "--text", "x", "--cc", "added@Third.test", "--task", "11498");
  const args = recArgs();
  assert.ok(args.includes("11498"));
  assert.ok(args.includes("--recipient-domains=example.test,third.test"));
  assert.ok(args.includes(`--sent-message-id=${IMID}`));
  assert.ok(args.includes("--thread-id=CONV9"));
  assert.ok(!args.some((a) => /sender@|added@/.test(a)));
});

test("a failing tasks-cli is a warning: the send stands and the command succeeds", async () => {
  process.env.FAKE_OUT = JSON.stringify({ ok: false, error: "Key is revoked", code: "unauthorized" });
  process.env.FAKE_EXIT = "1";
  await run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "11498");
  assert.ok(was("POST", /\/NEW1\/send$/));
  const data = last().data;
  assert.equal(last().ok, true);
  assert.equal(data.message, "Email sent");
  assert.equal(data.taskRecord.recorded, false);
  assert.match(data.taskRecord.warning, /unauthorized/);
  assert.ok(recStderr.some((l) => /Warning: .*The email was sent\./.test(l)));
});

test("garbage output and a missing tasks-cli are warnings too", async () => {
  process.env.FAKE_OUT = "not json";
  await run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "11498");
  assert.equal(last().data.taskRecord.recorded, false);
  process.env.GXB_TASKS_CLI = "/nonexistent/tasks-cli";
  lines = [];
  await run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "11498");
  assert.equal(last().ok, true);
  assert.equal(last().data.taskRecord.recorded, false);
});

test("a failed send records nothing", async () => {
  sendError = new GraphError(400, "Graph API 400: bad");
  await assert.rejects(run("emails", "send", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "11498"), /exit 1/);
  assert.deepEqual(recArgs(), []);
});

// ---- drafts send records the send on the task (header X-GXB-Task on the draft) ----

const sends = () => calls.filter((c) => c.method === "POST" && /\/send$/.test(c.path)).length;

test("drafts send: a draft with X-GXB-Task records once, ids and domains only", async () => {
  await run("drafts", "create", "--to", "Bob@Example.test", "--cc", "dan@Other.test", "--subject", "s", "--text", "x", "--task", "123");
  lines = [];
  await run("drafts", "send", "--id", "NEW1");
  assert.equal(sends(), 1);
  assert.deepEqual(recArgs(), [
    "--profile", "email-recorder:outlook", "emails", "record", "123", "--account", "outlook",
    `--sent-message-id=${IMID}`, "--provider-message-id=NEW1", "--thread-id=CONV9",
    "--recipient-domains=example.test,other.test",
  ]);
  assert.ok(!recArgs().some((a) => /bob|dan/i.test(a)), "no address reaches the record call");
  assert.equal(last().data.message, "Draft sent");
  assert.deepEqual(last().data.taskRecord, { recorded: true, id: "row1" });
});

test("drafts send: a draft with no header records nothing and prints no taskRecord", async () => {
  await run("drafts", "create", "--to", "bob@example.test", "--subject", "s", "--text", "x");
  lines = [];
  await run("drafts", "send", "--id", "NEW1");
  assert.equal(sends(), 1);
  assert.deepEqual(recArgs(), []);
  assert.deepEqual(last().data, { message: "Draft sent" });
});

test("drafts send: a header that is not a task number records nothing", async () => {
  await run("drafts", "create", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "123");
  drafts.NEW1.internetMessageHeaders = [{ name: "X-GXB-Task", value: "12 34" }];
  await run("drafts", "send", "--id", "NEW1");
  assert.equal(sends(), 1);
  assert.deepEqual(recArgs(), []);
});

test("drafts send: tasks-cli fails, the send stands once, warning on stderr, recorded false", async () => {
  process.env.FAKE_OUT = JSON.stringify({ ok: false, error: "Key is revoked", code: "unauthorized" });
  process.env.FAKE_EXIT = "1";
  await run("drafts", "create", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "123");
  lines = [];
  await run("drafts", "send", "--id", "NEW1");
  assert.equal(sends(), 1);
  assert.equal(last().ok, true);
  assert.equal(last().data.taskRecord.recorded, false);
  assert.ok(recStderr.some((l) => /Warning: .*The email was sent\./.test(l)));
  assert.equal(recArgs().filter((a) => a === "record").length, 1, "one try, no retry");
});

test("drafts send: the read before the send fails, the send still happens once, warning printed, no record", async () => {
  await run("drafts", "create", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "123");
  lines = [];
  failRead = true;
  await run("drafts", "send", "--id", "NEW1");
  assert.equal(sends(), 1);
  assert.deepEqual(recArgs(), []);
  assert.ok(recStderr.some((l) => /could not read the draft before sending/.test(l)));
  assert.equal(last().data.taskRecord, undefined);
});

test("drafts send --at: records after the schedule call, same rule", async () => {
  await run("drafts", "create", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "123");
  lines = [];
  const at = new Date(Date.now() + 3600_000).toISOString();
  await run("drafts", "send", "--id", "NEW1", "--at", at);
  assert.equal(sends(), 1);
  assert.equal(last().data.message, "Draft scheduled");
  assert.deepEqual(last().data.taskRecord, { recorded: true, id: "row1" });
  assert.ok(recArgs().includes("123"));
});

test("drafts send: a failed send (4xx) records nothing", async () => {
  await run("drafts", "create", "--to", "bob@example.test", "--subject", "s", "--text", "x", "--task", "123");
  sendError = new GraphError(400, "Graph API 400: bad");
  await assert.rejects(run("drafts", "send", "--id", "NEW1"), /exit 1/);
  assert.deepEqual(recArgs(), []);
});
