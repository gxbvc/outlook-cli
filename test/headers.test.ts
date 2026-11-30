import { test, beforeEach, after } from "node:test";
import assert from "node:assert/strict";
import { Command } from "commander";

process.env.OUTLOOK_CLIENT_ID ||= "test";
process.env.OUTLOOK_CLIENT_SECRET ||= "test";
process.env.OUTLOOK_TENANT_ID ||= "test";

const { setTransportForTests } = await import("../src/graph.js");
const { registerEmails } = await import("../src/commands/emails.js");
const { pickHeaders, headersPath, HEADER_NAMES } = await import("../src/headers.js");

type Call = { path: string; method: string };
let calls: Call[] = [];
let lines: string[] = [];
const realLog = console.log;
const realExit = process.exit;

// What Graph would send back if the request were careless: subject, preview, body, file names.
function graphMessage(extra: any[] = []) {
  return {
    id: "MSG1",
    internetMessageId: "<abc@mail.example.test>",
    conversationId: "CONV1",
    from: { emailAddress: { name: "Pat Sender", address: "pat@example.test" } },
    subject: "Secret-Subject-4471",
    bodyPreview: "Secret-Preview-3318",
    body: { content: "Secret-Body-9921" },
    attachments: [{ name: "Secret-File-Name.pdf" }],
    internetMessageHeaders: [
      { name: "Received", value: "from mx" },
      { name: "Subject", value: "Secret-Subject-4471" },
      { name: "message-id", value: "<abc@mail.example.test>" },
      { name: "In-Reply-To", value: "<ours@mail.example.test>" },
      { name: "References", value: "<a@x.test> <ours@mail.example.test>" },
      { name: "From", value: "Pat Sender <pat@example.test>" },
      { name: "To", value: "agent@example.test" },
      { name: "Date", value: "Mon, 30 Nov 2026 16:14:00 -0600" },
      { name: "X-GXB-Task", value: "11498" },
      { name: "Thread-Topic", value: "Secret-Subject-4471" },
      ...extra,
    ],
  };
}

beforeEach(() => {
  calls = [];
  lines = [];
  process.env.OUTLOOK_USER = "agent@example.test";
  setTransportForTests(async (path, options) => {
    calls.push({ path, method: String(options.method || "GET") });
    return graphMessage([
      { name: "Authentication-Results", value: "spf=pass; dkim=pass" },
    ]);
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
  await program.parseAsync(["node", "outlook-cli", "emails", ...args]);
}

test("headers: one GET that selects only ids, from and internetMessageHeaders", async () => {
  await run("headers", "--id", "MSG1");
  assert.equal(calls.length, 1);
  assert.equal(calls[0].method, "GET");
  const select = decodeURIComponent(calls[0].path.split("$select=")[1]);
  assert.equal(select, "id,internetMessageId,conversationId,from,internetMessageHeaders");
  for (const bad of ["subject", "body", "bodyPreview", "attachments", "uniqueBody", "$expand"]) {
    assert.ok(!calls[0].path.includes(bad), `request must not ask for ${bad}`);
  }
});

test("headers: prints the listed headers, case-insensitive, null when absent", async () => {
  await run("headers", "--id", "MSG1");
  const r = JSON.parse(lines[0]);
  assert.equal(r.ok, true);
  assert.deepEqual(Object.keys(r.data.headers), [...HEADER_NAMES]);
  assert.equal(r.data.headers["Message-ID"], "<abc@mail.example.test>");
  assert.equal(r.data.headers["In-Reply-To"], "<ours@mail.example.test>");
  assert.equal(r.data.headers["X-GXB-Task"], "11498");
  assert.equal(r.data.headers["Authentication-Results"], "spf=pass; dkim=pass");
  assert.equal(r.data.headers["Cc"], null);
  assert.equal(r.data.internetMessageId, "<abc@mail.example.test>");
  assert.equal(r.data.conversationId, "CONV1");
  assert.equal(r.data.from, "pat@example.test");
  assert.equal(r.data.id, "MSG1");
});

test("headers: never prints a subject, preview, body or file name, even if Graph returns them", async () => {
  await run("headers", "--id", "MSG1");
  for (const s of ["Secret-Subject-4471", "Secret-Preview-3318", "Secret-Body-9921", "Secret-File-Name", "Thread-Topic", "Received"]) {
    assert.ok(!lines.join("\n").includes(s), `output must not contain ${s}`);
  }
  assert.deepEqual(Object.keys(JSON.parse(lines[0]).data).sort(), ["conversationId", "from", "headers", "id", "internetMessageId"]);
});

test("headers: a repeated header is an array", () => {
  const r = pickHeaders(graphMessage([
    { name: "Authentication-Results", value: "one" },
    { name: "Authentication-Results", value: "two" },
  ]));
  assert.deepEqual(r.headers["Authentication-Results"], ["one", "two"]);
});

test("headers: a draft or odd message with no header list gives nulls, no crash", () => {
  const r = pickHeaders({ id: "D1" });
  assert.equal(r.internetMessageId, null);
  assert.equal(r.from, null);
  assert.ok(Object.values(r.headers).every((v) => v === null));
});

test("headers: --user maps the call; the id is URL-encoded", async () => {
  await run("headers", "--id", "AAMk=/x");
  assert.match(calls[0].path, /^\/users\/agent%40example\.test\/messages\/AAMk%3D%2Fx\?/);
  assert.match(headersPath("A B"), /\/messages\/A%20B\?/);
});

test("headers: a Graph failure is a JSON error, nothing printed from the message", async () => {
  setTransportForTests(async () => { throw new Error("Graph API 404: gone"); });
  await assert.rejects(run("headers", "--id", "MSG1"), /exit 1/);
  const r = JSON.parse(lines[0]);
  assert.equal(r.ok, false);
  assert.equal(r.code, "HEADERS_FAILED");
});
