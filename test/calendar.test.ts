import { test, beforeEach, after } from "node:test";
import assert from "node:assert/strict";
import { Command } from "commander";
import { mkdtempSync, existsSync, readFileSync } from "node:fs";
import { createHash } from "node:crypto";
import { tmpdir } from "node:os";
import { join } from "node:path";

process.env.OUTLOOK_CLIENT_ID ||= "test";
process.env.OUTLOOK_CLIENT_SECRET ||= "test";
process.env.OUTLOOK_TENANT_ID ||= "test";
// Never write the real send log from tests.
process.env.OUTLOOK_CLI_SEND_LOG = join(mkdtempSync(join(tmpdir(), "olsl-")), "sends.jsonl");

const { setTransportForTests } = await import("../src/graph.js");
const { registerCalendar } = await import("../src/commands/calendar.js");

type Call = { path: string; method: string; body: any; headers: any };
let calls: Call[] = [];
let lines: string[] = [];
const realLog = console.log;

beforeEach(() => {
  calls = [];
  lines = [];
  delete process.env.OUTLOOK_USER;
  setTransportForTests(async (path, options) => {
    calls.push({
      path,
      method: String(options.method || "GET"),
      body: options.body ? JSON.parse(String(options.body)) : undefined,
      headers: options.headers,
    });
    if (path === "/me/calendar/getSchedule") {
      return { value: [{ scheduleId: "room@venue.example.test", availabilityView: "0020", scheduleItems: [] }] };
    }
    return { id: "EVT1" };
  });
  console.log = (s: string) => { lines.push(String(s)); };
});

after(() => {
  console.log = realLog;
  setTransportForTests(null);
});

async function run(...args: string[]) {
  const program = new Command();
  program.exitOverride();
  registerCalendar(program);
  await program.parseAsync(["node", "outlook-cli", "calendar", ...args]);
}

test("schedule posts getSchedule with the addresses, window, timezone and interval", async () => {
  await run("schedule", "--addresses", "room@venue.example.test, other@venue.example.test", "--start", "2026-11-05T09:00:00",
    "--end", "2026-11-05T11:00:00", "--tz", "America/Chicago");
  assert.equal(calls.length, 1);
  assert.equal(calls[0].method, "POST");
  assert.equal(calls[0].path, "/me/calendar/getSchedule");
  assert.deepEqual(calls[0].body, {
    schedules: ["room@venue.example.test", "other@venue.example.test"],
    startTime: { dateTime: "2026-11-05T09:00:00", timeZone: "America/Chicago" },
    endTime: { dateTime: "2026-11-05T11:00:00", timeZone: "America/Chicago" },
    availabilityViewInterval: 30,
  });
  const result = JSON.parse(lines[0]);
  assert.equal(result.ok, true);
  assert.equal(result.data.schedules[0].availabilityView, "0020");
});

test("create --resources adds the room as a resource attendee; no body when none is given", async () => {
  await run("create", "--subject", "Owner - Team meeting", "--start", "2026-11-05T09:00:00",
    "--end", "2026-11-05T10:00:00", "--tz", "America/Chicago", "--location", "Room A",
    "--resources", "room@venue.example.test");
  assert.equal(calls[0].path, "/me/events");
  assert.deepEqual(calls[0].body.attendees, [{ emailAddress: { address: "room@venue.example.test" }, type: "resource" }]);
  assert.equal(calls[0].body.body, undefined);
  assert.equal(calls[0].body.isOnlineMeeting, undefined);
});

test("forward posts /events/{id}/forward with each address once and the agent footer on the comment", async () => {
  await run("forward", "--id", "EVT9", "--to", "guest@corp.example.test, a@x.example.test", "--to", "A@X.example.test",
    "--comment", "A teammate will join to listen.");
  assert.deepEqual(calls.map((c) => `${c.method} ${c.path}`), ["POST /me/events/EVT9/forward"]);
  assert.deepEqual(calls[0].body, {
    toRecipients: [{ emailAddress: { address: "guest@corp.example.test" } }, { emailAddress: { address: "a@x.example.test" } }],
    comment: "A teammate will join to listen.\n\nSent from my agent \u{1F916}",
  });
  const result = JSON.parse(lines[0]);
  assert.equal(result.ok, true);
  assert.deepEqual(result.data.to, ["guest@corp.example.test", "a@x.example.test"]);
});

test("forward without --comment still sends the agent footer", async () => {
  await run("forward", "--id", "EVT9", "--to", "guest@corp.example.test");
  assert.equal(calls[0].body.comment, "Sent from my agent \u{1F916}");
});

test("cancel notifies attendees through POST /events/{id}/cancel (never a silent delete)", async () => {
  await run("cancel", "--id", "EVT1");
  assert.deepEqual(calls.map((c) => `${c.method} ${c.path}`), ["POST /me/events/EVT1/cancel"]);
  assert.deepEqual(calls[0].body, { comment: "" });
});

// ---- update: attendee changes merge, removal needs --yes ----

const guest = (address: string, type = "required", response = "accepted") =>
  ({ emailAddress: { address, name: address }, type, status: { response, time: "2026-11-09T10:00:00Z" } });

function serveEvent(event: any | Error) {
  setTransportForTests(async (path, options) => {
    const method = String(options.method || "GET");
    calls.push({ path, method, body: options.body ? JSON.parse(String(options.body)) : undefined, headers: options.headers });
    if (method === "GET" && path.startsWith("/me/events/EVT1")) {
      if (event instanceof Error) throw event;
      return event;
    }
    return { id: "EVT1" };
  });
}

const threeGuests = () => ({
  organizer: { emailAddress: { address: "owner@corp.example.test" } },
  attendees: [guest("a@x.example.test"), guest("b@x.example.test", "required", "tentativelyAccepted"), guest("c@x.example.test", "required", "none")],
});
const patches = () => calls.filter((c) => c.method === "PATCH");
const addrs = (list: any[]) => list.map((a) => a.emailAddress.address);

class ExitSignal extends Error {}
async function runExpectingExit(...args: string[]) {
  const realExit = process.exit;
  (process as any).exit = (code?: number) => { throw new ExitSignal(String(code)); };
  try {
    await assert.rejects(run(...args), ExitSignal);
  } finally {
    process.exit = realExit;
  }
}
async function runExpectingNonZero(...args: string[]) {
  const before = process.exitCode;
  await run(...args);
  const code = process.exitCode;
  process.exitCode = before;
  return code;
}

test("update --optional-attendees keeps all 3 required guests and adds the new one (PATCH holds 4)", async () => {
  serveEvent(threeGuests());
  await run("update", "--id", "EVT1", "--optional-attendees", "new@x.example.test");
  assert.equal(patches().length, 1);
  const body = patches()[0].body;
  assert.deepEqual(addrs(body.attendees), ["a@x.example.test", "b@x.example.test", "c@x.example.test", "new@x.example.test"]);
  assert.deepEqual(body.attendees.map((a: any) => a.type), ["required", "required", "required", "optional"]);
  const result = JSON.parse(lines[0]);
  assert.deepEqual(result.data.attendee_changes, { added: ["new@x.example.test"], type_changed: [], removed: [], kept_count: 3 });
});

test("update prints a required -> optional type change and keeps the entry's response status", async () => {
  serveEvent(threeGuests());
  await run("update", "--id", "EVT1", "--optional-attendees", " B@X.example.test ,b@x.example.test");
  const body = patches()[0].body;
  assert.equal(body.attendees.length, 3);
  const b = body.attendees[1];
  assert.equal(b.type, "optional");
  assert.equal(b.status.response, "tentativelyAccepted");
  const summary = JSON.parse(lines[0]).data.attendee_changes;
  assert.deepEqual(summary.type_changed, [{ address: "b@x.example.test", from: "required", to: "optional" }]);
  assert.deepEqual(summary.added, []);
  assert.equal(summary.kept_count, 3);
});

test("a merge keeps rooms and response statuses exactly as they were", async () => {
  const room = guest("room@x.example.test", "resource", "accepted");
  serveEvent({ ...threeGuests(), attendees: [...threeGuests().attendees, room] });
  await run("update", "--id", "EVT1", "--attendees", "d@x.example.test");
  const body = patches()[0].body;
  assert.deepEqual(body.attendees.slice(0, 4), [...threeGuests().attendees, room]);
  assert.deepEqual(addrs(body.attendees), ["a@x.example.test", "b@x.example.test", "c@x.example.test", "room@x.example.test", "d@x.example.test"]);
});

test("the organizer is never added as an attendee", async () => {
  serveEvent(threeGuests());
  await run("update", "--id", "EVT1", "--attendees", "Owner@corp.example.test,d@x.example.test");
  assert.deepEqual(addrs(patches()[0].body.attendees), ["a@x.example.test", "b@x.example.test", "c@x.example.test", "d@x.example.test"]);
});

test("--replace-attendees without --yes: no PATCH, removal list printed, non-zero exit", async () => {
  serveEvent(threeGuests());
  const code = await runExpectingNonZero("update", "--id", "EVT1", "--replace-attendees", "--attendees", "a@x.example.test,n@x.example.test");
  assert.equal(code, 1);
  assert.equal(patches().length, 0);
  const result = JSON.parse(lines[0]);
  assert.equal(result.ok, false);
  assert.equal(result.code, "CONFIRMATION_REQUIRED");
  assert.deepEqual(result.data.removed, ["b@x.example.test", "c@x.example.test"]);
  assert.deepEqual(result.data.final_attendees, [{ address: "a@x.example.test", type: "required" }, { address: "n@x.example.test", type: "required" }]);
});

test("--replace-attendees --yes: PATCH has exactly the new list and the removed list is printed", async () => {
  serveEvent(threeGuests());
  await run("update", "--id", "EVT1", "--replace-attendees", "--yes", "--attendees", "a@x.example.test,n@x.example.test");
  assert.equal(patches().length, 1);
  assert.deepEqual(addrs(patches()[0].body.attendees), ["a@x.example.test", "n@x.example.test"]);
  const summary = JSON.parse(lines[0]).data.attendee_changes;
  assert.deepEqual(summary.removed, ["b@x.example.test", "c@x.example.test"]);
  assert.deepEqual(summary.added, ["n@x.example.test"]);
  assert.equal(summary.kept_count, 1);
});

test("--replace-attendees leaves rooms alone", async () => {
  const room = guest("room@x.example.test", "resource");
  serveEvent({ ...threeGuests(), attendees: [guest("a@x.example.test"), room] });
  await run("update", "--id", "EVT1", "--replace-attendees", "--yes", "--attendees", "n@x.example.test");
  assert.deepEqual(addrs(patches()[0].body.attendees), ["room@x.example.test", "n@x.example.test"]);
  assert.deepEqual(JSON.parse(lines[0]).data.attendee_changes.removed, ["a@x.example.test"]);
});

test("--remove-attendees without --yes: no PATCH, non-zero exit; with --yes removes just that guest", async () => {
  serveEvent(threeGuests());
  assert.equal(await runExpectingNonZero("update", "--id", "EVT1", "--remove-attendees", "B@x.example.test"), 1);
  assert.equal(patches().length, 0);
  assert.deepEqual(JSON.parse(lines[0]).data.removed, ["b@x.example.test"]);

  lines = [];
  await run("update", "--id", "EVT1", "--remove-attendees", "B@x.example.test", "--yes");
  assert.deepEqual(addrs(patches()[0].body.attendees), ["a@x.example.test", "c@x.example.test"]);
  assert.deepEqual(JSON.parse(lines[0]).data.attendee_changes.removed, ["b@x.example.test"]);
});

test("--remove-attendees of an unknown address: error, no PATCH", async () => {
  serveEvent(threeGuests());
  await runExpectingExit("update", "--id", "EVT1", "--remove-attendees", "nobody@x.example.test", "--yes");
  assert.equal(patches().length, 0);
  assert.equal(JSON.parse(lines[0]).code, "NOT_AN_ATTENDEE");
});

test("GET failure: error and no PATCH (fail closed)", async () => {
  serveEvent(new Error("Graph API 503"));
  await runExpectingExit("update", "--id", "EVT1", "--optional-attendees", "new@x.example.test");
  assert.equal(patches().length, 0);
  assert.equal(JSON.parse(lines[0]).code, "GET_FAILED");
});

test("event without an attendees field: refuse, no PATCH", async () => {
  serveEvent({ organizer: { emailAddress: { address: "owner@corp.example.test" } } });
  await runExpectingExit("update", "--id", "EVT1", "--optional-attendees", "new@x.example.test");
  assert.equal(patches().length, 0);
  assert.equal(JSON.parse(lines[0]).code, "NO_ATTENDEES_FIELD");
});

test("update without attendee flags does not read the event and patches only the given fields", async () => {
  await run("update", "--id", "EVT1", "--subject", "New title");
  assert.deepEqual(calls.map((c) => `${c.method} ${c.path}`), ["PATCH /me/events/EVT1"]);
  assert.deepEqual(calls[0].body, { subject: "New title" });
});

// ---- calendar respond ----
const inviteEvent = () => ({
  subject: "Planning call",
  isOrganizer: false,
  organizer: { emailAddress: { name: "Org", address: "Org@Other.example.test" } },
});
const posts = () => calls.filter((c) => c.method === "POST");
const readLog = (p: string) => (existsSync(p) ? readFileSync(p, "utf8").trim().split("\n").filter(Boolean).map((l) => JSON.parse(l)) : []);
function freshLog(): string {
  const p = join(mkdtempSync(join(tmpdir(), "olsl-respond-")), "sends.jsonl");
  process.env.OUTLOOK_CLI_SEND_LOG = p;
  return p;
}

for (const [flag, endpoint] of [["accept", "accept"], ["decline", "decline"], ["tentative", "tentativelyAccept"]] as const) {
  test(`respond --response ${flag} POSTs /${endpoint} with comment and sendResponse true`, async () => {
    freshLog();
    serveEvent(inviteEvent());
    await run("respond", "--id", "EVT1", "--response", flag, "--comment", "See you there");
    assert.equal(posts().length, 1);
    assert.equal(posts()[0].path, `/me/events/EVT1/${endpoint}`);
    assert.equal(posts()[0].body.sendResponse, true);
    assert.ok(posts()[0].body.comment.startsWith("See you there"));
    assert.ok(posts()[0].body.comment.endsWith("Sent from my agent \u{1F916}"));
    const result = JSON.parse(lines[0]);
    assert.equal(result.ok, true);
    assert.equal(result.data.response, flag);
    assert.equal(result.data.organizer, "Org@Other.example.test");
  });
}

test("respond --no-notify sends sendResponse false and keeps the comment as typed", async () => {
  freshLog();
  serveEvent(inviteEvent());
  await run("respond", "--id", "EVT1", "--response", "accept", "--no-notify", "--comment", "quiet");
  assert.equal(posts().length, 1);
  assert.deepEqual(posts()[0].body, { comment: "quiet", sendResponse: false });
  assert.equal(JSON.parse(lines[0]).data.notify, false);
});

test("respond without a comment still posts a comment string (agent footer when notifying)", async () => {
  freshLog();
  serveEvent(inviteEvent());
  await run("respond", "--id", "EVT1", "--response", "accept");
  assert.deepEqual(posts()[0].body, { comment: "Sent from my agent \u{1F916}", sendResponse: true });
});

test("respond writes one attempt line and one result line, with no comment text", async () => {
  const log = freshLog();
  serveEvent(inviteEvent());
  await run("respond", "--id", "EVT1", "--response", "tentative", "--comment", "SECRET-COMMENT-TEXT");
  const recs = readLog(log);
  assert.equal(recs.length, 2);
  const [attempt, result] = recs;
  assert.equal(attempt.phase, "attempt");
  assert.equal(attempt.kind, "calendar_respond");
  assert.equal(attempt.event_id, "EVT1");
  assert.equal(attempt.response, "tentative");
  assert.equal(attempt.notify, true);
  assert.deepEqual(attempt.to, ["org@other.example.test"]);
  assert.equal(attempt.subject_sha8, createHash("sha256").update("Planning call").digest("hex").slice(0, 8));
  assert.equal(result.phase, "result");
  assert.equal(result.ok, true);
  assert.equal(result.send_id, attempt.send_id);
  const raw = readFileSync(log, "utf8");
  assert.ok(!raw.includes("SECRET-COMMENT-TEXT"));
  assert.ok(!raw.includes("Planning call"));
});

test("respond --no-notify is still logged, with notify false", async () => {
  const log = freshLog();
  serveEvent(inviteEvent());
  await run("respond", "--id", "EVT1", "--response", "decline", "--no-notify");
  const recs = readLog(log);
  assert.equal(recs.length, 2);
  assert.equal(recs[0].notify, false);
});

for (const [label, args, code] of [
  ["missing --id", ["--response", "accept"], "MISSING_ID"],
  ["missing --response", ["--id", "EVT1"], "MISSING_RESPONSE"],
  ["bad --response", ["--id", "EVT1", "--response", "maybe"], "INVALID_RESPONSE"],
  ["comment over the cap", ["--id", "EVT1", "--response", "accept", "--comment", "x".repeat(2001)], "COMMENT_TOO_LONG"],
] as const) {
  test(`respond refuses ${label} with no Graph call and no log line`, async () => {
    const log = freshLog();
    serveEvent(inviteEvent());
    await runExpectingExit("respond", ...args);
    assert.equal(calls.length, 0);
    assert.equal(readLog(log).length, 0);
    const result = JSON.parse(lines[0]);
    assert.equal(result.ok, false);
    assert.equal(result.code, code);
  });
}

test("respond accepts a comment of exactly the cap", async () => {
  freshLog();
  serveEvent(inviteEvent());
  await run("respond", "--id", "EVT1", "--response", "accept", "--comment", "x".repeat(2000));
  assert.equal(posts().length, 1);
});

test("respond refuses an event you organize: plain message, no POST, no log line", async () => {
  const log = freshLog();
  serveEvent({ ...inviteEvent(), isOrganizer: true });
  await runExpectingExit("respond", "--id", "EVT1", "--response", "accept");
  assert.equal(posts().length, 0);
  assert.equal(readLog(log).length, 0);
  const result = JSON.parse(lines[0]);
  assert.equal(result.code, "IS_ORGANIZER");
  assert.match(result.error, /You organize this event/);
});

test("respond: event read failure means no POST (fail closed)", async () => {
  const log = freshLog();
  serveEvent(new Error("Graph API 404"));
  await runExpectingExit("respond", "--id", "EVT1", "--response", "accept");
  assert.equal(posts().length, 0);
  assert.equal(readLog(log).length, 0);
  assert.equal(JSON.parse(lines[0]).code, "GET_FAILED");
});

test("respond: a failed POST logs a result line with ok false", async () => {
  const log = freshLog();
  setTransportForTests(async (path, options) => {
    const method = String(options.method || "GET");
    calls.push({ path, method, body: undefined, headers: options.headers });
    if (method === "GET") return inviteEvent();
    throw Object.assign(new Error("Graph API 403"), { status: 403 });
  });
  await runExpectingExit("respond", "--id", "EVT1", "--response", "accept");
  const recs = readLog(log);
  assert.equal(recs.length, 2);
  assert.equal(recs[1].ok, false);
  assert.equal(recs[1].status, 403);
  assert.equal(JSON.parse(lines[0]).code, "RESPOND_FAILED");
});

test("create still sends the attendee list as given (unchanged)", async () => {
  await run("create", "--subject", "S", "--start", "2026-11-05T09:00:00", "--end", "2026-11-05T10:00:00",
    "--attendees", "a@x.example.test", "--optional-attendees", "o@x.example.test");
  assert.deepEqual(calls.map((c) => `${c.method} ${c.path}`), ["POST /me/events"]);
  assert.deepEqual(calls[0].body.attendees, [
    { emailAddress: { address: "a@x.example.test" }, type: "required" },
    { emailAddress: { address: "o@x.example.test" }, type: "optional" },
  ]);
});

// ---- recurrence end, occurrences, end a series early (Graph mocked; nothing is sent) ----
const WEEKDAYS = "monday,tuesday,wednesday,thursday,friday";
const createWeekdays = (...extra: string[]) => run("create", "--subject", "Standup", "--start", "2026-12-21T12:00:00",
  "--end", "2026-12-21T12:30:00", "--tz", "America/Chicago", "--recurrence", "weekly", "--recurrence-days", WEEKDAYS, ...extra);

test("create --recurrence without an end keeps noEnd (old behaviour)", async () => {
  await createWeekdays();
  assert.deepEqual(calls[0].body.recurrence, {
    pattern: { type: "weekly", interval: 1, daysOfWeek: WEEKDAYS.split(",") },
    range: { type: "noEnd", startDate: "2026-12-21" },
  });
});

test("create --recurrence-until maps to range endDate with the start date and time zone", async () => {
  await createWeekdays("--recurrence-until", "2026-12-31");
  assert.deepEqual(calls[0].body.recurrence.range,
    { type: "endDate", startDate: "2026-12-21", endDate: "2026-12-31", recurrenceTimeZone: "America/Chicago" });
});

test("create --recurrence-count maps to range numbered", async () => {
  await createWeekdays("--recurrence-count", "8");
  assert.deepEqual(calls[0].body.recurrence.range,
    { type: "numbered", startDate: "2026-12-21", numberOfOccurrences: 8, recurrenceTimeZone: "America/Chicago" });
});

test("create: until and count together are refused, nothing is posted", async () => {
  await runExpectingExit("create", "--subject", "S", "--start", "2026-12-21T12:00:00", "--end", "2026-12-21T12:30:00",
    "--recurrence", "daily", "--recurrence-until", "2026-12-31", "--recurrence-count", "3");
  assert.equal(calls.length, 0);
  assert.equal(JSON.parse(lines[0]).code, "CONFLICTING_FLAGS");
});

test("create: --recurrence-until or --recurrence-count without --recurrence is refused", async () => {
  for (const flag of [["--recurrence-until", "2026-12-31"], ["--recurrence-count", "3"]]) {
    lines = [];
    await runExpectingExit("create", "--subject", "S", "--start", "2026-12-21T12:00:00", "--end", "2026-12-21T12:30:00", ...flag);
    assert.equal(JSON.parse(lines[0]).code, "RECURRENCE_REQUIRED");
  }
  assert.equal(calls.length, 0);
});

test("create: bad until date, until before the start, bad count are refused", async () => {
  const cases: [string[], string][] = [
    [["--recurrence-until", "2026-02-30"], "INVALID_RECURRENCE_UNTIL"],
    [["--recurrence-until", "12/31/2026"], "INVALID_RECURRENCE_UNTIL"],
    [["--recurrence-until", "2026-12-20"], "UNTIL_BEFORE_START"],
    [["--recurrence-count", "0"], "INVALID_RECURRENCE_COUNT"],
    [["--recurrence-count", "2.5"], "INVALID_RECURRENCE_COUNT"],
  ];
  for (const [flag, code] of cases) {
    lines = [];
    await runExpectingExit("create", "--subject", "S", "--start", "2026-12-21T12:00:00", "--end", "2026-12-21T12:30:00",
      "--recurrence", "daily", ...flag);
    assert.equal(JSON.parse(lines[0]).code, code, flag.join(" "));
  }
  assert.equal(calls.length, 0);
});

test("occurrences lists the series instances with ids: GET only, window and time zone set", async () => {
  setTransportForTests(async (path, options) => {
    calls.push({ path, method: String(options.method || "GET"), body: undefined, headers: options.headers });
    return { value: [
      { id: "OCC1", subject: "Standup", type: "occurrence", start: { dateTime: "2026-12-24T12:00:00.0000000", timeZone: "America/Chicago" } },
      { id: "OCC2", subject: "Standup", type: "occurrence", start: { dateTime: "2026-12-25T12:00:00.0000000", timeZone: "America/Chicago" } },
    ] };
  });
  await run("occurrences", "SER1", "--from", "2026-12-21", "--to", "2026-12-31", "--tz", "America/Chicago");
  assert.equal(calls.length, 1);
  assert.equal(calls[0].method, "GET");
  const url = new URL(calls[0].path, "https://graph.test");
  assert.equal(url.pathname, "/me/events/SER1/instances");
  assert.equal(url.searchParams.get("startDateTime"), "2026-12-21T00:00:00");
  assert.equal(url.searchParams.get("endDateTime"), "2026-12-31T23:59:59");
  assert.equal(calls[0].headers.Prefer, 'outlook.timezone="America/Chicago"');
  const result = JSON.parse(lines[0]);
  assert.equal(result.ok, true);
  assert.equal(result.data.count, 2);
  assert.equal(result.data.occurrences[1].id, "OCC2");
});

test("delete with an occurrence id sends one DELETE for that occurrence only", async () => {
  await run("delete", "--id", "OCC2");
  assert.deepEqual(calls.map((c) => `${c.method} ${c.path}`), ["DELETE /me/events/OCC2"]);
});

const seriesEvent = (range: any) => ({
  recurrence: { pattern: { type: "weekly", interval: 1, daysOfWeek: ["monday", "friday"] }, range },
});

test("update --recurrence-until reads the series and patches only recurrence: same pattern, new end", async () => {
  serveEvent(seriesEvent({ type: "noEnd", startDate: "2026-12-21", recurrenceTimeZone: "Central Standard Time" }));
  await run("update", "--id", "EVT1", "--recurrence-until", "2026-12-28");
  assert.deepEqual(calls.map((c) => `${c.method} ${c.path.split("?")[0]}`), ["GET /me/events/EVT1", "PATCH /me/events/EVT1"]);
  assert.deepEqual(calls[1].body, { recurrence: {
    pattern: { type: "weekly", interval: 1, daysOfWeek: ["monday", "friday"] },
    range: { type: "endDate", startDate: "2026-12-21", endDate: "2026-12-28", recurrenceTimeZone: "Central Standard Time" },
  } });
});

test("update --recurrence-until on a numbered series drops numberOfOccurrences", async () => {
  serveEvent(seriesEvent({ type: "numbered", startDate: "2026-12-21", numberOfOccurrences: 20 }));
  await run("update", "--id", "EVT1", "--recurrence-until", "2026-12-28");
  assert.deepEqual(patches()[0].body.recurrence.range, { type: "endDate", startDate: "2026-12-21", endDate: "2026-12-28" });
});

test("update --recurrence-until on a non-series, a date before the start, or a bad date: no PATCH", async () => {
  serveEvent({ id: "EVT1" });
  await runExpectingExit("update", "--id", "EVT1", "--recurrence-until", "2026-12-28");
  assert.equal(JSON.parse(lines[0]).code, "NOT_A_SERIES");

  lines = [];
  serveEvent(seriesEvent({ type: "noEnd", startDate: "2026-12-21" }));
  await runExpectingExit("update", "--id", "EVT1", "--recurrence-until", "2026-12-20");
  assert.equal(JSON.parse(lines[0]).code, "UNTIL_BEFORE_START");

  lines = [];
  await runExpectingExit("update", "--id", "EVT1", "--recurrence-until", "soon");
  assert.equal(JSON.parse(lines[0]).code, "INVALID_RECURRENCE_UNTIL");
  assert.equal(patches().length, 0);
});

test("update --recurrence-until: read failure means no PATCH (fail closed)", async () => {
  serveEvent(new Error("Graph API 503"));
  await runExpectingExit("update", "--id", "EVT1", "--recurrence-until", "2026-12-28");
  assert.equal(patches().length, 0);
  assert.equal(JSON.parse(lines[0]).code, "GET_FAILED");
});
