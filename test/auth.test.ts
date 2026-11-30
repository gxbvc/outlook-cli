import { test } from "node:test";
import assert from "node:assert/strict";
import { chmodSync, mkdtempSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

process.env.OUTLOOK_CLIENT_ID ||= "test";
process.env.OUTLOOK_CLIENT_SECRET ||= "test";
process.env.OUTLOOK_TENANT_ID ||= "test";

const { writeTokenFile } = await import("../src/auth.js");

const tokens = { access_token: "a", refresh_token: "r", expires_in: 3600, expires_at: 1, token_type: "Bearer", scope: "s" };

test("a new token file is created owner-only (0600), also in a new folder", () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-auth-"));
  const file = join(dir, "new", "tokens.json");
  writeTokenFile(file, tokens);
  assert.equal(statSync(file).mode & 0o777, 0o600);
  assert.equal(JSON.parse(readFileSync(file, "utf-8")).refresh_token, "r");
});

test("an existing, looser token file is tightened to 0600 on the next write", () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-auth-"));
  const file = join(dir, "tokens.json");
  writeFileSync(file, "{}");
  chmodSync(file, 0o644);
  writeTokenFile(file, { ...tokens, access_token: "b" });
  assert.equal(statSync(file).mode & 0o777, 0o600);
  assert.equal(JSON.parse(readFileSync(file, "utf-8")).access_token, "b");
});
