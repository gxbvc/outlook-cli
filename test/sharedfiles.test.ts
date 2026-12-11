import { test } from "node:test";
import assert from "node:assert/strict";
import { shareId, safeLocalName } from "../src/sharedfiles.ts";

test("shareId is u! plus base64url without padding", () => {
  const id = shareId("https://example.test/:f:/g/a?e=x~y");
  assert.match(id, /^u![A-Za-z0-9_-]+$/);
  assert.equal(Buffer.from(id.slice(2).replace(/-/g, "+").replace(/_/g, "/"), "base64").toString(), "https://example.test/:f:/g/a?e=x~y");
});

test("safeLocalName keeps one safe segment", () => {
  assert.equal(safeLocalName("a/b"), "a_b");
  assert.equal(safeLocalName(".."), "_");
  assert.equal(safeLocalName(".hidden"), "_.hidden");
  assert.equal(safeLocalName("Index 2020.xlsx"), "Index 2020.xlsx");
});
