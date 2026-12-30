import assert from "node:assert/strict";
import { test } from "node:test";
import { connectionChoice } from "../src/microsoft-auth.ts";
import { MemoryAuthStore } from "../src/auth-store.ts";

function submission(mode: string, location: string, folder = "") {
  const f = new FormData();
  for (const [k, v] of Object.entries({ mode, location, folder })) f.append(k, v);
  return f;
}
test("folder access cannot be enlarged by changing the posted choice", () => {
  for (const folder of ["", "  ", ".", "/", "Demo/../", "//", "Demo/./nested", "A|B", "A".repeat(256)]) {
    assert.equal(connectionChoice(submission("read", "folder", folder), "read"), null);
  }
  assert.equal(connectionChoice(submission("read", "drive"), "read"), null);
  assert.equal(connectionChoice(submission("write", "folder", "Documents"), "read"), null);
  assert.equal(connectionChoice(submission("write", "drive"), "read", true), null);
  assert.equal(connectionChoice(submission("write", "drive"), "write", false), null);
  assert.deepEqual(connectionChoice(submission("read", "folder", "Notes/Personal"), "write", true), {
    mode: "read",
    root: "Notes/Personal",
  });
  assert.deepEqual(connectionChoice(submission("write", "drive"), "write", true), {
    mode: "write",
    root: "/",
  });
});
test("inactive Microsoft grants expire and refreshed grants have an independent deadline", (t) => {
  const store = new MemoryAuthStore();
  const start = Date.now();
  const day = 86400000;
  let now = start;
  t.mock.method(Date, "now", () => now);
  store.putToken("inactive", "old");
  store.putToken("active", "old");
  now += day;
  store.putToken("active", "renewed");
  now += 30 * day;
  assert.equal(store.getToken("inactive").expired, true);
  assert.equal(store.getToken("inactive").value, undefined);
  assert.equal(store.getToken("active").value, "renewed");
});
