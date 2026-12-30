import assert from "node:assert/strict";
import { test, type TestContext } from "node:test";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { MemoryAuthStore } from "../src/auth-store.ts";
import { service } from "../src/drive.ts";
import { storeTokenRecord, TOKEN_ENDPOINT } from "../src/graph.ts";
import { openJson } from "../src/security.ts";
import { registerTools } from "../src/tools.ts";

const reads = [
  "onedrive_status",
  "search_onedrive",
  "list_onedrive_folder",
  "read_onedrive_file",
  "list_activity",
  "get_drive_info",
  "get_item_metadata",
  "list_versions",
  "list_sharing_links",
  "download_file",
];
const writes = [
  "create_folder",
  "upload_file",
  "copy_item",
  "move_item",
  "delete_item",
  "restore_version",
  "create_sharing_link",
  "revoke_sharing_link",
  "invite_recipients",
  "create_excel_workbook",
  "create_word_document",
  "edit_excel_workbook",
  "edit_word_document",
];
const driveId = "drive";
const root = {
  id: "root-id",
  name: "Demo",
  folder: {},
  parentReference: { id: "top", driveId, path: "/drive/root:" },
};
const parent = { id: root.id, driveId, path: "/drive/root:/Demo" };
const child = { id: "child", name: "Child folder", folder: {}, parentReference: parent };
const file = {
  id: "note",
  name: "note.txt",
  file: { mimeType: "text/plain" },
  eTag: '"rev1"',
  parentReference: parent,
  "@microsoft.graph.downloadUrl": "PRIVATE-DOWNLOAD",
};
const outside = {
  ...file,
  id: "outside",
  parentReference: { id: "top", driveId, path: "/drive/root:/Demo2" },
};
const nested = {
  ...file,
  id: "nested",
  parentReference: { id: child.id, driveId, path: "/drives/drive/root:/Demo/Child%20folder" },
};
const skipped = [
  outside,
  { ...file, remoteItem: {} },
  { ...file, package: {} },
  { ...file, deleted: {} },
  { ...file, parentReference: { ...parent, driveId: "other" } },
];
const reply = (value: unknown, status = 200) => Response.json(value, { status });

type Route = (request: Request, path: string) => Response | Promise<Response>;
async function fixture(t: TestContext, mode: "read" | "write", route?: Route, renew = false) {
  const auth = new MemoryAuthStore();
  const activity = new Map<string, { value: string; expirationTtl: number }>();
  const requests: Request[] = [];
  const env = {
    ACCESS_MODE: mode,
    ONEDRIVE_ROOT: "Demo",
    ROOT_ID: root.id,
    MAX_FILE_MB: "1",
    COOKIE_ENCRYPTION_KEY: "test-fixture-only",
    MICROSOFT_CLIENT_ID: "demo",
    MICROSOFT_CLIENT_SECRET: "PRIVATE-CLIENT",
    AUTH_STATE: {
      idFromName: () => "fixture",
      get: () => ({
        async fetch(url: string, options: RequestInit) {
          const { userId, sealed } = JSON.parse(String(options.body));
          if (url.endsWith("/get-token")) return reply(auth.getToken(userId));
          if (url.endsWith("/put-token")) return reply(auth.putToken(userId, sealed));
          return reply({}, 404);
        },
      }),
    },
    OAUTH_KV: {
      async put(key: string, value: string, { expirationTtl }: { expirationTtl: number }) {
        activity.set(key, { value, expirationTtl });
      },
      async list({ prefix, limit }: { prefix: string; limit: number }) {
        return {
          keys: [...activity.keys()]
            .filter((key) => key.startsWith(prefix))
            .sort()
            .slice(0, limit)
            .map((name) => ({ name })),
        };
      },
      async get(key: string) {
        return JSON.parse(activity.get(key)!.value);
      },
    },
  } as unknown as Env;
  const identity = { userId: "fixture-owner" };
  for (const user of [identity.userId, "second-owner"]) {
    await storeTokenRecord(env, user, {
      access_token: "PRIVATE-OLD",
      refresh_token: "PRIVATE-REFRESH",
      expires_in: renew ? 1 : 3600,
    });
  }
  t.mock.method(globalThis, "fetch", async (input: RequestInfo | URL, init?: RequestInit) => {
    const request = new Request(input, init);
    requests.push(request.clone());
    const url = new URL(request.url);
    const path = decodeURIComponent(url.pathname).replace(/^\/v1\.0/, "");
    if (url.origin === new URL(service).origin && request.method === "GET") {
      const fixed = new Map([
        ["/me/drive/root:/Demo", root],
        ["/me/drive/items/child", child],
        ["/me/drive/items/note", file],
        ["/me/drive/items/nested", nested],
        ["/me/drive/items/outside", outside],
        ["/me/drive/items/top", { id: "top", folder: {}, parentReference: { driveId } }],
      ]);
      if (fixed.has(path)) return reply(fixed.get(path));
    }
    return route ? route(request, path) : reply({ message: "PRIVATE-UNEXPECTED" }, 404);
  });
  const server = new McpServer({ name: "test", version: "1" });
  const client = new Client({ name: "test", version: "1" });
  registerTools(server, () => ({ env, userId: identity.userId }), mode === "write");
  const [left, right] = InMemoryTransport.createLinkedPair();
  await Promise.all([server.connect(left), client.connect(right)]);
  t.after(async () => {
    await client.close();
    await server.close();
  });
  const call = async (name: string, args: Record<string, unknown> = {}, expectFailure = false) => {
    const output = await client.callTool({ name, arguments: args });
    const text = (output.content as { text: string }[])[0].text;
    assert.doesNotMatch(text, /PRIVATE-|https:\/\/graph.microsoft.com/);
    assert.equal(Boolean(output.isError), expectFailure, name + ": " + text.slice(0, 150));
    return expectFailure ? text : JSON.parse(text);
  };
  return { client, call, identity, auth, requests, activity, env };
}

for (const mode of ["read", "write"] as const) {
  test(mode + " discovery publishes the exact allowed catalog and annotations", async (t) => {
    const { client, requests } = await fixture(t, mode);
    const { tools } = await client.listTools();
    assert.deepEqual(
      tools.map((tool) => tool.name).sort(),
      [...reads, ...(mode === "write" ? writes : [])].sort(),
    );
    for (const tool of tools) {
      const read = reads.includes(tool.name);
      assert.equal(tool.annotations?.readOnlyHint, read, tool.name);
      assert.equal(tool.annotations?.idempotentHint, read, tool.name);
      assert.equal(tool.annotations?.openWorldHint, true, tool.name);
      assert.equal(
        tool.annotations?.destructiveHint,
        !read && !["create_word_document", "create_excel_workbook"].includes(tool.name),
        tool.name,
      );
      if (!read) assert.ok(tool.inputSchema.properties?.confirmed, tool.name);
    }
    assert.equal(requests.length, 0);
  });

  test(mode + " status refreshes expiring authorization once, rotates and seals the new grant", async (t) => {
    const { call, env, requests, auth, identity } = await fixture(
      t,
      mode,
      () =>
        reply({
          access_token: "PRIVATE-NEW",
          refresh_token: "PRIVATE-ROTATED",
          expires_in: 3600,
        }),
      true,
    );
    const status = { connected: true, allowedRoot: "Demo", rootId: root.id, access: mode };
    assert.deepEqual(await call("onedrive_status"), status);
    assert.deepEqual(await call("onedrive_status"), status);
    assert.equal(requests.filter((r) => r.url === TOKEN_ENDPOINT).length, 1);
    assert.equal(requests[0].url, TOKEN_ENDPOINT);
    assert.equal(requests[0].method, "POST");
    const params = new URLSearchParams(await requests[0].text());
    assert.equal(params.get("grant_type"), "refresh_token");
    assert.equal(params.get("refresh_token"), "PRIVATE-REFRESH");
    assert.deepEqual(
      params
        .get("scope")!
        .split(" ")
        .filter((s) => s.includes("/Files.")),
      [service.replace("/v1.0", "") + (mode === "read" ? "/Files.Read" : "/Files.ReadWrite")],
    );
    assert.ok(requests.slice(1).every((r) => r.headers.get("Authorization") === "Bearer PRIVATE-NEW"));
    const sealed = auth.getToken(identity.userId).value!;
    assert.doesNotMatch(sealed, /PRIVATE-/);
    const record = await openJson<{ refreshToken: string }>(env.COOKIE_ENCRYPTION_KEY, sealed);
    assert.equal(record.refreshToken, "PRIVATE-ROTATED");
  });
}

test("a failed refresh sends no Graph request, leaks no provider details, and preserves stored credentials", async (t) => {
  const { call, requests, auth, identity } = await fixture(
    t,
    "read",
    () => reply({ error_description: "PRIVATE-EXPIRED" }, 400),
    true,
  );
  const previous = auth.getToken(identity.userId).value;
  await call("onedrive_status", {}, true);
  assert.deepEqual(
    requests.map((r) => r.url),
    [TOKEN_ENDPOINT],
  );
  assert.equal(auth.getToken(identity.userId).value, previous);
});

test("activity is scoped per user and stores timestamps, names and outcomes for 30 days without file data", async (t) => {
  const { call, activity, identity, env } = await fixture(t, "read");
  await call("onedrive_status");
  await call("read_onedrive_file", { itemId: "outside" }, true);
  assert.equal(activity.size, 2);
  for (const [key, row] of activity) {
    assert.doesNotMatch(key + row.value, /fixture-owner|outside|note.txt|PRIVATE-|Demo/);
    assert.equal(row.expirationTtl, 30 * 86400);
    const event = JSON.parse(row.value);
    assert.deepEqual(Object.keys(event).sort(), ["at", "name", "success"]);
    assert.ok(Number.isFinite(Date.parse(event.at)));
  }
  const log = await call("list_activity");
  assert.equal(log.retentionDays, 30);
  assert.deepEqual(Object.fromEntries(log.events.map((e: any) => [e.name, e.success])), {
    onedrive_status: true,
    read_onedrive_file: false,
  });
  assert.equal((await call("list_activity", { limit: 1 })).events.length, 1);
  identity.userId = "second-owner";
  assert.deepEqual((await call("list_activity")).events, []);
  env.ROOT_ID = "changed-id";
  await call("onedrive_status", {}, true);
});

test("search continues after an empty filtered page and binds the cursor to its original account, query and limit", async (t) => {
  const { call, requests, identity } = await fixture(t, "read", (request) => {
    if (new URL(request.url).searchParams.get("$skiptoken")) return reply({ value: [nested] });
    return reply({ value: skipped, "@odata.nextLink": request.url + "&$skiptoken=PRIVATE-CONTINUATION" });
  });
  const search = { query: "today's notes", limit: 5 };
  const first = await call("search_onedrive", search);
  assert.deepEqual(first.results, []);
  assert.equal(first.hasMore, true);
  const next = { ...search, cursor: first.nextCursor };
  await call("search_onedrive", { ...next, limit: 6 }, true);
  await call("search_onedrive", { ...next, query: "different" }, true);
  await call("list_onedrive_folder", { cursor: next.cursor, limit: 5 }, true);
  identity.userId = "second-owner";
  await call("search_onedrive", next, true);
  identity.userId = "fixture-owner";
  const last = await call("search_onedrive", next);
  assert.deepEqual(
    last.results.map((r: any) => r.id),
    ["nested"],
  );
  assert.equal(last.hasMore, false);
  assert.equal(last.nextCursor, null);
  t.mock.method(Date, "now", () => new Date().getTime() + 16 * 60_000);
  await call("search_onedrive", next, true);
  const searches = requests.filter((r) => r.url.includes("/search("));
  assert.equal(searches.length, 2);
  assert.match(decodeURIComponent(searches[0].url), /today''s notes/);
  assert.equal(new URL(searches[1].url).searchParams.get("$skiptoken"), "PRIVATE-CONTINUATION");
});

test("folder and search page bounds are enforced before fetching, and foreign next links are rejected", async (t) => {
  const { call, requests } = await fixture(t, "read", () =>
    reply({ value: [], "@odata.nextLink": "https://example.invalid/page" }),
  );
  for (const limit of [0, 201]) await call("list_onedrive_folder", { limit }, true);
  await call("search_onedrive", { query: "example", limit: 101 }, true);
  await call("list_onedrive_folder", { path: "../Elsewhere" }, true);
  await call("list_onedrive_folder", { path: "Child", folderId: "child" }, true);
  assert.equal(requests.length, 0);
  await call("list_onedrive_folder", {}, true);
  assert.ok(requests.every((r) => r.url.startsWith(service + "/me/drive/")));
});

test("folder paths resolve to scoped IDs and skip nonchildren or remote items, including on continuation", async (t) => {
  const { call, requests } = await fixture(t, "read", (request, path) => {
    if (path === "/me/drive/items/root-id:/Child folder") return reply({ id: child.id });
    if (path !== "/me/drive/items/child/children") return reply({}, 404);
    if (new URL(request.url).searchParams.get("$skiptoken")) return reply({ value: [nested] });
    return reply({
      value: [file, { ...nested, remoteItem: {} }],
      "@odata.nextLink": request.url + "&$skiptoken=PRIVATE-CHILD",
    });
  });
  const first = await call("list_onedrive_folder", { path: "Child folder", limit: 2 });
  assert.deepEqual(first.results, []);
  assert.equal(first.hasMore, true);
  const second = await call("list_onedrive_folder", {
    folderId: child.id,
    limit: 2,
    cursor: first.nextCursor,
  });
  assert.equal(second.hasMore, false);
  assert.deepEqual(
    second.results.map((r: any) => r.id),
    ["nested"],
  );
  assert.equal(new URL(requests.at(-1)!.url).searchParams.get("$top"), "2");
});

test("out-of-folder items, shortcuts and oversized documents are denied before downloading any bytes", async (t) => {
  const { call, requests } = await fixture(t, "read", (_r, path) => {
    if (path.endsWith("/large")) return reply({ ...file, id: "large", size: 1024 * 1024 + 1 });
    if (path.endsWith("/shortcut")) return reply({ ...file, id: "shortcut", remoteItem: {} });
    return reply({}, 404);
  });
  for (const itemId of ["outside", "shortcut", "large"]) await call("read_onedrive_file", { itemId }, true);
  assert.ok(requests.every((r) => !r.url.includes("/content")));
});

test("bounded UTF-8 text reading walks the parent chain, redownloads live bytes, and stops at the final chunk", async (t) => {
  const source = "Résumé\nApril";
  const { call, requests } = await fixture(t, "read", (_r, path) =>
    path === "/me/drive/items/nested/content" ? new Response(source) : reply({}, 404),
  );
  const args = { itemId: "nested", maxChars: 6 };
  const first = await call("read_onedrive_file", args);
  assert.equal(first.text, "Résumé");
  assert.equal(first.startChar, 0);
  assert.equal(first.nextStartChar, 6);
  const second = await call("read_onedrive_file", { ...args, startChar: first.nextStartChar });
  assert.equal(first.text + second.text, source);
  assert.equal(second.endChar, source.length);
  assert.equal(second.totalChars, source.length);
  assert.equal(second.nextStartChar, null);
  assert.equal(requests.filter((r) => r.url.includes("/items/child?")).length, 2);
  const downloads = requests.filter((r) => r.url.endsWith("/content"));
  assert.equal(downloads.length, 2);
  assert.ok(downloads.every((r) => r.headers.get("if-match") === file.eTag));
});

test("search validates nested ancestry even for matching indexed paths, and accepts canonical next links", async (t) => {
  const { call } = await fixture(t, "read", (request) => {
    if (new URL(request.url).searchParams.get("$skiptoken")) return reply({ value: [nested] });
    const misleading = {
      ...outside,
      parentReference: { ...outside.parentReference, path: "/drive/root:/Demo/Sub" },
    };
    return reply({
      value: [misleading, file],
      "@odata.nextLink": request.url.replace("/me/drive/", "/drives/drive/") + "&$skiptoken=next",
    });
  });
  const first = await call("search_onedrive", { query: "test" });
  assert.deepEqual(
    first.results.map((x: any) => x.id),
    ["note"],
  );
  const next = await call("search_onedrive", { query: "test", cursor: first.nextCursor });
  assert.deepEqual(
    next.results.map((x: any) => x.id),
    ["nested"],
  );
});
