import assert from "node:assert/strict";
import { test, type TestContext } from "node:test";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { registerOperations } from "../src/operations.ts";
import { sealJson } from "../src/security.ts";

const root = {
  id: "folder",
  name: "Demo",
  eTag: '"root"',
  folder: {},
  parentReference: { id: "driveRoot", driveId: "drive", path: "/drive/root:" },
};
const parentReference = { driveId: "drive", id: root.id, path: "/drive/root:/Demo" };
const file = {
  id: "file",
  name: "note.txt",
  file: { mimeType: "text/plain" },
  size: 5,
  parentReference,
  eTag: '"tag"',
  "@microsoft.graph.downloadUrl": "https://example.files.1drv.com/PRIVATE-DOWNLOAD",
};
const approved = { itemId: file.id, expectedETag: file.eTag, confirmed: true };
const graph = "https://graph.microsoft.com";
const uploadUrl = "https://example.up.1drv.com/up/PRIVATE-UPLOAD";
const expirationDateTime = () => new Date(Date.now() + 60_000).toISOString();
const response = (value: unknown, status = 200) => Response.json(value, { status });
const empty = (status = 204) => new Response(null, { status });

async function fixture(
  t: TestContext,
  respond: (r: Request, path: string) => Response | Promise<Response>,
  includeWrites = true,
) {
  const secret = "fixture encryption key - synthetic only";
  const sealed = await sealJson(secret, {
    accessToken: "PRIVATE-TOKEN",
    refreshToken: "PRIVATE-REFRESH",
    scope: "Files.ReadWrite",
    expiresAt: Date.now() + 3_600_000,
  });
  const requests: Request[] = [];
  const env: any = {
    ACCESS_MODE: "write",
    ONEDRIVE_ROOT: "Demo",
    OWNER_MICROSOFT_ID: "owner",
    COOKIE_ENCRYPTION_KEY: secret,
    MAX_FILE_MB: "10",
    OAUTH_KV: { put: async () => {} },
    AUTH_STATE: {
      idFromName: () => "fixture",
      get: () => ({ fetch: async () => response({ ok: true, found: true, value: sealed }) }),
    },
  };
  t.mock.method(globalThis, "fetch", async (input: RequestInfo | URL, init?: RequestInit) => {
    const request = new Request(input, init);
    requests.push(request.clone());
    const url = new URL(request.url);
    const path = decodeURIComponent(url.pathname).replace(/^\/v1\.0/, "");
    if (url.origin === graph && request.method === "GET") {
      if (path === "/me/drive/root:/Demo" || path === "/me/drive/items/folder") return response(root);
      if (path === "/me/drive/items/file") return response(file);
    }
    return respond(request, path);
  });
  const server = new McpServer({ name: "fixture", version: "1" });
  const client = new Client({ name: "fixture", version: "1" });
  const context = { env, userId: "owner" };
  registerOperations(server, () => context, includeWrites);
  const [fromServer, fromClient] = InMemoryTransport.createLinkedPair();
  await Promise.all([server.connect(fromServer), client.connect(fromClient)]);
  t.after(async () => {
    await client.close();
    await server.close();
  });
  const call = async (name: string, args: Record<string, unknown>, failure = false) => {
    const output = await client.callTool({ name, arguments: args });
    const content = (output.content as { text: string }[])[0].text;
    assert.doesNotMatch(content, /PRIVATE-|raw-provider-message/);
    assert.equal(Boolean(output.isError), failure, name + ": " + content.slice(0, 250));
    return failure ? content : JSON.parse(content);
  };
  return { client, call, requests, env, context };
}

test("SDK lists 14 operations and marks all nine mutations for confirmation", async (t) => {
  const { client, call, requests } = await fixture(t, () => empty(400));
  const { tools } = await client.listTools();
  assert.equal(tools.length, 14);
  const writes = tools.filter((tool) => !tool.annotations?.readOnlyHint);
  assert.equal(writes.length, 9);
  for (const tool of writes) {
    assert.ok(tool.annotations?.destructiveHint);
    assert.ok(tool.inputSchema.required?.includes("confirmed"));
  }
  await call("delete_item", { ...approved, confirmed: false }, true);
  await call("move_item", { ...approved, expectedETag: "*", name: "test" }, true);
  assert.equal(requests.length, 0);
});

test("read-only discovery exposes exactly the five read operations", async (t) => {
  const { client, requests } = await fixture(t, () => empty(400), false);
  const { tools } = await client.listTools();
  assert.deepEqual(tools.map((tool) => tool.name).sort(), [
    "download_file",
    "get_drive_info",
    "get_item_metadata",
    "list_sharing_links",
    "list_versions",
  ]);
  assert.ok(tools.every((tool) => tool.annotations?.readOnlyHint));
  assert.equal(requests.length, 0);
});

test("metadata, quota and versions return selected fields, never download credentials", async (t) => {
  const { call, requests } = await fixture(t, (_r, path) =>
    path === "/me/drive"
      ? response({ id: "drive", driveType: "personal", quota: { total: 16 }, owner: "PRIVATE-OWNER" })
      : response({
          value: [{ id: "2", size: 5, url: "PRIVATE-VERSION" }],
          "@odata.nextLink": graph + "/v1.0/me/drive/items/file/versions?$skiptoken=page2",
        }),
  );
  assert.equal((await call("get_item_metadata", { itemId: "file" })).eTag, file.eTag);
  assert.equal((await call("get_drive_info", {})).quota.total, 16);
  const page = await call("list_versions", { itemId: "file" });
  assert.deepEqual(page.versions, [{ id: "2", size: 5 }]);
  assert.doesNotMatch(page.nextCursor, /page2/);
  await call("list_sharing_links", { itemId: "file", cursor: page.nextCursor }, true);
  await call("list_versions", { itemId: "file", cursor: page.nextCursor });
  assert.equal(new URL(requests.at(-1)!.url).searchParams.get("$skiptoken"), "page2");
});

test("download fragments have bounded ranges, require a consistent eTag, and return base64", async (t) => {
  const { call, requests } = await fixture(t, (_r, path) =>
    path.endsWith("/content")
      ? new Response(null, { status: 302, headers: { location: file["@microsoft.graph.downloadUrl"] } })
      : new Response("lo", {
          status: 206,
          headers: { "content-range": "bytes 3-4/5", "content-length": "2" },
        }),
  );
  await call("download_file", { itemId: "file", offset: 3 }, true);
  await call("download_file", { itemId: "file", length: 49153 }, true);
  const part = await call("download_file", { itemId: "file", expectedETag: file.eTag, offset: 3 });
  assert.equal(part.base64, btoa("lo"));
  assert.equal(part.nextOffset, null);
  assert.equal(requests.at(-1)?.headers.get("range"), "bytes=3-4");
  assert.equal(requests.at(-1)?.headers.has("authorization"), false);
});

test("unapproved writes, stale tags, protected root and out-of-scope folders cannot reach a mutation", async (t) => {
  const { call, requests, env } = await fixture(t, () =>
    response({ ...root, id: "elsewhere", parentReference: { driveId: "other", id: "other" } }),
  );
  await call("delete_item", { ...approved, expectedETag: '"old"' }, true);
  await call("delete_item", { ...approved, itemId: "folder", expectedETag: root.eTag }, true);
  await call("move_item", { ...approved, parentId: "elsewhere" }, true);
  await call("upload_file", { name: "../outside", data: "YQ==", confirmed: true }, true);
  await call("upload_file", { overwriteItemId: "file", data: "YQ==", confirmed: true }, true);
  await call("upload_file", { name: "new", data: "?", confirmed: true }, true);
  env.ACCESS_MODE = "read";
  await call("delete_item", approved, true);
  assert.ok(requests.every((r) => r.method === "GET"));
});

test("create, rename, copy, restore and recycle honor Graph semantics", async (t) => {
  const { call, requests } = await fixture(t, (r, path) => {
    if (path.endsWith("/children"))
      return response({ ...root, id: "new", name: "new", parentReference }, 201);
    if (path.endsWith("/copy"))
      return new Response(null, {
        status: 202,
        headers: { Location: "https://example.com/PRIVATE-MONITOR" },
      });
    if (r.method === "PATCH") return response({ ...file, name: "renamed" });
    return empty();
  });
  await call("create_folder", { name: "new", confirmed: true });
  assert.equal((await requests.at(-1)!.json())["@microsoft.graph.conflictBehavior"], "fail");
  await call("move_item", { ...approved, name: "renamed" });
  assert.deepEqual(await requests.at(-1)!.json(), { name: "renamed" });
  assert.equal((await call("copy_item", { ...approved, parentId: "root", name: "copy" })).status, "accepted");
  assert.equal(new URL(requests.at(-1)!.url).search, "");
  await call("restore_version", { ...approved, versionId: "1.0" });
  assert.ok(requests.at(-1)?.url.endsWith("/versions/1.0/restoreVersion"));
  assert.equal((await call("delete_item", approved)).status, "recycled");
  assert.equal(requests.at(-1)?.method, "DELETE");
  assert.ok(requests.at(-1)?.url.endsWith("/me/drive/items/file"));
  for (const r of requests.filter((r) => r.method !== "GET").slice(1))
    assert.equal(r.headers.get("if-match"), file.eTag);
});

test("link administration excludes inherited and direct grants, tracks existing links and partial invitations", async (t) => {
  const link = { id: "link", link: { type: "view", scope: "anonymous", webUrl: "https://1drv.ms/EXAMPLE" } };
  const inherited = { ...link, id: "inherited", inheritedFrom: { id: "folder" } };
  const { call, requests } = await fixture(t, (r, path) => {
    if (r.method === "DELETE") return empty();
    if (path.endsWith("/permissions")) return response({ value: [inherited, link, { id: "direct" }] });
    if (path.endsWith("/inherited")) return response(inherited);
    if (path.endsWith("/direct")) return response({ id: "direct", roles: ["read"] });
    if (path.endsWith("/invite"))
      return response({ value: [{ id: "ok" }, { error: { message: "raw-provider-message" } }] }, 207);
    return response(link);
  });
  const links = await call("list_sharing_links", { itemId: "file" });
  assert.equal(links.links.length, 1);
  assert.equal(links.links[0].webUrl, undefined);
  const created = await call("create_sharing_link", { ...approved, type: "view", scope: "anonymous" });
  assert.equal(created.created, false);
  assert.equal(created.webUrl, link.link.webUrl);
  for (const permissionId of ["inherited", "direct"])
    await call("revoke_sharing_link", { ...approved, permissionId }, true);
  await call("revoke_sharing_link", { ...approved, permissionId: "link" });
  assert.equal(requests.filter((r) => r.method === "DELETE").length, 1);
  const invited = await call("invite_recipients", {
    ...approved,
    recipients: ["one@example.test", "two@example.test"],
    role: "read",
    sendInvitation: false,
  });
  assert.equal(invited.status, "partial_or_unconfirmed");
  const body = await requests.at(-1)!.json();
  assert.equal(body.requireSignIn, true);
  assert.equal(body.sendInvitation, false);
  assert.equal(body.retainInheritedPermissions, true);
});

test("single uploads distinguish fail-on-conflict creation, explicit overwrite, and sanitized errors", async (t) => {
  const newFile = { ...file, id: "new", name: "new.txt" };
  let existing = { ...file, id: "replace" };
  const { call, requests } = await fixture(t, (r, path) => {
    if (path.includes("conflict")) return response({ message: "raw-provider-message" }, 409);
    if (r.method === "GET") return response(path.endsWith("/new") ? newFile : existing);
    if (path.includes("new.txt")) return response({ id: newFile.id }, 201);
    existing = { ...existing, size: 3, eTag: '"updated"' };
    return response(existing);
  });
  const data = { encoding: "utf8", data: "hello", confirmed: true };
  const created = await call("upload_file", { ...data, name: "new.txt" });
  assert.equal(created.item.size, 5);
  assert.equal(requests.at(-1)?.method, "GET");
  assert.ok(requests.at(-1)?.url.includes("/items/new?"));
  const creation = requests.find((r) => r.method === "PUT")!;
  assert.equal(new URL(creation.url).searchParams.get("@microsoft.graph.conflictBehavior"), "fail");
  assert.equal(await creation.text(), "hello");
  const replaced = await call("upload_file", {
    data: "AAEC",
    overwriteItemId: existing.id,
    expectedETag: file.eTag,
    confirmed: true,
  });
  assert.equal(replaced.item.eTag, '"updated"');
  assert.equal(requests.at(-1)?.method, "GET");
  const replacement = requests.filter((r) => r.method === "PUT").at(-1)!;
  assert.equal(replacement.headers.get("if-match"), file.eTag);
  assert.deepEqual([...new Uint8Array(await replacement.arrayBuffer())], [0, 1, 2]);
  await call("upload_file", { ...data, name: "conflict" }, true);
});

test("upload receipts bind the user, target and offset. Only sequential bytes go to Microsoft without Graph credentials", async (t) => {
  const { call, requests, context } = await fixture(t, (r, path) => {
    if (path.endsWith("/createUploadSession"))
      return response({ uploadUrl, expirationDateTime: expirationDateTime() });
    if (r.headers.get("content-range") === "bytes 0-327679/327681")
      return response(
        {
          nextExpectedRanges: ["327680-"],
          expirationDateTime: expirationDateTime(),
        },
        202,
      );
    return response({ ...file, id: "new", name: "big.bin", size: 327681 }, r.method === "GET" ? 200 : 201);
  });
  const newFile = { name: "big.bin", totalBytes: 327681, confirmed: true };
  await call("upload_file", { ...newFile, data: "YQ==" }, true);
  const first = await call("upload_file", { ...newFile, data: Buffer.alloc(327680).toString("base64") });
  assert.equal(first.complete, false);
  const rest = { ...newFile, offset: first.offset, uploadReceipt: first.uploadReceipt, data: "YQ==" };
  await call("upload_file", { ...rest, name: "wrong" }, true);
  await call("upload_file", { ...rest, offset: first.offset - 1 }, true);
  context.userId = "different";
  await call("upload_file", rest, true);
  context.userId = "owner";
  assert.equal((await call("upload_file", rest)).complete, true);
  const parts = requests.filter((r) => r.url === uploadUrl);
  assert.equal(parts.length, 2);
  assert.ok(parts.every((r) => !r.headers.has("Authorization") && r.redirect === "manual"));
  assert.equal(parts[1].headers.get("Content-Range"), "bytes 327680-327680/327681");
});

test("unsupported upload hosts never receive file content", async (t) => {
  const { call, requests } = await fixture(t, () =>
    response({
      uploadUrl: "https://example.invalid/PRIVATE-UPLOAD",
      expirationDateTime: expirationDateTime(),
    }),
  );
  await call(
    "upload_file",
    { name: "big", totalBytes: 327681, confirmed: true, data: Buffer.alloc(327680).toString("base64") },
    true,
  );
  assert.ok(requests.every((r) => new URL(r.url).origin === graph));
});

test("a chunked replacement rechecks the source eTag before sending any subsequent fragment", async (t) => {
  const { call, requests } = await fixture(t, (_r, path) => {
    if (path.endsWith("/createUploadSession"))
      return response({ uploadUrl, expirationDateTime: expirationDateTime() });
    return response({ nextExpectedRanges: ["327680-"], expirationDateTime: expirationDateTime() }, 202);
  });
  const target = { overwriteItemId: "file", expectedETag: file.eTag, totalBytes: 327681, confirmed: true };
  const first = await call("upload_file", { ...target, data: Buffer.alloc(327680).toString("base64") });
  const session = requests.find((r) => r.method === "POST")!;
  assert.ok(session.url.endsWith("/me/drive/items/file/createUploadSession"));
  assert.equal(session.headers.get("if-match"), file.eTag);
  assert.equal((await session.json()).item["@microsoft.graph.conflictBehavior"], "replace");
  const next = { ...target, data: "YQ==", offset: first.offset, uploadReceipt: first.uploadReceipt };
  await call("upload_file", { ...next, expectedETag: '"unrelated"' }, true);
  await call("upload_file", { ...next, uploadReceipt: first.uploadReceipt.slice(1) }, true);
  t.mock.method(Date, "now", () => Date.parse(first.expires) + 1);
  await call("upload_file", next, true);
  assert.equal(requests.filter((r) => r.url === uploadUrl).length, 1);
});

test("upload confirmation rejects a changed name, parent, drive, size, version or wrong file identity", async (t) => {
  const uploaded = { ...file, id: "new", name: "new.txt", size: 5, eTag: '"new"' };
  let observed: Record<string, unknown> = {};
  const { call, requests } = await fixture(t, (r, _path) =>
    r.method === "PUT" ? response(uploaded, 201) : response(observed),
  );
  const conflicts = [
    { name: "other.txt" },
    { size: 6 },
    { size: undefined },
    { id: "other" },
    { file: undefined, folder: {} },
    { eTag: '"later"' },
    { eTag: undefined },
    { parentReference: { ...parentReference, id: "elsewhere" } },
    { parentReference: { ...parentReference, driveId: "elsewhere" } },
  ];
  for (const conflict of conflicts) {
    observed = { ...uploaded, ...conflict };
    const error = await call(
      "upload_file",
      { name: "new.txt", data: "hello", encoding: "utf8", confirmed: true },
      true,
    );
    assert.match(error, /Check the destination/);
  }
  const error = await call(
    "upload_file",
    { overwriteItemId: file.id, expectedETag: file.eTag, data: "hello", encoding: "utf8", confirmed: true },
    true,
  );
  assert.match(error, /Check the destination/);
  assert.equal(requests.filter((r) => r.method === "PUT").length, conflicts.length + 1);
});

const chunk = {
  name: "large.bin",
  totalBytes: 327681,
  confirmed: true,
  data: Buffer.alloc(327680).toString("base64"),
};
const sessionStart = () => response({ uploadUrl, expirationDateTime: expirationDateTime() });
const statusOf = (ranges: string[], status = 200) =>
  response({ nextExpectedRanges: ranges, expirationDateTime: expirationDateTime() }, status);

test("a non-final lost response or duplicate fragment is reconciled by status without replaying bytes", async (t) => {
  let failure = 0;
  const { call, requests } = await fixture(t, (request, path) => {
    if (path.endsWith("/createUploadSession")) return sessionStart();
    if (request.method === "GET") return statusOf(["327680-"]);
    if (failure === 0) throw new Error("PRIVATE-UPLOAD");
    return empty(failure);
  });
  for (failure of [0, 416, 503]) {
    const next = await call("upload_file", chunk);
    assert.equal(next.complete, false);
    assert.equal(next.offset, 327680);
    assert.equal(next.retryChunk, false);
    assert.ok(next.uploadReceipt);
  }
  const transfers = requests.filter((r) => r.url === uploadUrl);
  assert.deepEqual(
    transfers.map((r) => r.method),
    ["PUT", "GET", "PUT", "GET", "PUT", "GET"],
  );
  assert.ok(transfers.every((r) => !r.headers.has("Authorization") && r.redirect === "manual"));
});

test("the server can specifically request the missing first fragment with the same upload session", async (t) => {
  let sent = 0;
  const { call, requests } = await fixture(t, (request, path) => {
    if (path.endsWith("/createUploadSession")) return sessionStart();
    if (request.method === "GET") return statusOf(["0-"]);
    if (++sent === 1) return empty(500);
    return statusOf(["327680-327680"], 202);
  });
  const pending = await call("upload_file", chunk);
  assert.equal(pending.offset, 0);
  assert.equal(pending.retryChunk, true);
  assert.equal(sent, 1);
  const accepted = await call("upload_file", { ...chunk, offset: 0, uploadReceipt: pending.uploadReceipt });
  assert.equal(accepted.offset, 327680);
  assert.equal(accepted.retryChunk, false);
  assert.equal(requests.filter((r) => r.method === "POST").length, 1);
  assert.equal(sent, 2);
});

test("an ambiguous range, session redirect or expired progress cannot produce a continuation", async (t) => {
  let status: Response;
  const { call, requests } = await fixture(t, (request, path) => {
    if (path.endsWith("/createUploadSession")) return sessionStart();
    return request.method === "GET" ? status : empty(416);
  });
  for (status of [
    statusOf(["12345-"]),
    statusOf(["0-99", "150-"]),
    statusOf([]),
    response({ nextExpectedRanges: ["0-"], expirationDateTime: "2000-01-01T00:00:00Z" }),
    new Response(null, { status: 302, headers: { location: "https://example.invalid/" } }),
    empty(404),
  ]) {
    const message = await call("upload_file", chunk, true);
    assert.match(message, /Check the destination/);
  }
  assert.ok(requests.every((r) => new URL(r.url).origin === graph || r.url === uploadUrl));
});

test("a lost final response never triggers another transfer and a mismatched completed upload is unconfirmed", async (t) => {
  let lost = true;
  const { call, requests } = await fixture(t, (request, path) => {
    if (path.endsWith("/createUploadSession")) return sessionStart();
    if (path.endsWith("/items/new")) return response({ ...file, id: "new", name: chunk.name, size: 123 });
    if (request.headers.get("content-range") === "bytes 0-327679/327681") return statusOf(["327680-"], 202);
    if (lost) throw new Error("PRIVATE-UPLOAD");
    return response({ id: "new" }, 201);
  });
  for (lost of [true, false]) {
    const first = await call("upload_file", chunk);
    const before = requests.length;
    const message = await call(
      "upload_file",
      { ...chunk, offset: first.offset, data: "YQ==", uploadReceipt: first.uploadReceipt },
      true,
    );
    assert.match(message, /Check the destination/);
    assert.deepEqual(
      requests
        .slice(before)
        .filter((r) => r.url === uploadUrl)
        .map((r) => r.method),
      ["PUT"],
    );
  }
});
