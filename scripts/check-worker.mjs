// Exercise the compiled Worker locally. All outbound HTTP is handled by this fixture.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createHash, randomBytes } from "node:crypto";
import { Miniflare, Response, convertV4MiniflareOptions } from "miniflare";
const base = "https://worker.example.org",
  redirect = "https://hub.example.org/oauth/callback";
const selectedFolder = "Documents/Project Alpha";
const selectedPath = "/v1.0/me/drive/root:/" + selectedFolder;
const worker = readFileSync("dist/index.js", "utf8");
const cookie = (r) =>
  r.headers
    .getSetCookie()
    .map((v) => v.split(";")[0])
    .join("; ");
async function exercise(optIn) {
  const replies = [],
    scopes = [],
    writes = [],
    unexpected = [];
  const db = new Miniflare(
    convertV4MiniflareOptions({
      host: "127.0.0.1",
      port: 0,
      cf: false,
      workers: [
        {
          name: "onedrive",
          compatibilityDate: "2026-07-13",
          compatibilityFlags: ["nodejs_compat"],
          modules: [{ type: "ESModule", path: "worker.mjs", contents: worker }],
          durableObjects: {
            MCP_OBJECT: { className: "OneDriveMCP", useSQLite: true },
            AUTH_STATE: { className: "AuthState", useSQLite: true },
          },
          kvNamespaces: ["OAUTH_KV"],
          bindings: {
            MICROSOFT_CLIENT_ID: "example",
            MICROSOFT_CLIENT_SECRET: "fixture",
            COOKIE_ENCRYPTION_KEY: randomBytes(32).toString("hex"),
            ACCESS_MODE: optIn ? "write" : "read",
            ALLOW_WHOLE_DRIVE: String(optIn),
            ONEDRIVE_ROOT: "Documents",
            MCP_REDIRECT_URIS: redirect,
          },
          outboundService: async (req) => {
            const url = new URL(req.url);
            replies.push(url.host + url.pathname);
            if (
              req.method === "POST" &&
              url.href === "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
            ) {
              const scope = new URLSearchParams(await req.text()).get("scope");
              scopes.push(scope);
              return Response.json({
                access_token: "fixture",
                refresh_token: "fixture",
                scope,
                expires_in: 3600,
              });
            }
            if (url.origin === "https://graph.microsoft.com" && req.method === "GET") {
              if (url.pathname === "/v1.0/me")
                return Response.json({ id: "fixture", displayName: "Test account" });
              if (decodeURIComponent(url.pathname) === selectedPath)
                return Response.json({
                  id: "project",
                  folder: {},
                  name: "Project Alpha",
                  parentReference: { driveId: "drive", id: "docs" },
                });
              if (["/v1.0/me/drive/root", "/v1.0/me/drive/items/home"].includes(url.pathname))
                return Response.json({
                  id: "home",
                  folder: {},
                  name: "OneDrive",
                  root: {},
                  parentReference: { driveId: "drive" },
                });
              if (url.pathname === "/v1.0/me/drive/items/other")
                return Response.json({
                  id: "other",
                  file: {},
                  name: "Elsewhere.txt",
                  parentReference: { id: "home", driveId: "drive", path: "/drive/root:" },
                });
            }
            if (
              url.origin === "https://graph.microsoft.com" &&
              req.method === "POST" &&
              url.pathname.endsWith("/children")
            ) {
              const body = await req.json();
              writes.push({ path: url.pathname, body });
              return Response.json(
                { id: "new", name: body.name, folder: {}, parentReference: { id: "home", driveId: "drive" } },
                { status: 201 },
              );
            }
            unexpected.push(req.method + " " + url.host + url.pathname);
            return new Response("No live HTTP in test", { status: 404 });
          },
        },
      ],
    }),
  );
  const call = (path, init = {}) => db.dispatchFetch(base + path, { ...init, redirect: "manual" });
  const post = (path, params, headers = {}) =>
    call(path, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded", ...headers },
      body: new URLSearchParams(params).toString(),
    });
  const client = (dest) =>
    call("/register", {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        client_name: "Example gateway",
        redirect_uris: [dest],
        grant_types: ["authorization_code", "refresh_token"],
        response_types: ["code"],
        token_endpoint_auth_method: "none",
      }),
    });
  async function connect(mode, location, expectDenied = false) {
    const reg = await client(redirect);
    assert.ok(reg.ok);
    const { client_id } = await reg.json();
    const verifier = randomBytes(48).toString("base64url");
    const challenge = createHash("sha256").update(verifier).digest("base64url");
    const params = new URLSearchParams({
      response_type: "code",
      client_id,
      redirect_uri: redirect,
      state: "fixture",
      code_challenge: challenge,
      code_challenge_method: "S256",
    });
    const auth = await call("/authorize?" + params);
    assert.equal(auth.status, 200);
    const html = await auth.text();
    assert.match(html, /Connect a personal Microsoft account to <strong>Example gateway<\/strong>/);
    assert.match(html, /hub\.example\.org/);
    assert.match(html, /name="mode" value="read" checked/);
    assert.match(html, /name="location" value="folder" checked/);
    assert.match(html, /type="text" name="folder"/);
    assert.equal(html.includes('name="mode" value="write"'), optIn);
    assert.equal(html.includes('name="location" value="drive"'), optIn);
    assert.doesNotMatch(html, /value="(?:drive|write)" checked/);
    const hidden = (key) => html.match(new RegExp('name="' + key + '" value="([^"]+)"'))[1];
    const before = replies.length;
    const user = await post(
      "/authorize",
      {
        approval_id: hidden("approval_id"),
        csrf_token: hidden("csrf_token"),
        mode,
        location,
        folder: selectedFolder,
      },
      { origin: base, cookie: cookie(auth) },
    );
    if (expectDenied) {
      assert.equal(user.status, 400);
      assert.match(await user.text(), /Choose a valid access level/);
      assert.equal(user.headers.has("location"), false);
      assert.equal(replies.length, before);
      console.log("PASS restricted server rejected", mode, location, "before Microsoft sign-in");
      return;
    }
    assert.equal(user.status, 302);
    const ms = new URL(user.headers.get("location"));
    assert.equal(
      ms.origin + ms.pathname,
      "https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize",
    );
    assert.equal(ms.searchParams.get("redirect_uri"), base + "/callback");
    assert.deepEqual(
      ms.searchParams
        .get("scope")
        .split(" ")
        .filter((v) => v.includes("/Files.")),
      ["https://graph.microsoft.com/Files." + (mode === "write" ? "ReadWrite" : "Read")],
    );
    assert.equal(ms.searchParams.get("prompt"), "select_account");
    assert.equal(ms.searchParams.has("login_hint"), false);
    assert.ok(ms.searchParams.get("state"));
    const callback = await call("/callback?code=fixture&state=" + ms.searchParams.get("state"), {
      headers: { cookie: cookie(user) },
    });
    if (callback.status !== 302)
      throw new Error(
        "Unexpected Microsoft fixture callback " +
          callback.status +
          " " +
          (await callback.text()).slice(0, 230),
      );
    assert.equal(scopes.at(-1), ms.searchParams.get("scope"));
    const hub = new URL(callback.headers.get("location"));
    assert.equal(hub.origin + hub.pathname, redirect);
    const token = await post("/token", {
      grant_type: "authorization_code",
      code: hub.searchParams.get("code"),
      client_id,
      redirect_uri: redirect,
      code_verifier: verifier,
    });
    assert.equal(token.status, 200);
    const grant = await token.json();
    assert.ok(grant.refresh_token);
    const renewed = await post("/token", {
      grant_type: "refresh_token",
      refresh_token: grant.refresh_token,
      client_id,
    });
    assert.equal(renewed.status, 200);
    const credentials = await renewed.json();
    assert.ok(credentials.access_token);
    const headers = {
      "content-type": "application/json",
      accept: "application/json, text/event-stream",
      authorization: "Bearer " + credentials.access_token,
    };
    let seq = 1;
    const rpc = async (method, params = {}, allowUnknownTool = false) => {
      const id = seq++;
      const response = await call("/mcp", {
        method: "POST",
        headers,
        body: JSON.stringify({ jsonrpc: "2.0", id, method, params }),
      });
      if (response.headers.has("mcp-session-id"))
        headers["mcp-session-id"] = response.headers.get("mcp-session-id");
      if (!response.ok) throw new Error("Unexpected MCP response " + method + " " + response.status);
      const body = await response.text();
      const data = body.trim().startsWith("{")
        ? JSON.parse(body)
        : body
            .split("\n")
            .filter((l) => l.startsWith("data:"))
            .map((l) => JSON.parse(l.slice(5)))
            .find((x) => x.id === id);
      if (allowUnknownTool && data?.error && /unknown tool|not found/i.test(data.error.message))
        return { isError: true };
      assert.ok(data?.result, "Missing result " + method + " " + String(data?.error?.message).slice(0, 100));
      return data.result;
    };
    const init = await rpc("initialize", {
      protocolVersion: "2025-06-18",
      clientInfo: { name: "offline", version: "1" },
      capabilities: {},
    });
    headers["mcp-protocol-version"] = init.protocolVersion;
    const notification = await call("/mcp", {
      method: "POST",
      headers,
      body: JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }),
    });
    await notification.text();
    const { tools } = await rpc("tools/list");
    assert.equal(tools.length, mode === "write" ? 23 : 10);
    assert.equal(
      tools.some((t) => t.name === "create_folder"),
      mode === "write",
    );
    const status = await rpc("tools/call", { name: "onedrive_status", arguments: {} });
    const state = JSON.parse(status.content[0].text);
    assert.equal(state.access, mode);
    assert.equal(state.allowedRoot, location === "folder" ? selectedFolder : "/");
    assert.equal(state.rootId, location === "folder" ? "project" : "home");
    const other = await rpc("tools/call", { name: "get_item_metadata", arguments: { itemId: "other" } });
    if (location === "folder") {
      assert.equal(other.isError, true);
      assert.doesNotMatch(other.content[0].text, /Elsewhere\.txt/);
    } else assert.equal(JSON.parse(other.content[0].text).id, "other");
    const count = writes.length;
    const creation = await rpc(
      "tools/call",
      { name: "create_folder", arguments: { name: "Offline test", confirmed: true } },
      mode === "read",
    );
    if (mode === "read") {
      assert.equal(creation.isError, true);
      assert.equal(writes.length, count);
    } else {
      assert.equal(JSON.parse(creation.content[0].text).id, "new");
      assert.equal(writes.length, count + 1);
      assert.equal(writes.at(-1).path, "/v1.0/me/drive/items/" + state.rootId + "/children");
      assert.equal(writes.at(-1).body.name, "Offline test");
    }
    console.log(
      "PASS",
      optIn ? "opt-in" : "restricted",
      mode,
      location,
      tools.length,
      "tools, account picker, refresh, scope and mock writes",
    );
  }
  try {
    const invalid = await client("https://unapproved.example.org/redirect");
    assert.equal(invalid.status, 400);
    const response = await call("/.well-known/oauth-authorization-server");
    assert.ok(response.ok);
    assert.equal((await response.json()).registration_endpoint, base + "/register");
    if (!optIn) {
      await connect("read", "drive", true);
      await connect("write", "folder", true);
      await connect("write", "drive", true);
    }
    await connect("read", "folder");
    if (optIn) await connect("write", "drive");
    assert.deepEqual(unexpected, []);
    assert.equal(scopes.length, optIn ? 2 : 1);
    assert.ok(
      replies.every(
        (x) => x.startsWith("graph.microsoft.com/") || x.startsWith("login.microsoftonline.com/"),
      ),
    );
  } finally {
    await db.dispose();
  }
}
await exercise(false);
await exercise(true);
