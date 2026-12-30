import { rootPath, safeName } from "./drive";
import { normalizeRelativePath } from "./security";
type Choice = { mode: "read" | "write"; root: string };
export function connectionChoice(form: FormData, maximum: string, whole = false): Choice | null {
  const mode = form.get("mode");
  if (mode !== "read" && (mode !== "write" || maximum !== "write")) return null;
  if (form.get("location") === "drive") return whole ? { mode, root: "/" } : null;
  if (form.get("location") !== "folder") return null;
  const value = form.get("folder");
  if (typeof value !== "string" || !value.trim() || value.length > 800) return null;
  try {
    const root = normalizeRelativePath(value);
    if (!root) return null;
    root.split("/").forEach(safeName);
    return { mode, root };
  } catch {
    return null;
  }
}
import type { OAuthHelpers } from "@cloudflare/workers-oauth-provider";
import { Hono } from "hono";
import { graphProfileWithToken, microsoftScopes, storeTokenRecord, TOKEN_ENDPOINT } from "./graph";
import {
  classifyAuthorizeCsrf,
  clearCookie,
  consumeApproval,
  consumeMicrosoftState,
  createApproval,
  htmlEscape,
  requestColo,
  secureCookie,
  storeMicrosoftState,
} from "./security";

const AUTHORIZE_ENDPOINT = "https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize";

type Bindings = Env & { OAUTH_PROVIDER: OAuthHelpers };
const app = new Hono<{ Bindings: Bindings }>();

function renderConsentPage(
  clientName: string,
  approvalId: string,
  csrfToken: string,
  scriptNonce: string,
  connectorName: string,
  canWrite: boolean,
  whole: boolean,
  target: string,
  defaultFolder: string,
): Response {
  const html = `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Authorize ${htmlEscape(connectorName)}</title>
  <style>
    *{box-sizing:border-box}body{background:#f2f6fa;color:#132d42;font:16px/1.5 system-ui,sans-serif;margin:0;padding:5vh 1rem}
    .card{max-width:560px;margin:auto;background:white;border:1px solid #d5e0ea;border-radius:18px;padding:clamp(20px,5vw,36px);box-shadow:0 14px 44px #1937550c}
    h1{font-size:1.55rem;letter-spacing:-.04em;margin:0 0 10px}
    p{margin:6px 0 15px}label{display:block;margin:10px 0}fieldset{border:0;padding:0;margin:18px 0}legend{font-weight:700;padding:0}
    input{accent-color:#005ea3}input[type=text]{display:block;font:inherit;width:100%;border-radius:7px;border:1px solid #8097aa;padding:9px 12px}
    .muted{color:#466075;font-size:.88rem}button{font:inherit;font-weight:650;border:0;border-radius:8px;background:#075d98;color:white;width:100%;padding:12px;cursor:pointer}button:disabled{opacity:.65}
  </style>
</head>
<body>
  <div class="card">
    <h1>${htmlEscape(connectorName)}</h1>
    <p>Connect a personal Microsoft account to <strong>${htmlEscape(clientName)}</strong>.</p>
    <p class="muted">You will return to ${htmlEscape(target)}. Only continue if you started this connection. Agents using the same gateway identity share this access.</p>
    <form id="consent-form" method="post" action="/authorize" accept-charset="utf-8">
      <input type="hidden" name="approval_id" value="${htmlEscape(approvalId)}">
      <input type="hidden" name="csrf_token" value="${htmlEscape(csrfToken)}">
      <fieldset><legend>Choose access</legend>
        <label><input type="radio" name="mode" value="read" checked> Read files and download copies</label>
        ${canWrite ? '<label><input type="radio" name="mode" value="write"> Also create, edit, move, share, restore and recycle files</label>' : ""}
      </fieldset>
      <fieldset><legend>Choose a location</legend>
        <label><input type="radio" name="location" value="folder" checked> One existing folder and its contents</label>
        <input type="text" name="folder" aria-label="OneDrive folder path" maxlength="800" value="${htmlEscape(defaultFolder)}" placeholder="Documents/Project">
        ${whole ? '<label><input type="radio" name="location" value="drive"> My whole personal OneDrive</label>' : ""}
      </fieldset>
      <p class="muted">Microsoft grants account-wide file access. This connector enforces the folder choice. Cloudflare processes requested documents and stores encrypted authorization data. Activity history retains tool names, dates and outcomes for 30 days.</p>
      <button class="approve" id="continue-btn" type="submit">Continue to Microsoft</button>
    </form>
    <p class="muted" id="status" hidden aria-live="polite"></p>
  </div>
  <script nonce="${htmlEscape(scriptNonce)}">
    (function () {
      var form = document.getElementById("consent-form");
      var button = document.getElementById("continue-btn");
      var status = document.getElementById("status");
      if (!form || !button || !status) return;
      form.addEventListener("submit", function () {
        // Native form navigation only. No preventDefault, no fetch/XHR.
        // Disable after the browser has accepted the submit event so the POST is not cancelled.
        button.textContent = "Opening Microsoft...";
        status.hidden = false;
        status.textContent = "Opening Microsoft... please wait and do not click again.";
        setTimeout(function () {
          button.disabled = true;
        }, 0);
      });
    })();
  </script>
</body>
</html>`;
  return new Response(html, {
    headers: {
      "Content-Type": "text/html; charset=utf-8",
      "Content-Security-Policy": `default-src 'none'; style-src 'unsafe-inline'; script-src 'nonce-${scriptNonce}'; object-src 'none'; frame-ancestors 'none'; base-uri 'none'`,
      "X-Frame-Options": "DENY",
      "Referrer-Policy": "same-origin",
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
    },
  });
}

function logAuth(event: string, fields: Record<string, unknown>) {
  console.log(JSON.stringify({ event, ...fields }));
}

app.get("/", (c: any) =>
  c.json({
    name: c.env.CONNECTOR_NAME || "OneDrive Live MCP",
    mcp: "/mcp",
    authorization: "/authorize",
    userChoosesAccess: true,
    snapshotRequired: false,
  }),
);

app.get("/authorize", async (c: any) => {
  const oauthRequest = await c.env.OAUTH_PROVIDER.parseAuthRequest(c.req.raw);
  if (!oauthRequest.clientId) return c.text("Invalid OAuth client request", 400);

  if (
    !c.env.MCP_REDIRECT_URIS.split(",").includes(oauthRequest.redirectUri) ||
    !oauthRequest.codeChallenge ||
    oauthRequest.codeChallengeMethod !== "S256"
  )
    return c.text("An approved redirect and S256 PKCE are required.", 400);
  const client = await c.env.OAUTH_PROVIDER.lookupClient(oauthRequest.clientId);
  const { approvalId, csrfToken } = await createApproval(c.env, oauthRequest);
  const scriptNonce = crypto.randomUUID().replace(/-/g, "");
  logAuth("authorize_get_stored_approval", {
    method: "GET",
    path: "/authorize",
    stage: "approval_stored",
    found: true,
    expired: false,
    colo: requestColo(c.req.raw),
  });
  const response = renderConsentPage(
    client?.clientName ?? "MCP client",
    approvalId,
    csrfToken,
    scriptNonce,
    c.env.CONNECTOR_NAME || "OneDrive Live MCP",
    c.env.ACCESS_MODE === "write",
    c.env.ALLOW_WHOLE_DRIVE === "true",
    new URL(oauthRequest.redirectUri).host,
    c.env.ONEDRIVE_ROOT || "Documents",
  );
  response.headers.append("Set-Cookie", secureCookie("__Host-MCP-CSRF", csrfToken, 600));
  return response;
});

app.post("/authorize", async (c: any) => {
  const colo = requestColo(c.req.raw);
  logAuth("authorize_post_received", {
    method: "POST",
    path: "/authorize",
    stage: "post_received",
    colo,
  });

  let form: FormData;
  try {
    form = await c.req.raw.formData();
  } catch {
    logAuth("authorize_post_form_parse_failed", {
      method: "POST",
      path: "/authorize",
      stage: "form_parse_failed",
      colo,
      success: false,
    });
    return c.text("Invalid authorization form", 400);
  }

  const approvalId = form.get("approval_id");
  const csrf = form.get("csrf_token");
  if (typeof approvalId !== "string" || typeof csrf !== "string") {
    logAuth("authorize_post_invalid_form", {
      method: "POST",
      path: "/authorize",
      stage: "invalid_form",
      approvalIdPresent: typeof approvalId === "string",
      csrfFieldPresent: typeof csrf === "string",
      colo,
    });
    return c.text("Invalid authorization form", 400);
  }
  const csrfMeta = classifyAuthorizeCsrf(c.req.raw, csrf);
  if (!csrfMeta.accepted) {
    logAuth("authorize_post_csrf_failed", { ...csrfMeta, colo, stage: "csrf_failed", success: false });
    return c.text("CSRF validation failed", 400);
  }

  let approval;
  try {
    approval = await consumeApproval(c.env, approvalId);
  } catch {
    logAuth("authorize_post_authstate_failed", {
      method: "POST",
      path: "/authorize",
      stage: "authstate_consume_failed",
      authStateOp: "consume_approval",
      colo,
      success: false,
    });
    return c.text("Authorization storage temporarily unavailable", 503);
  }
  if (!approval.request?.clientId) {
    logAuth("authorize_post_approval_failed", {
      ...csrfMeta,
      colo,
      stage: approval.stage,
      authStateOp: "consume_approval",
      found: approval.found,
      expired: approval.expired,
      success: false,
    });
    return c.text("Authorization request expired", 400);
  }

  if (!c.env.MICROSOFT_CLIENT_ID || !c.env.MICROSOFT_CLIENT_SECRET || !c.env.COOKIE_ENCRYPTION_KEY)
    return c.text(
      "Microsoft sign-in is awaiting the service app registration. Please reconnect after setup.",
      503,
    );
  const choice = connectionChoice(form, c.env.ACCESS_MODE, c.env.ALLOW_WHOLE_DRIVE === "true");
  if (!choice)
    return c.text(
      "Choose a valid access level and an existing folder path or the whole drive. Restart the connection.",
      400,
    );
  let state: string;
  let cookie: string;
  try {
    ({ state, cookie } = await storeMicrosoftState(c.env, Object.assign(approval.request, { choice })));
  } catch {
    logAuth("authorize_post_ms_state_failed", {
      method: "POST",
      path: "/authorize",
      stage: "ms_state_store_failed",
      authStateOp: "put_ms_state",
      colo,
      success: false,
    });
    return c.text("Unable to start Microsoft authorization", 503);
  }

  const callback = new URL("/callback", c.req.url).href;
  const upstream = new URL(AUTHORIZE_ENDPOINT);
  upstream.searchParams.set("client_id", c.env.MICROSOFT_CLIENT_ID);
  upstream.searchParams.set("response_type", "code");
  upstream.searchParams.set("redirect_uri", callback);
  upstream.searchParams.set("response_mode", "query");
  upstream.searchParams.set("scope", microsoftScopes({ ...c.env, ACCESS_MODE: choice.mode }));
  upstream.searchParams.set("state", state);
  upstream.searchParams.set("prompt", "select_account");

  logAuth("authorize_post_redirecting", {
    method: "POST",
    path: "/authorize",
    stage: "redirect_to_microsoft",
    authStateOp: "put_ms_state",
    found: true,
    expired: false,
    success: true,
    responseStatus: 302,
    redirectHostCategory: "login.microsoftonline.com",
    colo,
  });

  const headers = new Headers({ Location: upstream.href });
  headers.append("Set-Cookie", clearCookie("__Host-MCP-CSRF"));
  headers.append("Set-Cookie", cookie);
  return new Response(null, { status: 302, headers });
});

app.get("/callback", async (c: any) => {
  const url = new URL(c.req.url);
  const colo = requestColo(c.req.raw);
  const upstreamError = url.searchParams.get("error");
  if (upstreamError) {
    logAuth("callback_microsoft_error", {
      method: "GET",
      path: "/callback",
      stage: "microsoft_error",
      success: false,
      colo,
    });
    return c.text("Microsoft sign-in was cancelled or failed. Start a new connection.", 400);
  }

  const code = url.searchParams.get("code");
  if (!code) {
    logAuth("callback_missing_code", {
      method: "GET",
      path: "/callback",
      stage: "code_missing",
      success: false,
      colo,
    });
    return c.text("Microsoft did not return an authorization code", 400);
  }

  const oauth = await consumeMicrosoftState(c.req.raw, c.env);
  if (!oauth.request?.clientId) {
    logAuth("callback_state_failed", {
      method: "GET",
      path: "/callback",
      stage: oauth.stage,
      found: oauth.found,
      expired: oauth.expired,
      cookieValid: oauth.cookieValid,
      success: false,
      colo,
    });
    return c.text("OAuth state is invalid or expired", 400);
  }

  const callback = new URL("/callback", c.req.url).href;
  const { choice, ...approved } = oauth.request as typeof oauth.request & { choice: Choice };
  if (
    !choice ||
    (choice.root === "/" && c.env.ALLOW_WHOLE_DRIVE !== "true") ||
    (choice.mode === "write" && c.env.ACCESS_MODE !== "write") ||
    !c.env.MCP_REDIRECT_URIS.split(",").includes(approved.redirectUri)
  )
    return c.text("Restart the connection to confirm access.", 400);
  const grantEnv: Env = { ...c.env, ACCESS_MODE: choice.mode, ONEDRIVE_ROOT: choice.root };
  const tokenResponse = await fetch(TOKEN_ENDPOINT, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: c.env.MICROSOFT_CLIENT_ID,
      client_secret: c.env.MICROSOFT_CLIENT_SECRET,
      code,
      redirect_uri: callback,
      grant_type: "authorization_code",
      scope: microsoftScopes(grantEnv),
    }),
  });
  const tokenBody = (await tokenResponse.json()) as Record<string, unknown>;
  if (!tokenResponse.ok || !tokenBody.access_token) {
    logAuth("callback_token_exchange_failed", {
      method: "GET",
      path: "/callback",
      stage: "token_exchange_failed",
      success: false,
      colo,
    });
    return c.text("Microsoft could not confirm this sign-in. Start a new connection.", 500);
  }

  const accessToken = String(tokenBody.access_token);
  const profile = await graphProfileWithToken(accessToken);
  if (!profile.id) return c.text("A personal OneDrive profile is required.", 403);
  const selected = await fetch(
    "https://graph.microsoft.com/v1.0" + rootPath(grantEnv) + "?$select=id,folder,remoteItem,parentReference",
    {
      headers: { Authorization: "Bearer " + accessToken },
      redirect: "manual",
    },
  );
  if (!selected.ok)
    return c.text(
      "Unable to open your selected OneDrive location. Restart and select an existing folder.",
      400,
    );
  const item = await selected.json<{
    id: string;
    folder?: object;
    remoteItem?: object;
    parentReference?: { driveId?: string };
  }>();
  if (!item.folder || item.remoteItem || !item.parentReference?.driveId || !item.id)
    return c.text("Select a folder in your own OneDrive.", 400);
  // Separate account, permissions and root for every consent, including reconnects.
  const grantId = crypto.randomUUID();
  await storeTokenRecord(grantEnv, grantId, tokenBody);
  const { redirectTo } = await c.env.OAUTH_PROVIDER.completeAuthorization({
    request: approved,
    userId: grantId,
    metadata: { label: profile.displayName || "OneDrive Personal" },
    scope: approved.scope,
    props: { userId: grantId, root: choice.root, rootId: item.id, mode: choice.mode },
  });

  logAuth("callback_complete", {
    method: "GET",
    path: "/callback",
    stage: "complete_authorization",
    found: true,
    expired: false,
    success: true,
    colo,
  });

  const headers = new Headers({ Location: redirectTo });
  headers.append("Set-Cookie", clearCookie("__Host-MS-OAUTH-STATE"));
  return new Response(null, { status: 302, headers });
});

app.get("/health", (c: any) =>
  c.json({
    ok: true,
    mcp: "/mcp",
    version: "1.0.0",
    signInConfigured: Boolean(
      c.env.MICROSOFT_CLIENT_ID && c.env.MICROSOFT_CLIENT_SECRET && c.env.COOKIE_ENCRYPTION_KEY,
    ),
  }),
);

export { app as MicrosoftAuthHandler };
