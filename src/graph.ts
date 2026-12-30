import {
  checkedId,
  checkLocal,
  download,
  fields,
  json,
  publicItem,
  resolveFolder,
  resolveItem,
  rootItem,
  service,
  type Context,
  type DriveItem,
} from "./drive";
import { authStateGetToken, authStatePutToken } from "./auth-state-client";
import { extractPptxText } from "./pptx";
import { encodeGraphPath, normalizeRelativePath, openJson, sealJson, sha256Hex } from "./security";
import type { GraphDriveItem, MicrosoftProfile, TokenRecord } from "./types";

const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";
export const TOKEN_ENDPOINT = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token";
export const microsoftScopes = (env: Env) =>
  [
    "openid",
    "profile",
    "email",
    "offline_access",
    env.ACCESS_MODE === "write"
      ? "https://graph.microsoft.com/Files.ReadWrite"
      : "https://graph.microsoft.com/Files.Read",
    "https://graph.microsoft.com/User.Read",
  ].join(" ");

const TEXT_EXTENSIONS = new Set([
  ".txt",
  ".md",
  ".markdown",
  ".json",
  ".yaml",
  ".yml",
  ".toml",
  ".ini",
  ".cfg",
  ".log",
  ".py",
  ".js",
  ".ts",
  ".tsx",
  ".jsx",
  ".css",
  ".sql",
  ".ps1",
  ".bat",
  ".cmd",
  ".sh",
  ".r",
]);

const MARKDOWN_CONVERSION_EXTENSIONS = new Set([
  ".pdf",
  ".jpeg",
  ".jpg",
  ".png",
  ".webp",
  ".svg",
  ".gif",
  ".bmp",
  ".html",
  ".htm",
  ".xml",
  ".xlsx",
  ".xlsm",
  ".xlsb",
  ".xls",
  ".et",
  ".docx",
  ".ods",
  ".odt",
  ".csv",
  ".numbers",
]);

function extensionOf(name: string): string {
  const index = name.lastIndexOf(".");
  return index >= 0 ? name.slice(index).toLocaleLowerCase("en") : "";
}

export async function storeTokenRecord(
  env: Env,
  userId: string,
  tokenBody: Record<string, unknown>,
): Promise<void> {
  const accessToken = String(tokenBody.access_token ?? "");
  const refreshToken = String(tokenBody.refresh_token ?? "");
  const expiresIn = Number(tokenBody.expires_in ?? 3600);
  if (!accessToken || !refreshToken) {
    throw new Error("Microsoft did not return both access and refresh tokens.");
  }
  const record: TokenRecord = {
    accessToken,
    refreshToken,
    expiresAt: Date.now() + Math.max(60, expiresIn - 30) * 1000,
    scope: String(tokenBody.scope ?? microsoftScopes(env)),
  };
  const sealed = await sealJson(env.COOKIE_ENCRYPTION_KEY, record);
  const result = await authStatePutToken(env, userId, sealed);
  if (!result.ok) {
    throw new Error("Unable to store Microsoft authorization.");
  }
}

export async function getGraphAccessToken(env: Env, userId: string): Promise<string> {
  const stored = await authStateGetToken(env, userId);
  if (!stored.ok || !stored.value) {
    throw new Error("Microsoft authorization is missing. Reconnect the ChatGPT plugin.");
  }
  const record = await openJson<TokenRecord>(env.COOKIE_ENCRYPTION_KEY, stored.value);
  if (record.expiresAt > Date.now() + 120_000) {
    return record.accessToken;
  }

  const response = await fetch(TOKEN_ENDPOINT, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: env.MICROSOFT_CLIENT_ID,
      client_secret: env.MICROSOFT_CLIENT_SECRET,
      grant_type: "refresh_token",
      refresh_token: record.refreshToken,
      scope: microsoftScopes(env),
    }),
  });
  const body = (await response.json()) as Record<string, unknown>;
  if (!response.ok || !body.access_token) {
    throw new Error("Reconnect your Microsoft account.");
  }

  const refreshed: TokenRecord = {
    accessToken: String(body.access_token),
    refreshToken: String(body.refresh_token ?? record.refreshToken),
    expiresAt: Date.now() + Math.max(60, Number(body.expires_in ?? 3600) - 30) * 1000,
    scope: String(body.scope ?? record.scope),
  };
  const sealed = await sealJson(env.COOKIE_ENCRYPTION_KEY, refreshed);
  const result = await authStatePutToken(env, userId, sealed);
  if (!result.ok) {
    throw new Error("Unable to store refreshed Microsoft authorization.");
  }
  return refreshed.accessToken;
}

export async function graphProfileWithToken(accessToken: string): Promise<MicrosoftProfile> {
  const response = await fetch(`${GRAPH_ROOT}/me?$select=id,displayName,mail,userPrincipalName`, {
    headers: { Authorization: `Bearer ${accessToken}` },
  });
  if (!response.ok) {
    throw new Error(`Unable to read Microsoft profile: ${response.status}`);
  }
  return (await response.json()) as MicrosoftProfile;
}

export async function convertBufferToText(
  env: Env,
  item: GraphDriveItem,
  buffer: ArrayBuffer,
): Promise<string> {
  const extension = extensionOf(item.name);
  if (TEXT_EXTENSIONS.has(extension)) {
    return new TextDecoder("utf-8", { fatal: false }).decode(buffer);
  }
  if (extension === ".pptx") {
    return extractPptxText(buffer);
  }
  if (!MARKDOWN_CONVERSION_EXTENSIONS.has(extension)) {
    throw new Error(
      `Unsupported file type '${extension || "unknown"}'. Supported live reading includes PDF, DOCX, XLS/XLSX, CSV, HTML, XML, ODT/ODS, common images, PPTX, and plain-text/code formats.`,
    );
  }

  const result = (await env.AI.toMarkdown({
    name: item.name,
    blob: new Blob([buffer], { type: item.file?.mimeType ?? "application/octet-stream" }),
  })) as { format?: string; data?: string; error?: string };
  if (result.format === "error" || !result.data) {
    throw new Error("Cloudflare could not extract text from this document.");
  }
  return result.data;
}

type Query = { kind: "search"; query: string } | { kind: "list"; folderId: string };
type Page = { value: DriveItem[]; "@odata.nextLink"?: string };
type PageToken = { owner: string; expires: number; operation: string; next: string };
function localNext(next: string, root: DriveItem) {
  const canonical = service + "/drives/" + encodeURIComponent(root.parentReference!.driveId!) + "/";
  if (next.startsWith(canonical)) next = service + "/me/drive/" + next.slice(canonical.length);
  if (!next.startsWith(service + "/me/drive/") || next.length > 8192)
    throw new Error("Unexpected Microsoft pagination response.");
  return next.slice(service.length);
}
export async function page(c: Context, query: Query, limit: number, cursor?: string) {
  const root = await rootItem(c);
  const folder = query.kind === "list" ? await resolveFolder(c, query.folderId) : null;
  const operation = await sha256Hex(JSON.stringify([root.id, query, limit]));
  let path =
    query.kind === "search"
      ? "/me/drive/root/search(q='" +
        encodeURIComponent(query.query.trim().replace(/'/g, "''")).replace(/'/g, "%27") +
        "')"
      : "/me/drive/items/" + checkedId(folder!.id) + "/children";
  path += "?$select=" + fields + "&$top=" + limit;
  if (cursor) {
    const state = await openJson<PageToken>(c.env.COOKIE_ENCRYPTION_KEY, cursor).catch(() => null);
    if (!state || state.owner !== c.userId || state.expires < Date.now() || state.operation !== operation)
      throw new Error("Start a new search or reuse the original page parameters.");
    path = localNext(state.next, root);
  }
  const result = await json<Page>(c, path);
  const items = [];
  const verifiedParents = new Set([root.id]);
  for (const item of result.value) {
    if (
      item.remoteItem ||
      item.deleted ||
      item.package ||
      !item.parentReference?.driveId ||
      item.parentReference.driveId !== root.parentReference?.driveId
    )
      continue;
    if (folder && item.parentReference.id !== folder.id) continue;
    if (!folder && c.env.ONEDRIVE_ROOT !== "/") {
      const parent = item.parentReference.path ?? "";
      let decoded: string;
      try {
        decoded = decodeURIComponent(parent).toLowerCase();
      } catch {
        continue;
      }
      const marker = "/root:/" + c.env.ONEDRIVE_ROOT.toLowerCase();
      const suffix = decoded.replace(/^\/(?:drive|drives\/[^/]+)\//, "/");
      if (suffix !== marker && !suffix.startsWith(marker + "/")) continue;
      // Indexed paths may be stale or ambiguous. Check actual ancestry once per parent.
      const parentId = item.parentReference.id;
      if (!parentId) continue;
      if (!verifiedParents.has(parentId)) {
        try {
          await resolveFolder(c, parentId);
        } catch (error) {
          if (
            error instanceof Error &&
            ["Item is outside the configured folder.", "Item not found or unavailable."].includes(
              error.message,
            )
          )
            continue;
          throw error;
        }
        verifiedParents.add(parentId);
      }
    }
    checkLocal(item, root);
    items.push(publicItem(item));
  }
  const next = result["@odata.nextLink"];
  if (next) localNext(next, root);
  const nextCursor = next
    ? await sealJson(c.env.COOKIE_ENCRYPTION_KEY, {
        owner: c.userId,
        expires: Date.now() + 900000,
        operation,
        next,
      })
    : null;
  return { results: items, nextCursor, hasMore: Boolean(next) };
}

export async function listByPath(c: Context, path: string, folderId?: string) {
  if (folderId && path) throw new Error("Supply either a relative folder path or a folder ID.");
  if (folderId) return folderId;
  const relative = normalizeRelativePath(path);
  if (!relative) return "root";
  const root = await rootItem(c);
  const folder = await json<DriveItem>(
    c,
    "/me/drive/items/" + checkedId(root.id) + ":/" + encodeGraphPath(relative) + "?$select=id",
  );
  return folder.id;
}
export async function readAllowedFile(c: Context, itemId: string, startChar: number, maxChars: number) {
  const item = await resolveItem(c, itemId);
  const bytes = await download(c, item, Math.min(20, Number(c.env.MAX_FILE_MB) || 20) * 1024 * 1024);
  const text = await convertBufferToText(c.env, item, bytes.buffer as ArrayBuffer);
  const start = Math.min(text.length, startChar);
  const end = Math.min(text.length, start + maxChars);
  return {
    ...publicItem(item),
    text: text.slice(start, end),
    startChar: start,
    endChar: end,
    totalChars: text.length,
    nextStartChar: end < text.length ? end : null,
  };
}
