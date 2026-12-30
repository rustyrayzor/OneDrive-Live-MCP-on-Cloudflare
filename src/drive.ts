import { getGraphAccessToken } from "./graph";
import { encodeGraphPath, normalizeRelativePath, sha256Hex } from "./security";
import type { GraphDriveItem } from "./types";

export type Context = { env: Env; userId: string };
export type DriveItem = GraphDriveItem & { [key: string]: any };
export const reads = new Set([
  "onedrive_status",
  "list_onedrive_folder",
  "read_onedrive_file",
  "search_onedrive",
  "get_item_metadata",
  "get_drive_info",
  "download_file",
  "list_versions",
  "list_sharing_links",
  "list_activity",
]);
export const service = "https://graph.microsoft.com/v1.0";
export const fields =
  "id,name,eTag,cTag,size,file,folder,webUrl,lastModifiedDateTime,parentReference,remoteItem,deleted,package,root";
const fail = (message: string): never => {
  throw new Error(message);
};

export function safeName(name: string): string {
  if (
    !name ||
    name !== name.trim() ||
    name.length > 255 ||
    /[\/\\:*?"<>|\x00-\x1F]/.test(name) ||
    /\.$/.test(name) ||
    /^(?:con|prn|aux|nul|com[0-9]|lpt[0-9])(?:\.|$)/i.test(name)
  )
    throw new Error("Provide one valid OneDrive name without a directory path.");
  return name;
}
export function checkedId(id: string) {
  if (!id || id === "." || id === ".." || id.length > 500 || /[\/\\\x00-\x1F]/.test(id))
    throw new Error("Invalid item ID.");
  return encodeURIComponent(id);
}
export function publicItem(item: DriveItem) {
  return {
    id: item.id,
    name: item.name,
    eTag: item.eTag,
    size: item.size,
    webUrl: item.webUrl,
    type: item.folder ? "folder" : "file",
    mimeType: item.file?.mimeType,
    childCount: item.folder?.childCount,
    lastModifiedDateTime: item.lastModifiedDateTime,
  };
}

export async function request(c: Context, path: string, init: RequestInit = {}): Promise<Response> {
  if (!c.userId || !/^\/me(?:[/?]|$)/.test(path) || path.includes("\\"))
    throw new Error("Invalid account request.");
  const url = new URL(service + path);
  if (!url.href.startsWith(service + "/me/") && url.pathname !== "/v1.0/me")
    throw new Error("Invalid Microsoft Graph path.");
  const write = (init.method ?? "GET").toUpperCase() !== "GET";
  if (write && c.env.ACCESS_MODE !== "write") throw new Error("OneDrive is read-only.");
  const headers = new Headers(init.headers);
  headers.set("Authorization", "Bearer " + (await getGraphAccessToken(c.env, c.userId)));
  let response: Response;
  try {
    response = await fetch(url.href, {
      ...init,
      headers,
      redirect: "manual",
      signal: AbortSignal.timeout(30000),
    });
  } catch {
    throw new Error(
      write ? "OneDrive did not confirm the change. Verify before retrying." : "OneDrive did not respond.",
    );
  }
  if (response.ok || (!write && response.status === 302 && url.pathname.endsWith("/content")))
    return response;
  const messages: Record<number, string> = {
    401: "Reconnect your Microsoft account.",
    403: "Microsoft denied access.",
    404: "Item not found or unavailable.",
    409: "A conflicting item exists. Refresh the folder.",
    412: "The item has changed. Refresh its metadata and check the change again.",
    416: "The selected byte range is not available.",
    423: "The item is locked.",
    429: "Microsoft is throttling requests. Try later.",
  };
  throw new Error(messages[response.status] ?? "OneDrive request failed (HTTP " + response.status + ").");
}
export async function json<T = any>(c: Context, path: string, init?: RequestInit): Promise<T> {
  const r = await request(c, path, init);
  if (r.status === 204) return undefined as T;
  try {
    return (await r.json()) as T;
  } catch {
    return fail("Microsoft did not return the expected data.");
  }
}
export function rootPath(env: Env) {
  if (env.ONEDRIVE_ROOT === "/") return "/me/drive/root";
  const parts = normalizeRelativePath(env.ONEDRIVE_ROOT || "");
  if (!parts || parts.startsWith("REPLACE_WITH_")) throw new Error("A OneDrive folder must be configured.");
  return "/me/drive/root:/" + encodeGraphPath(parts);
}
const roots = new WeakMap<Context, Promise<DriveItem>>();
export function rootItem(c: Context): Promise<DriveItem> {
  let result = roots.get(c);
  if (!result) {
    result = json<DriveItem>(c, rootPath(c.env) + "?$select=" + fields).then((root) => {
      if (c.env.ROOT_ID && root.id !== c.env.ROOT_ID)
        throw new Error("The selected folder changed. Reconnect your account.");
      if (!root.folder || !root.id || root.remoteItem || root.deleted || !root.parentReference?.driveId)
        throw new Error("Unable to verify the configured OneDrive folder.");
      return root;
    });
    roots.set(c, result);
  }
  return result;
}
export function checkLocal(item: DriveItem, root: DriveItem) {
  if (
    !item?.id ||
    item.remoteItem ||
    item.deleted ||
    item.package ||
    !item.parentReference?.driveId ||
    item.parentReference.driveId !== root.parentReference?.driveId
  )
    throw new Error("The item is outside your OneDrive, unavailable, or a shortcut.");
}
export async function resolveItem(c: Context, id: string): Promise<DriveItem> {
  const root = await rootItem(c);
  if (id === "root" || id === root.id) return root;
  const get = (key: string) => json<DriveItem>(c, "/me/drive/items/" + checkedId(key) + "?$select=" + fields);
  const item = await get(id);
  checkLocal(item, root);
  if (item.id !== id) throw new Error("Item identity mismatch.");
  if (c.env.ONEDRIVE_ROOT === "/") return item;
  let parent = item.parentReference?.id;
  const seen = new Set([id]);
  for (let depth = 0; parent && depth < 48; depth++) {
    if (parent === root.id) return item;
    if (seen.has(parent)) break;
    seen.add(parent);
    const next = await get(parent);
    checkLocal(next, root);
    if (next.id !== parent || !next.folder) break;
    parent = next.parentReference?.id;
  }
  throw new Error("Item is outside the configured folder.");
}
export async function resolveFolder(c: Context, id: string) {
  const item = await resolveItem(c, id);
  if (!item.folder) throw new Error("Select a folder.");
  return item;
}
export async function assertMutable(c: Context, id: string, expectedETag: string) {
  const item = await resolveItem(c, id);
  if (item.id === (await rootItem(c)).id || item.root) throw new Error("The configured root is protected.");
  if (!expectedETag || expectedETag.trim() === "*" || expectedETag !== item.eTag)
    throw new Error("The eTag does not match. Read the current metadata again.");
  return item;
}

export async function download(
  c: Context,
  item: DriveItem,
  maxBytes: number,
  range?: { start: number; end: number },
) {
  if (!item.file || item.folder) throw new Error("Select a file.");
  if (!range && (item.size ?? 0) > maxBytes) throw new Error("Use a smaller file or download it in chunks.");
  if (range && (range.start < 0 || range.end < range.start || range.end - range.start + 1 > maxBytes))
    throw new Error("Invalid download range.");
  const headers = new Headers();
  if (item.eTag) headers.set("If-Match", item.eTag);
  if (range) headers.set("Range", "bytes=" + range.start + "-" + range.end);
  let r = await request(c, "/me/drive/items/" + checkedId(item.id) + "/content", { headers });
  for (let i = 0; i < 3 && [301, 302, 303, 307, 308].includes(r.status); i++) {
    const target = new URL(r.headers.get("location") || "", "https://invalid.example");
    if (
      target.protocol !== "https:" ||
      target.username ||
      target.password ||
      target.port ||
      !/(?:^|\.)(?:1drv\.com|1drv\.ms|live\.com|onedrive\.com|sharepoint\.com|sharepointonline\.com|files\.microsoft\.com|blob\.core\.windows\.net)$/i.test(
        target.hostname,
      )
    )
      throw new Error("Unexpected OneDrive download location.");
    try {
      r = await fetch(target.href, {
        redirect: "manual",
        headers: range ? { Range: headers.get("Range")! } : {},
        signal: AbortSignal.timeout(30000),
      });
    } catch {
      throw new Error("The file could not be downloaded.");
    }
  }
  if (
    !r.ok ||
    (range &&
      (r.status !== 206 || !r.headers.get("content-range")?.startsWith("bytes " + range.start + "-")) &&
      !(r.status === 200 && range.start === 0 && (item.size ?? Infinity) <= range.end + 1))
  )
    throw new Error("Microsoft did not return the requested content range.");
  const reader = r.body?.getReader();
  if (!reader) return new Uint8Array();
  const pieces: Uint8Array[] = [];
  let size = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.byteLength;
    if (size > maxBytes) {
      await reader.cancel();
      throw new Error("Download exceeds the configured size limit.");
    }
    pieces.push(value);
  }
  const out = new Uint8Array(size);
  let at = 0;
  for (const piece of pieces) {
    out.set(piece, at);
    at += piece.length;
  }
  return out;
}
// A successful transfer can return only a subset of the item's metadata. Read the
// scoped item back independently before acknowledging either upload method.
export async function verifyUpload(
  c: Context,
  receipt: DriveItem,
  destination: DriveItem,
  name: string,
  size: number,
): Promise<DriveItem> {
  const replacing = Boolean(destination.file);
  const parentId = replacing ? destination.parentReference?.id : destination.id;
  const unverified =
    "OneDrive may have saved the file. Could not verify the upload. Check the destination before retrying.";
  if (
    !parentId ||
    !receipt?.id ||
    (replacing && receipt.id !== destination.id) ||
    (receipt.parentReference?.id && receipt.parentReference.id !== parentId) ||
    (receipt.size !== undefined && receipt.size !== size)
  )
    throw new Error(unverified);
  let current: DriveItem;
  try {
    current = await resolveItem(c, receipt.id);
  } catch {
    throw new Error(unverified);
  }
  if (
    !current.file ||
    current.folder ||
    current.parentReference?.id !== parentId ||
    current.name?.normalize("NFC") !== name.normalize("NFC") ||
    current.size !== size ||
    !current.eTag ||
    (receipt.eTag && current.eTag !== receipt.eTag)
  )
    throw new Error(unverified);
  return current;
}
export async function overwrite(c: Context, item: DriveItem, bytes: Uint8Array, mime: string) {
  const current = await assertMutable(c, item.id, item.eTag ?? "");
  if (!current.file || !current.parentReference?.id)
    throw new Error("Select a file with a verified parent folder.");
  const saved = await json<DriveItem>(c, "/me/drive/items/" + checkedId(current.id) + "/content", {
    method: "PUT",
    headers: { "If-Match": current.eTag!, "Content-Type": mime },
    body: bytes as BodyInit,
  });
  return verifyUpload(c, saved, current, current.name, bytes.length);
}
export async function createFile(
  c: Context,
  folder: DriveItem,
  name: string,
  bytes: Uint8Array,
  mime: string,
) {
  const verified = await resolveFolder(c, folder.id);
  const saved = await json<DriveItem>(
    c,
    "/me/drive/items/" +
      checkedId(verified.id) +
      ":/" +
      encodeURIComponent(safeName(name)) +
      ":/content?@microsoft.graph.conflictBehavior=fail",
    { method: "PUT", headers: { "Content-Type": mime, "If-None-Match": "*" }, body: bytes as BodyInit },
  );
  return verifyUpload(c, saved, verified, name, bytes.length);
}

async function activityPrefix(c: Context) {
  return "activity:v1:" + (await sha256Hex(c.userId)) + ":";
}
async function record(c: Context, name: string, success: boolean) {
  if (!c.userId) return;
  const at = Date.now();
  const key = (await activityPrefix(c)) + (9999999999999 - at) + "-" + crypto.randomUUID();
  await c.env.OAUTH_KV.put(key, JSON.stringify({ at: new Date(at).toISOString(), name, success }), {
    expirationTtl: 2592000,
  });
}
export async function listActivity(c: Context, limit: number) {
  const rows = await c.env.OAUTH_KV.list({ prefix: await activityPrefix(c), limit });
  const events = await Promise.all(rows.keys.map((k) => c.env.OAUTH_KV.get(k.name, "json")));
  return { retentionDays: 30, events: events.filter(Boolean) };
}
export async function runTool(c: Context, name: string, task: () => Promise<unknown>): Promise<any> {
  let success = false;
  try {
    if (!c.userId) throw new Error("Connect a Microsoft account.");
    if (!reads.has(name) && c.env.ACCESS_MODE !== "write") throw new Error("OneDrive is read-only.");
    const text = JSON.stringify(await task());
    success = true;
    return { content: [{ type: "text", text }] };
  } catch (error) {
    const detail = error instanceof Error ? error.message : "";
    const message =
      !detail || /https?:|bearer|token|secret|authorization|stack|\n/i.test(detail) || detail.length > 260
        ? "OneDrive could not complete the request. Verify the item or reconnect."
        : detail;
    return { isError: true, content: [{ type: "text", text: message }] };
  } finally {
    try {
      await record(c, name, success);
    } catch {
      console.warn("Activity log unavailable", name);
    }
  }
}
