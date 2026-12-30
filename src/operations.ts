import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import {
  assertMutable,
  checkedId,
  createFile,
  download,
  json,
  overwrite,
  publicItem,
  request,
  resolveFolder,
  resolveItem,
  runTool,
  safeName,
  verifyUpload,
  type Context,
  type DriveItem,
} from "./drive";
import { openJson, sealJson } from "./security";

const read = { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: true };
const write = { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: true };
const id = z
  .string()
  .min(1)
  .max(500)
  .refine((s) => s !== "." && s !== ".." && !/[\\/\x00-\x1f]/.test(s));
const eTag = z
  .string()
  .min(1)
  .max(512)
  .refine((s) => s.trim() !== "*" && !/[\r\n]/.test(s));
const confirmed = z
  .literal(true)
  .describe("Only after explicit user approval for this action and its exact target.");
const mutation = {
  itemId: id,
  expectedETag: eTag.describe("Current eTag from get_item_metadata."),
  confirmed,
};
const name = z.string().min(1).max(255);
const cursor = z.string().min(1).max(32768).optional();
const itemPath = (item: DriveItem) => `/me/drive/items/${checkedId(item.id)}`;

function change(method: string, tag?: string, payload?: unknown): RequestInit {
  return {
    method,
    headers: { "Content-Type": "application/json", ...(tag ? { "If-Match": tag } : {}) },
    body: payload === undefined ? undefined : JSON.stringify(payload),
  };
}

function fileOnly(item: DriveItem) {
  if (item.folder || !item.file) throw new Error("Select a file, not a folder or shortcut.");
}

async function result<T>(response: Response): Promise<T> {
  try {
    if (response.ok) return (await response.json()) as T;
  } catch {
    /* Do not expose Microsoft error text, links or tokens. */
  }
  throw new Error("Unexpected response from OneDrive. Verify the item before retrying.");
}

function encode(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 8192) binary += String.fromCharCode(...bytes.subarray(i, i + 8192));
  return btoa(binary);
}

function decode(data: string, encoding: "base64" | "utf8") {
  if (encoding === "utf8") return new TextEncoder().encode(data);
  try {
    const binary = atob(data);
    if (btoa(binary) === data) return Uint8Array.from(binary, (c) => c.charCodeAt(0));
  } catch {
    /* Invalid base64. */
  }
  throw new Error("Use standard padded base64 without whitespace or a data URL prefix.");
}

// Bind Graph continuations to the active user and scoped item. Never follow an arbitrary nextLink.
async function page<T>(c: Context, item: DriveItem, kind: "versions" | "permissions", token?: string) {
  const path = `${itemPath(item)}/${kind}`;
  const key = c.env.COOKIE_ENCRYPTION_KEY;
  const binding = JSON.stringify([kind, c.userId, c.env.ONEDRIVE_ROOT, item.id]);
  let query = "";
  if (token) {
    const page = await openJson<{ binding: string; skip: string; expires: number }>(key, token).catch(
      () => null,
    );
    if (page?.binding !== binding || !page.skip || !(page.expires > Date.now()))
      throw new Error("Invalid or expired cursor. Restart the listing.");
    query = `?$skiptoken=${encodeURIComponent(page.skip)}`;
  }
  const data = await json<{ value: T[]; "@odata.nextLink"?: string }>(c, path + query);
  let nextCursor: string | undefined;
  if (data["@odata.nextLink"]) {
    try {
      const params = new URL(data["@odata.nextLink"]).searchParams;
      const skip = params.get("$skiptoken") ?? params.get("$skipToken");
      if (skip) nextCursor = await sealJson(key, { binding, skip, expires: Date.now() + 900_000 });
    } catch {
      /* Signal an incomplete page, never return the URL. */
    }
  }
  return { values: data.value, nextCursor, hasMore: Boolean(data["@odata.nextLink"]) };
}

interface Permission {
  id: string;
  link?: { type?: string; scope?: string; webUrl?: string };
  inheritedFrom?: object | null;
  expirationDateTime?: string;
  roles?: string[];
  error?: unknown;
  invitation?: { email?: string };
  grantedToV2?: { user?: { email?: string } };
}

function linkInfo(permission: Permission, includeUrl: boolean) {
  return {
    permissionId: permission.id,
    scope: permission.link?.scope,
    type: permission.link?.type,
    expires: permission.expirationDateTime ?? null,
    ...(includeUrl && permission.link?.webUrl ? { webUrl: permission.link.webUrl } : {}),
  };
}

// Microsoft requires sequential fragments and 320 KiB alignment except on the final fragment.
const UNIT = 320 * 1024;
const MAX_PART = UNIT * 3;
const uploadInput = {
  parentId: id.optional().describe("Destination folder for a new file. Defaults to root."),
  name: name.optional().describe("Required for new files. Existing names fail on conflict."),
  overwriteItemId: id.optional().describe("Replace this existing file instead of creating a new file."),
  expectedETag: eTag.optional().describe("Required only for replacement."),
  encoding: z.enum(["base64", "utf8"]).default("base64"),
  data: z
    .string()
    .max((MAX_PART * 4) / 3)
    .describe("One chunk, at most 983040 decoded bytes."),
  totalBytes: z.number().int().nonnegative().optional(),
  offset: z.number().int().nonnegative().default(0),
  uploadReceipt: z.string().min(1).max(24576).optional(),
  confirmed,
};
type Upload = z.infer<z.ZodObject<typeof uploadInput>>;
interface UploadState {
  kind: "onedrive-upload";
  userId: string;
  root: string;
  target: string;
  offset: number;
  expires: number;
  url: string;
}

function uploadEndpoint(raw: string): string {
  try {
    const url = new URL(raw);
    if (
      url.protocol === "https:" &&
      !url.username &&
      !url.password &&
      !url.port &&
      !url.hash &&
      (url.hostname.endsWith(".up.1drv.com") ||
        url.hostname.endsWith(".up.onedrive.com") ||
        url.hostname.endsWith(".up.1drv.ms") ||
        url.hostname.endsWith(".up.live.com"))
    )
      return url.href;
  } catch {
    /* Fail closed. */
  }
  throw new Error("Microsoft returned an unsupported upload endpoint.");
}

function expiration(value: string) {
  const time = Date.parse(value);
  if (!Number.isFinite(time) || time <= Date.now())
    throw new Error("Upload session expired. Start a new upload.");
  return time;
}

type UploadProgress = { nextExpectedRanges: string[]; expirationDateTime: string };
async function remainingOffset(response: Response, total: number) {
  const progress = await result<UploadProgress>(response);
  const ranges = progress?.nextExpectedRanges;
  // Only a single missing suffix is consistent with this client's sequential transfers.
  if (!Array.isArray(ranges) || ranges.length !== 1 || typeof ranges[0] !== "string") return null;
  const match = /^(\d+)-(\d*)$/.exec(ranges[0]);
  if (!match || (match[2] && Number(match[2]) !== total - 1)) return null;
  return { offset: Number(match[1]), expires: expiration(progress.expirationDateTime) };
}

async function recoverProgress(endpoint: string, total: number, offset: number, next: number) {
  // Never replay a PUT after a lost response. Ask the preauthenticated session for status once.
  const response = await fetch(endpoint, {
    method: "GET",
    redirect: "manual",
    signal: AbortSignal.timeout(10_000),
  }).catch(() => null);
  if (response?.status === 404)
    throw new Error("Upload session no longer available. Check the destination before restarting.");
  const progress = response?.status === 200 ? await remainingOffset(response, total).catch(() => null) : null;
  if (!progress || (progress.offset !== offset && progress.offset !== next)) {
    throw new Error("Could not confirm a sequential upload offset. Check the destination before restarting.");
  }
  return progress;
}

async function upload(c: Context, args: Upload) {
  const { overwriteItemId, expectedETag, offset, uploadReceipt } = args;
  if (
    overwriteItemId
      ? !expectedETag || args.name !== undefined || args.parentId !== undefined
      : !args.name || expectedETag !== undefined
  ) {
    throw new Error(
      "Use name and optional parentId to create, or overwriteItemId and expectedETag to replace.",
    );
  }
  const bytes = decode(args.data, args.encoding);
  const total = args.totalBytes ?? bytes.length;
  const next = offset + bytes.length;
  if (
    bytes.length > MAX_PART ||
    next > total ||
    (offset > 0 && !uploadReceipt) ||
    (total > 0 && !bytes.length) ||
    (next < total && bytes.length % UNIT)
  ) {
    throw new Error(
      "Invalid chunk. Use the returned offset and receipt, fixed totalBytes, and 327680-byte multiples except for the final part.",
    );
  }
  const item = overwriteItemId
    ? await assertMutable(c, overwriteItemId, expectedETag!)
    : await resolveFolder(c, args.parentId ?? "root");
  if (overwriteItemId) {
    fileOnly(item);
    if (!item.parentReference?.id) throw new Error("Select a file with a verified parent folder.");
  }
  const filename = overwriteItemId ? item.name : safeName(args.name!);
  if (!uploadReceipt && total === bytes.length) {
    const mime = args.encoding === "utf8" ? "text/plain; charset=utf-8" : "application/octet-stream";
    const saved = overwriteItemId
      ? await overwrite(c, item, bytes, mime)
      : await createFile(c, item, filename, bytes, mime);
    return { complete: true, item: publicItem(saved) };
  }

  const target = JSON.stringify([item.id, filename, expectedETag, total, args.encoding, !!overwriteItemId]);
  const state = { kind: "onedrive-upload", userId: c.userId, root: c.env.ONEDRIVE_ROOT, target } as const;
  let endpoint: string;
  if (uploadReceipt) {
    const session = await openJson<UploadState>(c.env.COOKIE_ENCRYPTION_KEY, uploadReceipt).catch(() => null);
    if (
      !session ||
      session.kind !== state.kind ||
      session.userId !== state.userId ||
      session.root !== state.root ||
      session.target !== target ||
      session.offset !== offset ||
      !(session.expires > Date.now())
    ) {
      throw new Error("Upload receipt expired or does not match this file, user or offset.");
    }
    endpoint = uploadEndpoint(session.url);
  } else {
    const base = overwriteItemId ? itemPath(item) : `${itemPath(item)}:/${encodeURIComponent(filename)}:`;
    const session = await json<{ uploadUrl: string; expirationDateTime: string }>(
      c,
      `${base}/createUploadSession`,
      change("POST", expectedETag, {
        item: {
          name: filename,
          fileSize: total,
          "@microsoft.graph.conflictBehavior": overwriteItemId ? "replace" : "fail",
        },
      }),
    );
    expiration(session.expirationDateTime);
    endpoint = uploadEndpoint(session.uploadUrl);
  }

  // The upload URL is itself a credential. Send no Graph token or redirects.
  const response = await fetch(endpoint, {
    method: "PUT",
    redirect: "manual",
    signal: AbortSignal.timeout(30_000),
    headers: {
      "Content-Range": `bytes ${offset}-${next - 1}/${total}`,
      "Content-Type": "application/octet-stream",
    },
    body: bytes,
  }).catch(() => null);
  if (response?.status === 409 || response?.status === 412)
    throw new Error("File conflict. Refresh metadata before retrying.");
  if (next < total && (!response || [202, 408, 416].includes(response.status) || response.status >= 500)) {
    const reported =
      response?.status === 202 ? await remainingOffset(response, total).catch(() => null) : null;
    const progress =
      reported?.offset === next ? reported : await recoverProgress(endpoint, total, offset, next);
    const { offset: resumeAt, expires } = progress;
    return {
      complete: false,
      offset: resumeAt,
      totalBytes: total,
      expires: new Date(expires).toISOString(),
      retryChunk: resumeAt === offset,
      uploadReceipt: await sealJson(c.env.COOKIE_ENCRYPTION_KEY, {
        ...state,
        offset: resumeAt,
        expires,
        url: endpoint,
      }),
    };
  }
  // The final PUT may already have committed even if its reply never reached us.
  if (!response || ![200, 201].includes(response.status) || next !== total) {
    throw new Error("Upload result unconfirmed. Check the destination before retrying.");
  }
  const receipt = await result<DriveItem>(response);
  const saved = await verifyUpload(c, receipt, item, filename, total);
  return { complete: true, item: publicItem(saved) };
}

export function registerOperations(server: McpServer, context: () => Context, includeWrites = true): void {
  const execute = (tool: string, task: (c: Context) => Promise<unknown>) => {
    const c = context();
    return runTool(c, tool, () => task(c));
  };

  server.registerTool(
    "get_item_metadata",
    {
      description:
        "Get a scoped file or folder's metadata and current eTag. Use root for the configured folder.",
      inputSchema: { itemId: id },
      annotations: read,
    },
    ({ itemId }) => execute("get_item_metadata", async (c) => publicItem(await resolveItem(c, itemId))),
  );

  server.registerTool(
    "get_drive_info",
    {
      description:
        "Get drive-wide storage use and quota in bytes. File access remains limited to the configured folder.",
      inputSchema: {},
      annotations: read,
    },
    () =>
      execute("get_drive_info", async (c) => {
        const drive = await json(c, "/me/drive?$select=id,driveType,quota");
        const { total, used, remaining, deleted, state } = drive.quota ?? {};
        return {
          driveId: drive.id,
          driveType: drive.driveType,
          quota: { total, used, remaining, deleted, state },
        };
      }),
  );

  server.registerTool(
    "download_file",
    {
      description:
        "Read a bounded base64 file fragment. Continue with nextOffset and expectedETag from the previous result.",
      inputSchema: {
        itemId: id,
        offset: z.number().int().nonnegative().default(0),
        length: z.number().int().min(1).max(49152).default(24576),
        expectedETag: eTag.optional(),
      },
      annotations: read,
    },
    ({ itemId, offset, length, expectedETag }) =>
      execute("download_file", async (c) => {
        const item = await resolveItem(c, itemId);
        fileOnly(item);
        if ((offset && !expectedETag) || (expectedETag && expectedETag !== item.eTag)) {
          throw new Error("Include a matching expectedETag to continue, or restart from offset zero.");
        }
        const size = item.size;
        if (
          size === undefined ||
          !Number.isSafeInteger(size) ||
          (size === 0 ? offset !== 0 : offset >= size)
        ) {
          throw new Error("Unknown file size or invalid offset.");
        }
        const next = Math.min(offset + length, size);
        const bytes =
          size === 0
            ? new Uint8Array()
            : await download(c, item, next - offset, { start: offset, end: next - 1 });
        if (bytes.length !== next - offset)
          throw new Error("Incomplete file fragment. Restart the download.");
        return {
          itemId,
          name: item.name,
          size,
          eTag: item.eTag,
          offset,
          nextOffset: next < size ? next : null,
          base64: encode(bytes),
        };
      }),
  );

  server.registerTool(
    "list_versions",
    {
      description: "List versions of a file, newest first. Pass nextCursor as cursor to continue.",
      inputSchema: { itemId: id, cursor },
      annotations: read,
    },
    ({ itemId, cursor }) =>
      execute("list_versions", async (c) => {
        const item = await resolveItem(c, itemId);
        fileOnly(item);
        const { values, ...paging } = await page<{
          id: string;
          size?: number;
          lastModifiedDateTime?: string;
        }>(c, item, "versions", cursor);
        return {
          ...paging,
          versions: values.map(({ id, size, lastModifiedDateTime }) => ({ id, size, lastModifiedDateTime })),
        };
      }),
  );

  server.registerTool(
    "list_sharing_links",
    {
      description:
        "List direct sharing links only. URLs convey access and are omitted unless explicitly requested.",
      inputSchema: { itemId: id, cursor, includeUrls: z.boolean().default(false) },
      annotations: read,
    },
    ({ itemId, cursor, includeUrls }) =>
      execute("list_sharing_links", async (c) => {
        const { values, ...paging } = await page<Permission>(
          c,
          await resolveItem(c, itemId),
          "permissions",
          cursor,
        );
        return {
          ...paging,
          links: values.filter((p) => p.link && !p.inheritedFrom).map((p) => linkInfo(p, includeUrls)),
        };
      }),
  );

  if (!includeWrites) return;

  server.registerTool(
    "create_folder",
    {
      description: "Create a new folder under an authorized parent. Fails if that name already exists.",
      inputSchema: { parentId: id.default("root"), name, confirmed },
      annotations: write,
    },
    ({ parentId, name }) =>
      execute("create_folder", async (c) => {
        const parent = await resolveFolder(c, parentId);
        const folder = await json<DriveItem>(
          c,
          `${itemPath(parent)}/children`,
          change("POST", undefined, {
            name: safeName(name),
            folder: {},
            "@microsoft.graph.conflictBehavior": "fail",
          }),
        );
        return publicItem(folder);
      }),
  );

  server.registerTool(
    "upload_file",
    {
      description:
        "Create a file, or replace by explicit ID and eTag. Use 327680-byte chunks before base64 encoding (last may be smaller). Repeat target, totalBytes and encoding with the returned offset and uploadReceipt. If retryChunk is true, resend the same chunk with that receipt. Verify uncertain final writes before retrying.",
      inputSchema: uploadInput,
      annotations: write,
    },
    (args) => execute("upload_file", (c) => upload(c, args)),
  );

  server.registerTool(
    "move_item",
    {
      description:
        "Move or rename an existing item within the authorized folder. Specify parentId, name, or both.",
      inputSchema: { ...mutation, parentId: id.optional(), name: name.optional() },
      annotations: write,
    },
    ({ itemId, expectedETag, parentId, name }) =>
      execute("move_item", async (c) => {
        if (!parentId && !name) throw new Error("Provide a destination folder or a new name.");
        const parent = parentId ? await resolveFolder(c, parentId) : null;
        const item = await assertMutable(c, itemId, expectedETag);
        if (parent?.id === item.id) throw new Error("Cannot move a folder into itself.");
        const moved = await json<DriveItem>(
          c,
          itemPath(item),
          change("PATCH", expectedETag, {
            ...(parent ? { parentReference: { id: parent.id } } : {}),
            ...(name ? { name: safeName(name) } : {}),
          }),
        );
        return publicItem(moved);
      }),
  );

  server.registerTool(
    "copy_item",
    {
      description:
        "Request an asynchronous copy to an authorized folder. Acknowledgement is not completion. Check the destination separately.",
      inputSchema: { ...mutation, parentId: id, name: name.optional() },
      annotations: write,
    },
    ({ itemId, expectedETag, parentId, name }) =>
      execute("copy_item", async (c) => {
        const parent = await resolveFolder(c, parentId);
        const item = await assertMutable(c, itemId, expectedETag);
        const destination = name ? safeName(name) : item.name;
        if (
          item.id === parent.id ||
          (item.parentReference?.id === parent.id && destination.toLowerCase() === item.name.toLowerCase())
        ) {
          throw new Error("Choose a different destination or file name.");
        }
        // OneDrive Consumer does not support the conflictBehavior query parameter on copy.
        const response = await request(
          c,
          `${itemPath(item)}/copy`,
          change("POST", expectedETag, {
            parentReference: {
              id: parent.id,
              driveId: parent.parentReference?.driveId ?? item.parentReference?.driveId,
            },
            name: destination,
          }),
        );
        if (response.status !== 202)
          throw new Error("Copy status unknown. Verify the destination before retrying.");
        return {
          status: "accepted",
          parentId: parent.id,
          name: destination,
          verification: "Check the destination folder for completion.",
        };
      }),
  );

  server.registerTool(
    "delete_item",
    {
      description:
        "Move the selected file or folder and its contents to the OneDrive recycle bin. Never permanently delete.",
      inputSchema: mutation,
      annotations: write,
    },
    ({ itemId, expectedETag }) =>
      execute("delete_item", async (c) => {
        const item = await assertMutable(c, itemId, expectedETag);
        const response = await request(c, itemPath(item), change("DELETE", expectedETag));
        if (response.status !== 204)
          throw new Error("Deletion not confirmed. Check the item before retrying.");
        return { itemId: item.id, status: "recycled" };
      }),
  );

  server.registerTool(
    "restore_version",
    {
      description: "Restore a previous file version as the current version, preserving version history.",
      inputSchema: { ...mutation, versionId: id },
      annotations: write,
    },
    ({ itemId, expectedETag, versionId }) =>
      execute("restore_version", async (c) => {
        const item = await assertMutable(c, itemId, expectedETag);
        fileOnly(item);
        const response = await request(
          c,
          `${itemPath(item)}/versions/${encodeURIComponent(versionId)}/restoreVersion`,
          change("POST", expectedETag),
        );
        if (![200, 204].includes(response.status))
          throw new Error("Restoration not confirmed. Verify the current version.");
        return { itemId: item.id, restoredVersion: versionId };
      }),
  );

  server.registerTool(
    "create_sharing_link",
    {
      description:
        "Create or retrieve an anonymous link. Anyone with the URL can view or edit as specified. Use invite_recipients for private sharing.",
      inputSchema: { ...mutation, scope: z.literal("anonymous"), type: z.enum(["view", "edit"]) },
      annotations: write,
    },
    ({ itemId, expectedETag, type, scope }) =>
      execute("create_sharing_link", async (c) => {
        const item = await assertMutable(c, itemId, expectedETag);
        const response = await request(
          c,
          `${itemPath(item)}/createLink`,
          change("POST", expectedETag, {
            type,
            scope,
            retainInheritedPermissions: true,
          }),
        );
        const permission = await result<Permission>(response);
        if (!permission.link?.webUrl || permission.link.type !== type || permission.link.scope !== scope) {
          throw new Error("Could not verify the requested link. Review the item's sharing links.");
        }
        return { created: response.status === 201, ...linkInfo(permission, true) };
      }),
  );

  server.registerTool(
    "revoke_sharing_link",
    {
      description:
        "Revoke one direct sharing link by permissionId. Does not remove inherited permissions or direct user grants.",
      inputSchema: { ...mutation, permissionId: id },
      annotations: write,
    },
    ({ itemId, expectedETag, permissionId }) =>
      execute("revoke_sharing_link", async (c) => {
        const item = await assertMutable(c, itemId, expectedETag);
        const path = `${itemPath(item)}/permissions/${encodeURIComponent(permissionId)}`;
        const permission = await json<Permission>(c, path);
        if (permission.id !== permissionId || !permission.link || permission.inheritedFrom)
          throw new Error("Select a direct sharing link.");
        const response = await request(c, path, change("DELETE", expectedETag));
        if (response.status !== 204)
          throw new Error("Revocation not confirmed. Review the item's sharing links.");
        return { itemId: item.id, permissionId, status: "revoked" };
      }),
  );

  server.registerTool(
    "invite_recipients",
    {
      description:
        "Grant named recipients access requiring sign-in. Explicitly specify whether OneDrive should send invitation emails.",
      inputSchema: {
        ...mutation,
        recipients: z.array(z.string().email().max(254)).min(1).max(20),
        role: z.enum(["read", "write"]),
        sendInvitation: z.boolean(),
      },
      annotations: write,
    },
    ({ itemId, expectedETag, recipients, role, sendInvitation }) =>
      execute("invite_recipients", async (c) => {
        const item = await assertMutable(c, itemId, expectedETag);
        const response = await request(
          c,
          `${itemPath(item)}/invite`,
          change("POST", expectedETag, {
            recipients: recipients.map((email) => ({ email })),
            roles: [role],
            requireSignIn: true,
            sendInvitation,
            retainInheritedPermissions: true,
          }),
        );
        const { value } = await result<{ value: Permission[] }>(response);
        const partial =
          response.status === 207 || value.some((p) => p.error) || value.length !== recipients.length;
        return {
          status: partial ? "partial_or_unconfirmed" : "accepted",
          sendInvitation,
          results: value.map((p) => ({
            email: p.invitation?.email ?? p.grantedToV2?.user?.email,
            permissionId: p.id,
            roles: p.roles,
            reportedError: Boolean(p.error),
          })),
        };
      }),
  );
}
