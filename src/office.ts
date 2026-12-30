import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { DOMParser, XMLSerializer, type Document, type Element } from "@xmldom/xmldom";
import { strToU8, unzipSync, zipSync, type Unzipped } from "fflate";
import { z } from "zod";
import {
  assertMutable,
  createFile,
  download,
  overwrite,
  publicItem,
  resolveFolder,
  runTool,
  safeName,
  type Context,
} from "./drive";

// Edit OPC parts directly. Personal OneDrive does not require an Excel workbook session.
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES = "http://schemas.openxmlformats.org/package/2006/content-types";
const XML = "http://www.w3.org/XML/1998/namespace";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MIME = "application/vnd.openxmlformats-officedocument.";
const formats = {
  docx: { part: "word/document.xml", type: "wordprocessingml.document" },
  xlsx: { part: "xl/workbook.xml", type: "spreadsheetml.sheet" },
};
type Format = keyof typeof formats;
const MAX_FILE = 8 * 1024 * 1024;
const MAX_EXPANDED = 16 * 1024 * 1024;
const MAX_XML = 2 * 1024 * 1024;
const MAX_TEXT = 256_000;

function requireThat(ok: unknown, message: string): asserts ok {
  if (!ok) throw new Error(message);
}
function children(node: Element) {
  return Array.from(node.childNodes).filter((n): n is Element => n.nodeType === 1);
}
function all(node: Document | Element, ns: string, name: string) {
  return Array.from(node.getElementsByTagNameNS(ns, name));
}
function parse(bytes: Uint8Array, ns: string, root: string): Element {
  requireThat(bytes && bytes.length <= MAX_XML, "A required Office part is missing or exceeds 2 MiB.");
  try {
    const xml = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    if (/<!DOCTYPE|<!ENTITY/i.test(xml) || (xml.match(/</g)?.length ?? 0) > 60_000) throw new Error();
    const doc = new DOMParser({
      locator: false,
      onError() {
        throw new Error();
      },
    }).parseFromString(xml, "application/xml");
    const top = doc.documentElement;
    if (!top || top.namespaceURI !== ns || top.localName !== root) throw new Error();
    return top;
  } catch {
    throw new Error("Invalid or unsupported Office XML. Only standard UTF-8 DOCX/XLSX parts are supported.");
  }
}
function serialize(top: Element) {
  const bytes = strToU8(new XMLSerializer().serializeToString(top.ownerDocument!));
  requireThat(bytes.length <= MAX_XML, "Edited Office part exceeds 2 MiB.");
  return bytes;
}
// unzipSync enforces expansion bounds via our filter, but does not verify part checksums.
// Do not overwrite a file after silently truncating or altering a damaged, unrelated part.
const crcTable = Uint32Array.from({ length: 256 }, (_, byte) => {
  for (let i = 0; i < 8; i++) byte = (byte >>> 1) ^ (byte & 1 ? 0xedb88320 : 0);
  return byte;
});
function checkArchive(bytes: Uint8Array, entries: Unzipped) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (n: number) => view.getUint16(n, true);
  const u32 = (n: number) => view.getUint32(n, true);
  let end = bytes.length - 22;
  const min = Math.max(0, end - 65535);
  while (end >= min && u32(end) !== 0x06054b50) end--;
  if (
    end < min ||
    u16(end + 20) !== bytes.length - end - 22 ||
    u32(end + 4) !== 0 ||
    u16(end + 8) !== u16(end + 10) ||
    u16(end + 10) !== Object.keys(entries).length
  )
    throw new Error();
  let cursor = u32(end + 16);
  const utf8 = new TextDecoder("utf-8", { fatal: true });
  for (let n = 0; n < u16(end + 10); n++) {
    const length = u16(cursor + 28);
    if (u32(cursor) !== 0x02014b50 || u16(cursor + 8) & 1) throw new Error();
    const name = utf8.decode(bytes.subarray(cursor + 46, cursor + 46 + length));
    let crc = -1;
    for (const byte of entries[name]) crc = crcTable[(crc ^ byte) & 255] ^ (crc >>> 8);
    if (~crc >>> 0 !== u32(cursor + 16)) throw new Error();
    cursor += 46 + length + u16(cursor + 30) + u16(cursor + 32);
  }
  if (cursor !== end) throw new Error();
}
function openPackage(bytes: Uint8Array, format: Format): Unzipped {
  requireThat(bytes.length <= MAX_FILE, "Office package exceeds 8 MiB.");
  const seen = new Map<string, number>();
  let total = 0;
  let entries: Unzipped;
  try {
    entries = unzipSync(bytes, {
      filter({ name, size, compression, originalSize }) {
        const key = name.toLowerCase();
        total += originalSize;
        if (
          seen.size >= 512 ||
          total > MAX_EXPANDED ||
          seen.has(key) ||
          !name ||
          name.length > 512 ||
          /(^\/|[\\:\x00-\x1f]|(?:^|\/)\.{1,2}(?:\/|$))/.test(name) ||
          /(?:^|\/)(?:__proto__|constructor|prototype|_xmlsignatures|embeddings|activex|externallinks|macrosheets|vbaproject[^/]*)(?:\/|$)/i.test(
            name,
          ) ||
          (compression === 0 && size !== originalSize)
        )
          throw new Error();
        seen.set(key, originalSize);
        return true;
      },
    });
    for (const [name, part] of Object.entries(entries)) {
      if (seen.get(name.toLowerCase()) !== part.length) throw new Error();
    }
    checkArchive(bytes, entries);
  } catch {
    throw new Error(
      "Unsupported, oversized or invalid Office ZIP. Macros, signed packages, embeddings and external links are unsupported.",
    );
  }
  const main = formats[format];
  const types = all(parse(entries["[Content_Types].xml"], TYPES, "Types"), TYPES, "Override");
  requireThat(
    types.some(
      (t) =>
        t.getAttribute("PartName") === "/" + main.part &&
        t.getAttribute("ContentType") === MIME + main.type + ".main+xml",
    ) &&
      !types.some((t) =>
        /macroEnabled|vbaProject|activeX|digital-signature/i.test(t.getAttribute("ContentType") ?? ""),
      ),
    "Only unmodified standard DOCX or XLSX package types are supported.",
  );
  const packageRels = all(parse(entries["_rels/.rels"], REL, "Relationships"), REL, "Relationship");
  requireThat(
    packageRels.some(
      (r) =>
        r.getAttribute("Type") === R + "/officeDocument" &&
        r.getAttribute("Target")?.replace(/^\//, "") === main.part,
    ),
    "Unsupported Office main part.",
  );
  for (const [name, part] of Object.entries(entries)) {
    if (!/\.rels$/i.test(name)) continue;
    for (const rel of all(parse(part, REL, "Relationships"), REL, "Relationship")) {
      const target = rel.getAttribute("Target") ?? "";
      requireThat(
        !/^external$/i.test(rel.getAttribute("TargetMode") ?? "") &&
          !/^(?:[a-z][a-z\d+.-]*:|\/\/)/i.test(target),
        "Office packages with external relationships are unsupported.",
      );
    }
  }
  return entries;
}
function pack(entries: Unzipped) {
  requireThat(
    Object.values(entries).reduce((n, b) => n + b.length, 0) <= MAX_EXPANDED,
    "Office package exceeds 16 MiB expanded.",
  );
  const bytes = zipSync(entries, { level: 3 });
  requireThat(bytes.length <= MAX_FILE, "Edited Office package exceeds 8 MiB.");
  return bytes;
}
function newPackage(format: Format, body: string): Unzipped {
  const { part, type } = formats[format];
  const sheetType =
    format === "xlsx"
      ? `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${MIME}spreadsheetml.worksheet+xml"/>`
      : "";
  return {
    "[Content_Types].xml": strToU8(
      HEAD +
        `<Types xmlns="${TYPES}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/${part}" ContentType="${MIME}${type}.main+xml"/>${sheetType}</Types>`,
    ),
    "_rels/.rels": strToU8(
      HEAD +
        `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${part}"/></Relationships>`,
    ),
    [part]: strToU8(HEAD + body),
  };
}
function escaped(text: string) {
  requireThat(
    !/[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(text),
    "Text contains invalid XML characters.",
  );
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}
export function createWord(paragraphs: string[]) {
  requireThat(
    paragraphs.length && paragraphs.reduce((n, p) => n + p.length, 0) <= MAX_TEXT,
    "Provide up to 256,000 characters.",
  );
  const content = paragraphs
    .map((p) => {
      const txt = escaped(p)
        .replace(/\r\n?|\n/g, '</w:t><w:br/><w:t xml:space="preserve">')
        .replace(/\t/g, '</w:t><w:tab/><w:t xml:space="preserve">');
      return `<w:p><w:r><w:t xml:space="preserve">${txt}</w:t></w:r></w:p>`;
    })
    .join("");
  const entries = newPackage(
    "docx",
    `<w:document xmlns:w="${W}"><w:body>${content}<w:sectPr/></w:body></w:document>`,
  );
  parse(entries["word/document.xml"], W, "document");
  return pack(entries);
}
type Replacement = { find: string; replace: string; expectedCount?: number };

// Include table paragraphs. Never join text across fields, links, line breaks or other structural boundaries.
function* textGroups(body: Element) {
  for (const paragraph of all(body, W, "p")) {
    let parent = paragraph.parentNode;
    while (
      parent &&
      parent !== body &&
      parent.namespaceURI === W &&
      ["tbl", "tr", "tc"].includes(parent.localName ?? "")
    ) {
      parent = parent.parentNode;
    }
    if (parent !== body || all(paragraph, W, "fldChar").length || all(paragraph, W, "instrText").length)
      continue;
    let group: Element[] = [];
    for (const run of children(paragraph)) {
      if (
        run.namespaceURI === W &&
        ["pPr", "proofErr", "bookmarkStart", "bookmarkEnd"].includes(run.localName!)
      )
        continue;
      const parts = run.namespaceURI === W && run.localName === "r" ? children(run) : [run];
      for (const part of parts) {
        if (part.namespaceURI === W && part.localName === "rPr") continue;
        if (part.namespaceURI === W && part.localName === "t") {
          if (part.textContent) group.push(part);
        } else if (group.length) {
          yield group;
          group = [];
        }
      }
    }
    if (group.length) yield group;
  }
}
export function editWord(bytes: Uint8Array, replacements: Replacement[]) {
  const entries = openPackage(bytes, "docx");
  const doc = parse(entries["word/document.xml"], W, "document");
  if (entries["word/settings.xml"]) {
    const settings = parse(entries["word/settings.xml"], W, "settings");
    requireThat(
      !all(settings, W, "documentProtection").length && !all(settings, W, "trackRevisions").length,
      "Protected or change-tracked Word documents are unsupported.",
    );
  }
  const body = all(doc, W, "body")[0];
  requireThat(
    body && !all(body, W, "ins").length && !all(body, W, "del").length,
    "Resolve tracked changes before editing.",
  );
  for (const { find, replace } of replacements) {
    requireThat(
      find && find !== replace && !/[\r\n\t]/.test(find + replace),
      "Use distinct, single-line literal text.",
    );
    escaped(find);
    escaped(replace);
  }
  const counts = replacements.map(() => 0);
  let count = 0,
    size = 0;
  for (const group of textGroups(body)) {
    const text = group.map((n) => n.textContent).join("");
    const hits: { start: number; end: number; replace: string }[] = [];
    replacements.forEach(({ find, replace }, index) => {
      for (let start = text.indexOf(find); start !== -1; start = text.indexOf(find, start + find.length)) {
        size += replace.length;
        requireThat(++count <= 2000 && size <= MAX_TEXT, "Too many replacements or too much inserted text.");
        counts[index]++;
        hits.push({ start, end: start + find.length, replace });
      }
    });
    if (!hits.length) continue;
    hits.sort((a, b) => b.start - a.start);
    // Reverse application keeps original offsets valid. Inserted text inherits the first run's formatting.
    let next = text.length,
      last = group.length - 1;
    const offsets: number[] = [];
    let offset = 0;
    for (const node of group) {
      offsets.push(offset);
      offset += node.textContent!.length;
    }
    for (const hit of hits) {
      requireThat(hit.end <= next, "Word replacement ranges overlap.");
      next = hit.start;
      while (last > 0 && offsets[last] >= hit.end) last--;
      for (let i = last; i >= 0; i--) {
        const node = group[i],
          value = node.textContent!;
        const startsHere = hit.start >= offsets[i];
        const prefix = startsHere ? value.slice(0, hit.start - offsets[i]) + hit.replace : "";
        node.textContent = prefix + (i === last ? value.slice(hit.end - offsets[i]) : "");
        node.setAttributeNS(XML, "xml:space", "preserve");
        if (startsHere) {
          last = i;
          break;
        }
      }
    }
  }
  counts.forEach((matches, index) => {
    const expected = replacements[index].expectedCount;
    requireThat(
      matches && (expected === undefined || matches === expected),
      `Replacement ${index + 1} matched ${matches} times. Check the exact text and expected count.`,
    );
  });
  entries["word/document.xml"] = serialize(doc);
  return { bytes: pack(entries), matches: counts };
}

type Literal = string | number | boolean | null;
type Change = { cell: string; value: Literal };
function validateSheet(name: string) {
  requireThat(
    name.length <= 31 && name.trim() && !/[\\/?*\[\]:\x00-\x1f]|^'|'$/.test(name),
    "Use a valid Excel worksheet name.",
  );
  return escaped(name);
}
function address(col: number, row: number) {
  let letters = "";
  while (col > 0) {
    col--;
    letters = String.fromCharCode(65 + (col % 26)) + letters;
    col = Math.floor(col / 26);
  }
  return letters + row;
}
function position(ref: string) {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(ref.toUpperCase());
  requireThat(match, "Use a single A1 cell reference.");
  const col = [...match[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const row = Number(match[2]);
  requireThat(col <= 16384 && row <= 1048576, "Cell address is outside the Excel grid.");
  return { col, row };
}
function xText(value: string) {
  requireThat(value.length <= 32767, "Excel cell text exceeds 32,767 characters.");
  // Preserve literal strings that would otherwise be interpreted as SpreadsheetML escapes.
  return value.replace(/_(?=x[\da-f]{4}_)/gi, "_x005F_").replace(/\r/g, "_x000D_");
}
function cellContent(value: Literal) {
  if (value === null) return { type: "", xml: "" };
  if (typeof value === "string")
    return { type: "inlineStr", xml: `<is><t xml:space="preserve">${escaped(xText(value))}</t></is>` };
  if (typeof value === "boolean") return { type: "b", xml: `<v>${value ? 1 : 0}</v>` };
  requireThat(
    Number.isFinite(value) && (!Number.isInteger(value) || Math.abs(value) < 1e15),
    "Enter long identifiers as text to preserve Excel precision.",
  );
  return { type: "n", xml: `<v>${value}</v>` };
}
export function createExcel(sheetName: string, rows: Literal[][]) {
  const title = validateSheet(sheetName);
  requireThat(
    rows.length && rows.length <= 1000 && rows.reduce((n, r) => n + r.length, 0) <= 5000,
    "Use 1–1000 rows with at most 5000 cells.",
  );
  const entries = newPackage(
    "xlsx",
    `<workbook xmlns="${X}" xmlns:r="${R}"><sheets><sheet name="${title}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  );
  entries["xl/_rels/workbook.xml.rels"] = strToU8(
    HEAD +
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  );
  let size = 0;
  const data = rows.map((row, i) => {
    const values = row.map((value, j) => {
      if (value === null) return "";
      if (typeof value === "string") size += value.length;
      requireThat(size <= MAX_TEXT, "Excel text exceeds 256,000 characters.");
      const { type, xml } = cellContent(value);
      return `<c r="${address(j + 1, i + 1)}" t="${type}">${xml}</c>`;
    });
    return `<row r="${i + 1}">${values.join("")}</row>`;
  });
  entries["xl/worksheets/sheet1.xml"] = strToU8(
    HEAD + `<worksheet xmlns="${X}"><sheetData>${data.join("")}</sheetData></worksheet>`,
  );
  parse(entries["xl/worksheets/sheet1.xml"], X, "worksheet");
  return pack(entries);
}
function findWorksheet(entries: Unzipped, book: Element, sheetName: string) {
  const sheets = all(book, X, "sheet").filter((s) => s.getAttribute("name") === sheetName);
  requireThat(sheets.length === 1, "Worksheet not found. Use its exact name.");
  const rid = sheets[0].getAttributeNS(R, "id");
  const rels = parse(entries["xl/_rels/workbook.xml.rels"], REL, "Relationships");
  const matching = all(rels, REL, "Relationship").filter(
    (r) => r.getAttribute("Id") === rid && r.getAttribute("Type") === R + "/worksheet",
  );
  requireThat(rid && matching.length === 1, "Unsupported worksheet relationship.");
  const target = matching[0].getAttribute("Target") ?? "";
  requireThat(/^(?:\/xl\/)?worksheets\/[a-z0-9_ -]+\.xml$/i.test(target), "Unsupported worksheet path.");
  return target.startsWith("/") ? target.slice(1) : "xl/" + target;
}
// Keep row and cell ordering, formatting attributes and sibling elements unchanged.
function orderedChild(parent: Element, tag: string, ref: string, key: (ref: string) => number) {
  const rank = key(ref);
  let before: Element | null = null;
  for (const candidate of children(parent)) {
    if (candidate.localName !== tag || candidate.namespaceURI !== X) {
      before = candidate;
      break;
    }
    const current = key(candidate.getAttribute("r") ?? "");
    requireThat(
      Number.isInteger(current) && current > 0,
      "Unsupported implicit Excel row or cell addresses.",
    );
    if (current === rank) return candidate;
    if (current > rank) {
      before = candidate;
      break;
    }
  }
  const element = parent.ownerDocument!.createElementNS(X, parent.prefix ? parent.prefix + ":" + tag : tag);
  element.setAttribute("r", ref);
  parent.insertBefore(element, before);
  return element;
}
export function editExcel(bytes: Uint8Array, sheetName: string, changes: Change[]) {
  const entries = openPackage(bytes, "xlsx");
  const book = parse(entries["xl/workbook.xml"], X, "workbook");
  const path = findWorksheet(entries, book, sheetName);
  const sheet = parse(entries[path], X, "worksheet");
  const data = all(sheet, X, "sheetData")[0];
  // Some producers include a placeholder <workbookProtection/> with no flags or password.
  const protectedBook = all(book, X, "workbookProtection").some((p) => p.attributes.length > 0);
  requireThat(
    data && !all(sheet, X, "sheetProtection").length && !protectedBook,
    "Protected or unsupported worksheet.",
  );
  const ranges = [
    ...all(sheet, X, "mergeCell"),
    ...all(data, X, "f").filter((f) => f.hasAttribute("ref")),
  ].map((n) => {
    const [from, to = from] = (n.getAttribute("ref") ?? "").split(":");
    return { start: position(from), end: position(to) };
  });
  const dim = all(sheet, X, "dimension")[0];
  const bounds = (dim?.getAttribute("ref") ?? "").split(":").filter(Boolean).map(position);
  const changed = new Set<string>();
  let size = 0,
    replacedString = false;
  for (const { cell, value } of changes) {
    const { col, row } = position(cell);
    const ref = address(col, row);
    requireThat(!changed.has(ref), "A cell may be changed only once per request.");
    changed.add(ref);
    requireThat(
      !ranges.some(
        ({ start, end }) => col >= start.col && col <= end.col && row >= start.row && row <= end.row,
      ),
      "Merged cells and multi-cell formula ranges cannot be edited.",
    );
    if (typeof value === "string") size += value.length;
    requireThat(size <= MAX_TEXT, "Excel text exceeds 256,000 characters.");
    const parent = orderedChild(data, "row", String(row), Number);
    parent.removeAttribute("spans");
    const c = orderedChild(parent, "c", ref, (r) => position(r).col);
    requireThat(
      c.getAttribute("r") === ref &&
        !c.hasAttribute("cm") &&
        !c.hasAttribute("vm") &&
        children(c).every((n) => n.namespaceURI === X && ["is", "v"].includes(n.localName!)),
      "Formula, metadata-bearing or unsupported cells cannot be overwritten.",
    );
    if (c.getAttribute("t") === "s") replacedString = true;
    while (c.firstChild) c.removeChild(c.firstChild);
    const { type, xml } = cellContent(value);
    if (type) c.setAttribute("t", type);
    else c.removeAttribute("t");
    if (xml) {
      const source = parse(strToU8(`<c xmlns="${X}">${xml}</c>`), X, "c");
      c.appendChild(sheet.ownerDocument!.importNode(source.firstChild!, true));
    }
    bounds.push({ col, row });
  }
  if (dim) {
    const cols = bounds.map((p) => p.col),
      rows = bounds.map((p) => p.row);
    const start = address(Math.min(...cols), Math.min(...rows));
    const end = address(Math.max(...cols), Math.max(...rows));
    dim.setAttribute("ref", start === end ? start : start + ":" + end);
  }
  if (replacedString && entries["xl/sharedStrings.xml"]) {
    // Indices in other cells must not shift. Omit optional usage counts instead of guessing them.
    const table = parse(entries["xl/sharedStrings.xml"], X, "sst");
    table.removeAttribute("count");
    table.removeAttribute("uniqueCount");
    entries["xl/sharedStrings.xml"] = serialize(table);
  }
  const calc = all(book, X, "calcPr")[0];
  if (calc) {
    calc.setAttribute("fullCalcOnLoad", "1");
    entries["xl/workbook.xml"] = serialize(book);
  }
  entries[path] = serialize(sheet);
  return { bytes: pack(entries), cells: [...changed] };
}

const id = z
  .string()
  .min(1)
  .max(500)
  .refine((s) => s !== "." && s !== ".." && !/[\\/\x00-\x1f]/.test(s));
const confirmed = z
  .boolean()
  .default(false)
  .describe("False previews only. Use true only after explicit approval of this target and these changes.");
const create = { parentId: id.default("root"), name: z.string().min(1).max(255), confirmed };
const edit = {
  itemId: id,
  expectedETag: z
    .string()
    .min(1)
    .max(512)
    .refine((v) => v.trim() !== "*" && !/[\r\n]/.test(v))
    .describe("The current exact eTag from get_item_metadata."),
  confirmed,
};
const sheetName = z.string().min(1).max(31);
const literal = z.union([z.string().max(32767), z.number().finite(), z.boolean(), z.null()]);
const write = { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: true };
const newFile = { ...write, destructiveHint: false };

async function createOffice(
  c: Context,
  format: Format,
  input: { parentId: string; name: string; confirmed: boolean },
  build: () => Uint8Array,
  summary: object,
) {
  const name = safeName(input.name);
  requireThat(name.toLowerCase().endsWith("." + format), "Use a filename ending in ." + format);
  const folder = await resolveFolder(c, input.parentId);
  const bytes = build();
  const preview = { ...summary, parentId: folder.id, name, size: bytes.length };
  if (!input.confirmed)
    return {
      dryRun: true,
      ...preview,
      message: "Nothing saved. Availability of the filename is checked on create.",
    };
  const item = await createFile(c, folder, name, bytes, MIME + formats[format].type);
  return { dryRun: false, ...summary, item: publicItem(item) };
}
async function editOffice(
  c: Context,
  format: Format,
  input: { itemId: string; expectedETag: string; confirmed: boolean },
  apply: (source: Uint8Array) => { bytes: Uint8Array; [key: string]: unknown },
) {
  const item = await assertMutable(c, input.itemId, input.expectedETag);
  requireThat(
    item.file && !item.folder && item.name.toLowerCase().endsWith("." + format),
    "Choose a ." + format + " file.",
  );
  const { bytes, ...summary } = apply(await download(c, item, MAX_FILE));
  if (!input.confirmed)
    return {
      dryRun: true,
      ...summary,
      item: publicItem(item),
      proposedSize: bytes.length,
      message: "Nothing saved.",
    };
  const saved = await overwrite(c, item, bytes, MIME + formats[format].type);
  return { dryRun: false, ...summary, item: publicItem(saved) };
}
export function registerOffice(server: McpServer, context: () => Context): void {
  server.registerTool(
    "create_word_document",
    {
      description:
        "Create a new .docx from plain paragraphs. Preview by default. Never overwrite an existing file.",
      inputSchema: { ...create, paragraphs: z.array(z.string().max(MAX_TEXT)).min(1).max(1000) },
      annotations: newFile,
    },
    (input) => {
      const c = context();
      return runTool(c, "create_word_document", () =>
        createOffice(c, "docx", input, () => createWord(input.paragraphs), {
          paragraphs: input.paragraphs.length,
        }),
      );
    },
  );
  server.registerTool(
    "create_excel_workbook",
    {
      description:
        "Create a new .xlsx with a single worksheet. Supply up to 5,000 typed cells by row. Strings are literal, null is blank. Preview by default.",
      inputSchema: { ...create, sheetName, rows: z.array(z.array(literal).max(500)).min(1).max(1000) },
      annotations: newFile,
    },
    (input) => {
      const c = context();
      return runTool(c, "create_excel_workbook", () =>
        createOffice(c, "xlsx", input, () => createExcel(input.sheetName, input.rows), {
          sheetName: input.sheetName,
          rows: input.rows.length,
        }),
      );
    },
  );
  server.registerTool(
    "edit_word_document",
    {
      description:
        "Replace exact case-sensitive text across runs in plain .docx body or table paragraphs. Replaces all matches using the first run's formatting. Set expectedCount to require an exact count. Preview by default. No macros, protected documents or external relationships.",
      inputSchema: {
        ...edit,
        replacements: z
          .array(
            z.object({
              find: z.string().min(1).max(2000),
              replace: z.string().max(20000),
              expectedCount: z.number().int().positive().max(2000).optional(),
            }),
          )
          .min(1)
          .max(50),
      },
      annotations: write,
    },
    (input) => {
      const c = context();
      return runTool(c, "edit_word_document", () =>
        editOffice(c, "docx", input, (bytes) => editWord(bytes, input.replacements)),
      );
    },
  );
  server.registerTool(
    "edit_excel_workbook",
    {
      description:
        "Set individual A1 cells in a named .xlsx worksheet. Strings stay literal, null clears a value. No formula evaluation, formula overwrites, merged cells, external relationships or protected sheets. Preview by default.",
      inputSchema: {
        ...edit,
        sheetName,
        changes: z
          .array(z.object({ cell: z.string().min(2).max(10), value: literal }))
          .min(1)
          .max(250),
      },
      annotations: write,
    },
    (input) => {
      const c = context();
      return runTool(c, "edit_excel_workbook", () =>
        editOffice(c, "xlsx", input, (bytes) => ({
          ...editExcel(bytes, input.sheetName, input.changes),
          sheetName: input.sheetName,
          note: "Open the workbook in Excel to recalculate dependent formulas.",
        })),
      );
    },
  );
}
