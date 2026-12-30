import assert from "node:assert/strict";
import { it } from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { DOMParser } from "@xmldom/xmldom";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { storeTokenRecord } from "../src/graph.ts";
import { createExcel, createWord, editExcel, editWord, registerOffice } from "../src/office.ts";

const docPath = "word/document.xml";
const sheetPath = "xl/worksheets/sheet1.xml";
const xml = (bytes: Uint8Array) => new DOMParser().parseFromString(strFromU8(bytes), "application/xml");
const cells = (bytes: Uint8Array) => Array.from(xml(unzipSync(bytes)[sheetPath]).getElementsByTagName("c"));
const example = () =>
  createExcel("Revenue & Cost", [
    ["Item", 42],
    ["A", true],
  ]);

it("Word joins split runs, preserves styles, unrelated parts and literal escaping, and replaces original matches only", () => {
  const parts = unzipSync(createWord(["Before hello after hello", "Do not edit me"]));
  parts[docPath] = strToU8(
    strFromU8(parts[docPath]).replace("hello", "he</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>llo"),
  );
  parts["word/media/image.png"] = Uint8Array.of(1, 2, 3);
  const source = zipSync(parts);
  const { bytes, matches } = editWord(source, [
    { find: "hello", replace: "after <&> 🎈", expectedCount: 2 },
    { find: " after ", replace: " + ", expectedCount: 1 },
  ]);
  assert.deepEqual(matches, [2, 1]);
  const edited = unzipSync(bytes);
  const paragraphs = xml(edited[docPath]).getElementsByTagName("w:p");
  assert.equal(paragraphs[0].textContent, "Before after <&> 🎈 + after <&> 🎈");
  assert.equal(paragraphs[1].textContent, "Do not edit me");
  assert.match(strFromU8(edited[docPath]), /<w:b\/>/);
  for (const name of Object.keys(parts)) if (name !== docPath) assert.deepEqual(edited[name], parts[name]);
});

it("Word rejects ambiguous, missing, overlapping or cross-boundary replacements", () => {
  const source = createWord(["Text Text", "word\nbreak"]);
  assert.throws(() => editWord(source, [{ find: "Text", replace: "y", expectedCount: 1 }]), /matched 2/);
  assert.throws(() => editWord(source, [{ find: "wordbreak", replace: "y" }]), /matched 0/);
  assert.throws(
    () =>
      editWord(source, [
        { find: "Text", replace: "A" },
        { find: "ext", replace: "B" },
      ]),
    /overlap/,
  );
  assert.throws(() => editWord(source, [{ find: "Text", replace: "\x00" }]), /invalid XML/);
});

it("Excel edits typed values, inserts sorted rows/cells, preserves formatting, and treats formula-like strings literally", () => {
  const parts = unzipSync(example());
  parts[sheetPath] = strToU8(
    strFromU8(parts[sheetPath])
      .replace("<sheetData>", '<dimension ref="A1:B2"/><sheetData>')
      .replace('r="B1"', 'r="B1" s="2"'),
  );
  const { bytes } = editExcel(zipSync(parts), "Revenue & Cost", [
    { cell: "AA5", value: "=2+2" },
    { cell: "C3", value: false },
    { cell: "B2", value: null },
    { cell: "b1", value: 45.2 },
    { cell: "A3", value: "A & B" },
  ]);
  const edited = cells(bytes);
  assert.deepEqual(
    edited.map((c) => [c.getAttribute("r"), c.getAttribute("t"), c.textContent]),
    [
      ["A1", "inlineStr", "Item"],
      ["B1", "n", "45.2"],
      ["A2", "inlineStr", "A"],
      ["B2", null, ""],
      ["A3", "inlineStr", "A & B"],
      ["C3", "b", "0"],
      ["AA5", "inlineStr", "=2+2"],
    ],
  );
  assert.equal(edited[1].getAttribute("s"), "2");
  assert.match(strFromU8(unzipSync(bytes)[sheetPath]), /ref="A1:AA5"/);
});

it("Excel resolves the worksheet by its relationship, preserving a different sheet and existing formulas", () => {
  const parts = unzipSync(example());
  const other = parts[sheetPath];
  const book = "xl/workbook.xml",
    rels = "xl/_rels/workbook.xml.rels";
  parts[book] = strToU8(
    strFromU8(parts[book]).replace("</sheets>", '<sheet name="Sheet2" sheetId="2" r:id="rId5"/></sheets>'),
  );
  parts[rels] = strToU8(
    strFromU8(parts[rels]).replace(
      "</Relationships>",
      '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet4.xml"/></Relationships>',
    ),
  );
  const second = "xl/worksheets/sheet4.xml";
  parts[second] = strToU8(strFromU8(other).replace("<v>42</v>", "<f>SUM(D1:D4)</f><v>42</v>"));
  const source = zipSync(parts);
  const changed = unzipSync(editExcel(source, "Sheet2", [{ cell: "B2", value: "Yes" }]).bytes);
  assert.deepEqual(changed[sheetPath], other);
  assert.match(strFromU8(changed[second]), /<f>SUM\(D1:D4\)<\/f>/);
  assert.match(strFromU8(changed[second]), />Yes</);
  assert.throws(() => editExcel(source, "Sheet2", [{ cell: "B1", value: 5 }]), /[Ff]ormula/);
  assert.throws(() => editExcel(source, "Missing", [{ cell: "B1", value: 5 }]), /not found/);
});

it("Excel rejects duplicate, invalid, protected and merged targets", () => {
  const source = example();
  const apply = (file: Uint8Array, ...refs: string[]) =>
    editExcel(
      file,
      "Revenue & Cost",
      refs.map((cell) => ({ cell, value: 1 })),
    );
  assert.throws(() => apply(source, "B1", "b1"), /once/);
  for (const ref of ["A0", "XFE1", "A1048577", "A1:A2"]) assert.throws(() => apply(source, ref));
  for (const element of ["<sheetProtection/>", '<mergeCells><mergeCell ref="A1:B2"/></mergeCells>']) {
    const parts = unzipSync(source);
    parts[sheetPath] = strToU8(strFromU8(parts[sheetPath]).replace("</worksheet>", element + "</worksheet>"));
    assert.throws(() => apply(zipSync(parts), "B2"));
  }
});

it("Excel accepts a placeholder workbookProtection but respects a real structure lock", () => {
  const parts = unzipSync(example());
  const workbook = strFromU8(parts["xl/workbook.xml"]);
  const update = (element: string) => {
    parts["xl/workbook.xml"] = strToU8(workbook.replace("<sheets>", element + "<sheets>"));
    return editExcel(zipSync(parts), "Revenue & Cost", [{ cell: "B1", value: 40 }]);
  };
  assert.equal(cells(update("<workbookProtection/>").bytes)[1].textContent, "40");
  assert.throws(() => update('<workbookProtection lockStructure="1"/>'), /Protected/);
});

it("Office handling rejects damaged files, oversize input, macros, external links and DTDs", () => {
  const source = createWord(["Example"]);
  const apply = (file: Uint8Array) => editWord(file, [{ find: "Example", replace: "Result" }]);
  assert.throws(() => apply(Uint8Array.of(1, 2, 3)));
  assert.throws(() => apply(new Uint8Array(8 * 1024 * 1024 + 1)));
  const parts = unzipSync(source);
  const corrupt = zipSync(
    { ...parts, "word/media/unchanged.png": strToU8("fixture-image-data") },
    { level: 0 },
  );
  const offset = Buffer.from(corrupt).indexOf("fixture-image-data");
  assert.ok(offset > 0);
  corrupt[offset] ^= 1;
  assert.throws(() => apply(corrupt), /invalid Office ZIP/);
  assert.throws(() => apply(zipSync({ ...parts, "word/vbaProject.bin": new Uint8Array(3) })), /Macros/);
  const rels = strFromU8(parts["_rels/.rels"]).replace(
    "<Relationship ",
    '<Relationship TargetMode="External" ',
  );
  assert.throws(() => apply(zipSync({ ...parts, "_rels/.rels": strToU8(rels) })), /external/);
  parts[docPath] = strToU8("<!DOCTYPE document>" + strFromU8(parts[docPath]));
  assert.throws(() => apply(zipSync(parts)), /XML/);
});

it("MCP Office tools preview by default, enforce eTags, and save with conditional requests only after confirmation", async (t) => {
  let sealed = "";
  const env = {
    ACCESS_MODE: "write",
    ONEDRIVE_ROOT: "Demo",
    COOKIE_ENCRYPTION_KEY: "mock-office-key",
    OAUTH_KV: { put: async () => {} },
    AUTH_STATE: {
      idFromName: () => "mock",
      get: () => ({
        async fetch(url: string, init: RequestInit) {
          if (url.endsWith("/put-token")) sealed = JSON.parse(String(init.body)).sealed;
          return Response.json({ ok: true, found: true, value: sealed });
        },
      }),
    },
  } as unknown as Env;
  await storeTokenRecord(env, "owner", {
    access_token: "fixture",
    refresh_token: "fixture",
    scope: "Files.ReadWrite",
  });
  const server = new McpServer({ name: "office-test", version: "1" });
  registerOffice(server, () => ({ env, userId: "owner" }));
  const client = new Client({ name: "office-client", version: "1" });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await server.connect(a);
  await client.connect(b);
  t.after(async () => {
    await client.close();
    await server.close();
  });
  const call = (name: string, args: Record<string, unknown>) => client.callTool({ name, arguments: args });
  const root = { id: "folder", name: "Demo", folder: {}, parentReference: { driveId: "personal" } };
  const item = {
    id: "word",
    name: "file.docx",
    file: {},
    eTag: "v1",
    parentReference: { id: "folder", driveId: "personal" },
  };
  const writes: { headers: Headers; bytes: Uint8Array }[] = [];
  const saved = new Map<string, object>();
  t.mock.method(globalThis, "fetch", async (url: string, opts: RequestInit) => {
    const path = new URL(url).pathname;
    if (opts.method === "PUT") {
      writes.push({ headers: new Headers(opts.headers), bytes: opts.body as Uint8Array });
      const created = path.endsWith(":/expenses.xlsx:/content");
      const current = {
        ...item,
        eTag: "v2",
        size: writes.at(-1)!.bytes.length,
        ...(created ? { id: "book", name: "expenses.xlsx" } : {}),
      };
      saved.set(current.id, current);
      return Response.json({ id: current.id, eTag: current.eTag });
    }
    if (path.endsWith("root:/Demo")) return Response.json(root);
    if (path.endsWith("/items/word")) return Response.json(saved.get("word") ?? item);
    if (path.endsWith("/items/book")) return Response.json(saved.get("book"));
    if (path.endsWith("/items/word/content")) return new Response(createWord(["Before"]));
    throw new Error("Unexpected fixture request");
  });
  const edits = { itemId: "word", expectedETag: "v1", replacements: [{ find: "Before", replace: "After" }] };
  const preview = await call("edit_word_document", edits);
  assert.match(JSON.stringify(preview.content), /dryRun/);
  assert.equal(
    (await call("edit_word_document", { ...edits, confirmed: true, expectedETag: "old" })).isError,
    true,
  );
  assert.equal(writes.length, 0);
  assert.ok(!(await call("edit_word_document", { ...edits, confirmed: true })).isError);
  assert.equal(writes[0].headers.get("If-Match"), "v1");
  assert.ok(saved.has("word"));
  assert.equal(xml(unzipSync(writes[0].bytes)[docPath]).documentElement!.textContent, "After");
  const create = { name: "expenses.xlsx", rows: [[1, "Food"]], sheetName: "Expenses" };
  assert.ok(!(await call("create_excel_workbook", create)).isError);
  assert.equal(writes.length, 1);
  assert.ok(!(await call("create_excel_workbook", { ...create, confirmed: true })).isError);
  assert.equal(writes[1].headers.get("If-None-Match"), "*");
  assert.ok(saved.has("book"));
  assert.equal(cells(writes[1].bytes)[1].textContent, "Food");
  env.ACCESS_MODE = "read";
  assert.equal((await call("edit_word_document", { ...edits, confirmed: true })).isError, true);
  assert.equal(writes.length, 2);
});
