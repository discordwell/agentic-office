import { strToU8, zipSync } from "fflate";
import { expect, test } from "vitest";
import type { OpenDocument, OpenLimits } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { DEFAULT_LIMITS } from "./limits.ts";
import { mainDocumentPart, openPackage, packagePart, packageParts, partBytes, type PartEdit, relationshipsOf, savePackage } from "./package.ts";
import { partKey, resolveTarget } from "./part-name.ts";
import { replaceParts } from "./replace.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const types = (more = ""): string =>
  `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${MAIN}"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>${more}</Types>`;
const rels = (body: string): string =>
  `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
const OFFICE = `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`;
const DOC = `${DECL}<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t xml:space="preserve">Hello </w:t></w:r></w:p></w:body></w:document>`;
const STYLES = `${DECL}<w:styles xmlns:w="${W}"/>`;
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4]);

const DOC_PART = "/word/document.xml" as PartName;
const STYLES_REL = `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>`;

function docx(over: Record<string, string | Uint8Array | null> = {}): Uint8Array {
  const files = {
    "[Content_Types].xml": types(),
    "_rels/.rels": rels(OFFICE),
    "word/document.xml": DOC,
    "word/_rels/document.xml.rels": rels(
      `${STYLES_REL}<Relationship Id="rId2" Type="${R}/image" Target="media/image1.png"/><Relationship Id="rId3" Type="${R}/hyperlink" Target="https://example.org/" TargetMode="External"/>`,
    ),
    "word/styles.xml": STYLES,
    "word/media/image1.png": PNG,
    ...over,
  };
  const entries = Object.entries(files).flatMap(([name, value]) => (value === null ? [] : [[name, typeof value === "string" ? strToU8(value) : value]]));
  return zipSync(Object.fromEntries(entries), { level: 6, mtime: new Date(2020, 0, 1) });
}

function open(bytes: Uint8Array, limits: OpenLimits = DEFAULT_LIMITS): OpenDocument {
  const r = openPackage(bytes, limits);
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return r.doc;
}

const why = (bytes: Uint8Array, limits: Partial<OpenLimits> = {}): string => ((r) => (r.ok ? "opened" : r.refusal.reason))(openPackage(bytes, { ...DEFAULT_LIMITS, ...limits }));

function saved(doc: OpenDocument, ...edits: PartEdit[]): Uint8Array {
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
}

const bytesOf = (doc: OpenDocument, part: string): Uint8Array | null => ((r) => (r?.ok === true ? r.bytes : null))(partBytes(doc, part as PartName));

/** Each entry's raw local record, by name, read straight from the central directory. */
function records(zip: Uint8Array): Map<string, string> {
  const v = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const out = new Map<string, string>();
  for (let k = v.getUint16(zip.length - 12, true), p = v.getUint32(zip.length - 6, true); k > 0; k--) {
    const [name, at] = [v.getUint16(p + 28, true), v.getUint32(p + 42, true)];
    const length = 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true) + v.getUint32(p + 20, true);
    out.set(String.fromCharCode(...zip.subarray(p + 46, p + 46 + name)), zip.subarray(at, at + length).join());
    p += 46 + name + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return out;
}

test("a package saved with no edit is the same bytes, and an edit of one part leaves every other entry's as they were, an empty folder's too", () => {
  const bytes = docx({ "word/": new Uint8Array(0) });
  const doc = open(bytes);
  expect(savePackage(doc)).toEqual(bytes);
  expect([packageParts(doc).some((p) => p.name === "/word/"), packagePart(doc, "/word/")]).toEqual([false, undefined]);
  const text = DOC.replace("Hello </w:t>", "Hello </w:t></w:r><w:r><w:t>world</w:t>");
  const now = saved(doc, { part: DOC_PART, text });
  const [before, after] = [records(bytes), records(now)];
  expect([...after.keys()]).toEqual([...before.keys()]);
  expect([...before].flatMap(([name, record]) => (after.get(name) === record ? [] : [name]))).toEqual(["word/document.xml"]);
  expect(packagePart(open(now), DOC_PART)?.xml?.text).toBe(text);
});

test("the same bytes opened again are the document they opened as, and what differs is opened anew", () => {
  const bytes = docx();
  const doc = open(bytes);
  expect(open(bytes.slice())).toBe(doc);
  expect(openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet", "wordprocessing"])).toEqual({ ok: true, doc });
  // Other limits, other kinds and other bytes of the same length each have an answer of their own.
  expect(open(bytes, { ...DEFAULT_LIMITS, maxEntries: 9 })).not.toBe(doc);
  expect([why(bytes, { maxEntries: 2 }), openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]).ok]).toEqual(["too_large", false]);
  expect(packagePart(open(docx({ "word/document.xml": DOC.replace("Hello", "Jello") })), DOC_PART)?.xml?.text).toContain("Jello");
  // The caller's own bytes, written over since, are not those the document was opened from.
  bytes.fill(0);
  expect(why(bytes)).toBe("zip_malformed");
  expect(packagePart(doc, DOC_PART)?.xml?.text).toBe(DOC);
});

test("an added part and its content type are read back after a save, and one that is not well-formed is not written", () => {
  const extra = `${DECL}<x:extra xmlns:x="urn:x"/>`;
  const named = types('<Override PartName="/word/extra.xml" ContentType="application/vnd.example.extra+xml"/>');
  const part = packagePart(open(saved(open(docx()), { part: "/word/extra.xml" as PartName, text: extra }, { part: "/[Content_Types].xml" as PartName, text: named })), "/word/extra.xml");
  expect([part?.contentType, part?.xml?.text]).toEqual(["application/vnd.example.extra+xml", extra]);
  const r = replaceParts(open(docx()), [{ part: DOC_PART, text: `${DECL}<w:document xmlns:w="${W}">` }]);
  expect(r.ok ? "written" : r.refusal.reason).toBe("xml_malformed");
});

test("what is no part of the document's own text is kept as its bytes: a picture in SVG with a document type, a whole document that Word takes in, a part that nothing leads to", () => {
  const svg = strToU8(`<?xml version="1.0"?>\n<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">\n<svg xmlns="http://www.w3.org/2000/svg"/>`);
  const chunk = `${STYLES_REL}<Relationship Id="rId4" Type="${R}/aFChunk" Target="chunk1.docx"/>`;
  const left = [strToU8(`======= ./a.xml =======\n${DOC}`), Uint8Array.from([0, 5, 0x16, 7, 0xff, 0xfe, 0, 2]), strToU8("<!DOCTYPE a><a/>")];
  const kept: [string, Uint8Array, string, string?][] = [
    ["word/media/image1.svg", svg, '<Default Extension="svg" ContentType="image/svg+xml"/>'],
    ["word/chunk1.docx", docx(), `<Override PartName="/word/chunk1.docx" ContentType="${MAIN}"/>`, chunk],
    ...left.map((bytes): [string, Uint8Array, string] => ["left.xml", bytes, ""]),
  ];
  for (const [name, bytes, type, links] of kept) {
    const file = docx({ "[Content_Types].xml": types(type), [name]: bytes, ...(links && { "word/_rels/document.xml.rels": rels(links) }) });
    const doc = open(file);
    expect([bytesOf(doc, `/${name}`), savePackage(doc)], name).toEqual([bytes, file]);
    if (name !== "left.xml") expect(packagePart(doc, `/${name}`)?.xml, name).toBeNull();
  }
  for (const bytes of left) expect(why(docx({ "word/styles.xml": bytes }))).not.toBe("opened");
});

test("a part is found by any name that is the same to the standard, and its links lead where they say, but for one with neither name nor target, as Google Sheets writes one", () => {
  const bare = `<Relationship Type="${R}/externalLinkPath" TargetMode="External"/>`;
  const doc = open(docx());
  expect([mainDocumentPart(doc), packagePart(doc, "/WORD/Styles.XML")?.name, packagePart(doc, "/word/media/image1.png")?.contentType]).toEqual([DOC_PART, "/word/styles.xml", "image/png"]);
  expect(bytesOf(doc, "/word/media/image1.png")).toEqual(PNG);
  expect(relationshipsOf(doc, DOC_PART).map((r) => [r.id, r.part, r.external])).toEqual([["rId1", "/word/styles.xml", false], ["rId2", "/word/media/image1.png", false], ["rId3", null, true]]);
  const sheets = docx({ "word/_rels/document.xml.rels": rels(`${bare}${STYLES_REL}`) });
  expect(relationshipsOf(open(sheets), DOC_PART).map((r) => [r.id, r.part])).toEqual([["rId1", "/word/styles.xml"]]);
  expect(savePackage(open(sheets))).toEqual(sheets);
  const targets = ["../customXml/item1.xml", "/word/./media/a.png", "../../x.xml"].map((target) => resolveTarget(DOC_PART, target));
  expect([...targets, resolveTarget(null, "word/document.xml#frag")]).toEqual(["/customXml/item1.xml", "/word/media/a.png", null, "/word/document.xml"]);
  expect(partKey("/word/%64ocument.XML")).toBe(partKey("/Word/document.xml"));
});

/** The archive with a number of its first entry changed: the length of the extra field its local header declares, or the size that both headers do. */
function declaring(field: "extra" | "size"): Uint8Array {
  const zip = docx();
  const v = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const central = v.getUint32(zip.length - 6, true);
  const size = v.getUint32(central + 24, true) + 1;
  if (field === "extra") v.setUint16(28, 0xffff, true);
  else for (const at of [central + 24, v.getUint32(central + 42, true) + 22]) v.setUint32(at, size, true);
  return zip;
}

/** The archive with one byte of its main part's data changed. */
function damaged(k: number): Uint8Array {
  const zip = docx();
  const at = Buffer.from(zip).indexOf("word/document.xml") + 17 + k;
  zip[at] = (zip[at] ?? 0) ^ 0x5a;
  return zip;
}

const SHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const refused: readonly [what: string, reason: string, bytes: Uint8Array, limits?: Partial<OpenLimits>][] = [
  ["no content types", "missing_part", docx({ "[Content_Types].xml": null })],
  ["no relationships", "missing_part", docx({ "_rels/.rels": null })],
  ["no main document part", "missing_part", docx({ "word/document.xml": null })],
  ["no officeDocument relationship", "unsupported_main_part", docx({ "_rels/.rels": rels(`<Relationship Id="rId9" Type="${R}/extended-properties" Target="docProps/app.xml"/>`) })],
  ["a spreadsheet", "unsupported_main_part", docx({ "[Content_Types].xml": types().replace(MAIN, SHEET) })],
  ["a main document that is not well-formed", "xml_malformed", docx({ "word/document.xml": DOC.replace("</w:body>", "") })],
  ["a repeated relationship id", "xml_malformed", docx({ "_rels/.rels": rels(OFFICE + OFFICE) })],
  ["bytes that are not UTF-8", "xml_malformed", docx({ "word/styles.xml": Uint8Array.from([0x3c, 0x61, 0xff, 0x2f, 0x3e]) })],
  ["a document type in the styles", "doctype_present", docx({ "word/styles.xml": `${DECL}<!DOCTYPE w:styles [<!ENTITY a "aaaa">]><w:styles xmlns:w="${W}">&a;</w:styles>` })],
  ["an extra field that runs past the archive", "zip_malformed", declaring("extra")],
  ["an entry of another size than it declares", "zip_malformed", declaring("size")],
  ["a damaged byte", "zip_malformed", damaged(4)],
  ["a damaged byte further on", "zip_malformed", damaged(20)],
  ["a cut archive", "zip_malformed", docx().subarray(0, -30)],
  ["two entries that are one part", "duplicate_part_name", docx({ "word/Document.xml": DOC })],
  ["a folder entry that holds data", "folder_entry", docx({ "word/media/": STYLES })],
  ["an absolute entry name", "path_traversal", docx({ "/evil.xml": STYLES })],
  ["an entry outside the package", "path_traversal", docx({ "../evil.xml": STYLES })],
  ["more entries than the limit", "too_large", docx(), { maxEntries: 5 }],
  ["a part above the size limit", "too_large", docx(), { maxPartBytes: 300 }],
  ["a part above the ratio limit", "ratio_exceeded", docx({ "word/big.xml": `${DECL}<big>${"<a/>".repeat(80_000)}</big>` })],
];
test("a package that is none, is damaged or is too large is refused with the reason", () => {
  expect(refused.map(([what, , bytes, limits]) => [what, why(bytes, limits)])).toEqual(refused.map(([what, reason]) => [what, reason]));
});
