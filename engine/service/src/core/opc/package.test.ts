import { strToU8, zipSync } from "fflate";
import { describe, expect, test } from "vitest";
import type { OpenDocument, OpenLimits } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { contentTypeOf } from "./content-types.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import {
  changedParts,
  mainDocumentPart,
  openPackage,
  packagePart,
  packageParts,
  partBytes,
  relationshipsOf,
  savePackage,
} from "./package.ts";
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

type Files = Record<string, string | Uint8Array | null>;
function docx(over: Files = {}): Uint8Array {
  const files: Files = {
    "[Content_Types].xml": types(),
    "_rels/.rels": rels(OFFICE),
    "word/document.xml": DOC,
    "word/_rels/document.xml.rels": rels(
      `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${R}/image" Target="media/image1.png"/><Relationship Id="rId3" Type="${R}/hyperlink" Target="https://example.org/" TargetMode="External"/>`,
    ),
    "word/styles.xml": STYLES,
    "word/media/image1.png": PNG,
    ...over,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, value] of Object.entries(files))
    if (value !== null) entries[name] = typeof value === "string" ? strToU8(value) : value;
  return zipSync(entries, { level: 6, mtime: new Date(2020, 0, 1) });
}

function open(bytes: Uint8Array, limits: OpenLimits = DEFAULT_LIMITS): OpenDocument {
  const r = openPackage(bytes, limits);
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return r.doc;
}

/** Each entry's raw local record, by name, read straight from the central directory. */
function records(zip: Uint8Array): Map<string, string> {
  const v = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const end = zip.length - 22;
  const out = new Map<string, string>();
  let p = v.getUint32(end + 16, true);
  for (let k = v.getUint16(end + 10, true); k > 0; k--) {
    const nameLength = v.getUint16(p + 28, true);
    const at = v.getUint32(p + 42, true);
    const length =
      30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true) + v.getUint32(p + 20, true);
    out.set(
      String.fromCharCode(...zip.subarray(p + 46, p + 46 + nameLength)),
      zip.subarray(at, at + length).join(),
    );
    p += 46 + nameLength + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return out;
}

/** The archive with its first entry's local header declaring an extra field of this many bytes. */
function withLocalExtraLength(zip: Uint8Array, length: number): Uint8Array {
  new DataView(zip.buffer, zip.byteOffset, zip.byteLength).setUint16(28, length, true);
  return zip;
}

const DOC_PART = "/word/document.xml" as PartName;

describe("the package layer", () => {
  test("a package opened and saved with no edit is the same bytes", () => {
    const bytes = docx();
    expect(savePackage(open(bytes))).toEqual(bytes);
  });

  test("rewriting one part leaves every other entry's raw bytes as they were", () => {
    const bytes = docx();
    const doc = open(bytes);
    const text = packagePart(doc, DOC_PART)?.xml?.text ?? "";
    const edited = text.replace("Hello </w:t>", "Hello </w:t></w:r><w:r><w:t>world</w:t>");
    const r = replaceParts(doc, [{ part: DOC_PART, text: edited }]);
    if (!r.ok) throw new Error(r.refusal.detail);
    expect(changedParts(r.doc)).toEqual([DOC_PART]);
    const saved = savePackage(r.doc);
    const before = records(bytes);
    const after = records(saved);
    expect([...after.keys()]).toEqual([...before.keys()]);
    const differing = [...before].filter(([name, record]) => after.get(name) !== record);
    expect(differing.map(([name]) => name)).toEqual(["word/document.xml"]);
    expect(packagePart(open(saved), DOC_PART)?.xml?.text).toBe(edited);
  });

  test("the same bytes opened again are the document they opened as, and what differs is opened anew", () => {
    const bytes = docx();
    const doc = open(bytes);
    expect(open(bytes.slice())).toBe(doc);
    expect(openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet", "wordprocessing"])).toEqual({ ok: true, doc });
    // Other limits, other kinds and other bytes of the same length each have an answer of their own.
    expect(open(bytes, { ...DEFAULT_LIMITS, maxEntries: 9 })).not.toBe(doc);
    expect(openPackage(bytes, { ...DEFAULT_LIMITS, maxEntries: 2 }).ok).toBe(false);
    expect(openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]).ok).toBe(false);
    const other = docx({ "word/document.xml": DOC.replace("Hello", "Jello") });
    expect(packagePart(open(other), DOC_PART)?.xml?.text).toContain("Jello");
    // The caller's own bytes, written over since, are not those the document was opened from.
    bytes.fill(0);
    expect(openPackage(bytes, DEFAULT_LIMITS).ok).toBe(false);
    expect(packagePart(doc, DOC_PART)?.xml?.text).toBe(DOC);
  });

  test("an empty folder entry is no part, and a save carries it as it was", () => {
    const bytes = docx({ "word/": new Uint8Array(0) });
    const doc = open(bytes);
    expect(packageParts(doc).map((p) => p.name)).not.toContain("/word/");
    expect(packagePart(doc, "/word/")).toBeUndefined();
    const r = replaceParts(doc, [{ part: DOC_PART, text: `${DECL}<w:document xmlns:w="${W}"/>` }]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const before = records(bytes);
    expect(records(savePackage(r.doc)).get("word/")).toBe(before.get("word/"));
    expect(savePackage(doc)).toEqual(bytes);
  });

  test("an edit that leaves a part's text as it was writes nothing", () => {
    const bytes = docx();
    const doc = open(bytes);
    const r = replaceParts(doc, [
      { part: DOC_PART, text: packagePart(doc, DOC_PART)?.xml?.text ?? "" },
    ]);
    expect(r.ok && r.doc).toBe(doc);
    expect(savePackage(doc)).toEqual(bytes);
  });

  test("an edit that would save a part that is not well-formed is refused", () => {
    const r = replaceParts(open(docx()), [
      { part: DOC_PART, text: `${DECL}<w:document xmlns:w="${W}">` },
    ]);
    expect(r.ok ? "written" : r.refusal.reason).toBe("xml_malformed");
  });

  test("an added part and its content type are read back after a save", () => {
    const doc = open(docx());
    const r = replaceParts(doc, [
      { part: "/word/extra.xml" as PartName, text: `${DECL}<x:extra xmlns:x="urn:x"/>` },
      {
        part: "/[Content_Types].xml" as PartName,
        text: types(
          '<Override PartName="/word/extra.xml" ContentType="application/vnd.example.extra+xml"/>',
        ),
      },
    ]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const reopened = open(savePackage(r.doc));
    const extra = packagePart(reopened, "/word/extra.xml");
    expect(extra?.contentType).toBe("application/vnd.example.extra+xml");
    expect(extra?.xml?.text).toBe(`${DECL}<x:extra xmlns:x="urn:x"/>`);
  });

  test("an SVG picture is opaque media: a document type declaration in it does not refuse the document", () => {
    const svg = `<?xml version="1.0"?>\n<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">\n<svg xmlns="http://www.w3.org/2000/svg"/>`;
    const bytes = docx({
      "[Content_Types].xml": types('<Default Extension="svg" ContentType="image/svg+xml"/>'),
      "word/media/image1.svg": svg,
    });
    const doc = open(bytes);
    const picture = packagePart(doc, "/word/media/image1.svg");
    expect(picture?.contentType).toBe("image/svg+xml");
    expect(picture?.xml).toBeNull();
    const read = partBytes(doc, "/word/media/image1.svg");
    expect(read?.ok === true && [...read.bytes]).toEqual([...strToU8(svg)]);
    expect(savePackage(doc)).toEqual(bytes);
  });

  test("a whole document that Word takes in as it opens this one is kept as its bytes, though its type names it as XML", () => {
    const chunk = docx();
    const bytes = docx({
      "[Content_Types].xml": types(`<Override PartName="/word/chunk1.docx" ContentType="${MAIN}"/>`),
      "word/chunk1.docx": chunk,
      "word/_rels/document.xml.rels": rels(`<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/><Relationship Id="rId4" Type="${R}/aFChunk" Target="chunk1.docx"/>`),
    });
    const doc = open(bytes);
    expect(packagePart(doc, "/word/chunk1.docx")?.xml).toBeNull();
    const read = partBytes(doc, "/word/chunk1.docx");
    expect(read?.ok === true && [...read.bytes]).toEqual([...chunk]);
    expect(savePackage(doc)).toEqual(bytes);
  });

  test("the registry finds parts by equivalent names and resolves relationships", () => {
    const doc = open(docx());
    expect(mainDocumentPart(doc)).toBe(DOC_PART);
    expect(packagePart(doc, "/WORD/Styles.XML")?.name).toBe("/word/styles.xml");
    const fromMain = relationshipsOf(doc, DOC_PART).map((r) => [r.id, r.part, r.external]);
    expect(fromMain).toEqual([
      ["rId1", "/word/styles.xml", false],
      ["rId2", "/word/media/image1.png", false],
      ["rId3", null, true],
    ]);
    expect(packagePart(doc, "/word/media/image1.png")?.contentType).toBe("image/png");
    const png = partBytes(doc, "/word/media/image1.png");
    expect(png?.ok === true && [...png.bytes]).toEqual([...PNG]);
  });

  test("an external relationship that says neither its name nor where it leads, as Google Sheets writes one for a pivot table, is passed over", () => {
    const bare = `<Relationship Type="${R}/externalLinkPath" TargetMode="External"/>`;
    const bytes = docx({
      "word/_rels/document.xml.rels": rels(
        `${bare}<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>`,
      ),
    });
    const doc = open(bytes);
    expect(relationshipsOf(doc, DOC_PART).map((r) => [r.id, r.part])).toEqual([
      ["rId1", "/word/styles.xml"],
    ]);
    expect(savePackage(doc)).toEqual(bytes);
  });

  test("relationship targets resolve against their source part, and part names compare as the standard says", () => {
    const source = "/word/document.xml" as PartName;
    expect(resolveTarget(source, "../customXml/item1.xml")).toBe("/customXml/item1.xml");
    expect(resolveTarget(source, "/word/./media/a.png")).toBe("/word/media/a.png");
    expect(resolveTarget(source, "../../x.xml")).toBeNull();
    expect(resolveTarget(null, "word/document.xml#frag")).toBe("/word/document.xml");
    expect(partKey("/word/%64ocument.XML")).toBe(partKey("/Word/document.xml"));
  });

  const big = `${DECL}<big>${"<a/>".repeat(80_000)}</big>`;
  const refusals: readonly {
    what: string;
    reason: string;
    bytes: Uint8Array;
    limits?: OpenLimits;
  }[] = [
    {
      what: "a package with no content types",
      reason: "missing_part",
      bytes: docx({ "[Content_Types].xml": null }),
    },
    {
      what: "a package with no relationships",
      reason: "missing_part",
      bytes: docx({ "_rels/.rels": null }),
    },
    {
      what: "a package with no main document part",
      reason: "missing_part",
      bytes: docx({ "word/document.xml": null }),
    },
    {
      what: "a package with no officeDocument relationship",
      reason: "unsupported_main_part",
      bytes: docx({
        "_rels/.rels": rels(
          `<Relationship Id="rId9" Type="${R}/extended-properties" Target="docProps/app.xml"/>`,
        ),
      }),
    },
    {
      what: "a spreadsheet",
      reason: "unsupported_main_part",
      bytes: docx({
        "[Content_Types].xml": types().replace(
          MAIN,
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        ),
      }),
    },
    {
      what: "a main document that is not well-formed",
      reason: "xml_malformed",
      bytes: docx({ "word/document.xml": DOC.replace("</w:body>", "") }),
    },
    {
      what: "a relationships part with a repeated id",
      reason: "xml_malformed",
      bytes: docx({ "_rels/.rels": rels(OFFICE + OFFICE) }),
    },
    {
      what: "a part with bytes that are not UTF-8",
      reason: "xml_malformed",
      bytes: docx({ "word/styles.xml": Uint8Array.from([0x3c, 0x61, 0xff, 0x2f, 0x3e]) }),
    },
    {
      what: "a document type declaration in the styles",
      reason: "doctype_present",
      bytes: docx({
        "word/styles.xml": `${DECL}<!DOCTYPE w:styles [<!ENTITY a "aaaa">]><w:styles xmlns:w="${W}">&a;</w:styles>`,
      }),
    },
    {
      what: "a local header whose extra field runs past the archive",
      reason: "zip_malformed",
      bytes: withLocalExtraLength(docx(), 0xffff),
    },
    {
      what: "a cut archive",
      reason: "zip_malformed",
      bytes: docx().subarray(0, docx().length - 30),
    },
    {
      what: "two entries that are one part",
      reason: "duplicate_part_name",
      bytes: docx({ "word/Document.xml": DOC }),
    },
    {
      what: "a folder entry that holds data",
      reason: "folder_entry",
      bytes: docx({ "word/media/": STYLES }),
    },
    {
      what: "an absolute entry name",
      reason: "path_traversal",
      bytes: docx({ "/evil.xml": STYLES }),
    },
    {
      what: "an entry outside the package",
      reason: "path_traversal",
      bytes: docx({ "../evil.xml": STYLES }),
    },
    {
      what: "more entries than the limit",
      reason: "too_large",
      bytes: docx(),
      limits: { ...DEFAULT_LIMITS, maxEntries: 5 },
    },
    {
      what: "a part above the size limit",
      reason: "too_large",
      bytes: docx(),
      limits: { ...DEFAULT_LIMITS, maxPartBytes: 300 },
    },
    {
      what: "a part above the ratio limit",
      reason: "ratio_exceeded",
      bytes: docx({ "word/big.xml": big }),
    },
  ];
  test.each(refusals)("$what is refused as $reason", ({ reason, bytes, limits }) => {
    const r = openPackage(bytes, limits ?? DEFAULT_LIMITS);
    expect(r.ok ? "opened" : r.refusal.reason).toBe(reason);
  });

  test.each([4, 9, 20])(
    "an entry damaged at byte %i of its data is refused as a malformed archive",
    (k) => {
      const bytes = docx();
      const name = [...strToU8("word/document.xml")].join();
      let at = 0;
      while (bytes.subarray(at, at + 17).join() !== name) at++;
      const damaged = bytes.slice();
      damaged[at + 17 + k] = (damaged[at + 17 + k] ?? 0) ^ 0x5a;
      const r = openPackage(damaged, DEFAULT_LIMITS);
      expect(r.ok ? "opened" : r.refusal.reason).toBe("zip_malformed");
    },
  );

  test.each([
    ["words before its root", strToU8(`======= ./a.xml =======\n${DOC}`)],
    ["bytes that are no text", Uint8Array.from([0, 5, 0x16, 7, 0xff, 0xfe, 0, 2])],
    ["a document type declaration", strToU8(`<!DOCTYPE a><a/>`)],
  ])("a part that nothing leads to and that holds %s is carried through a save as it is", (_, bytes) => {
    const r = openPackage(docx({ "left.xml": bytes }), DEFAULT_LIMITS);
    if (!r.ok) throw new Error(r.refusal.detail);
    const again = openPackage(savePackage(r.doc), DEFAULT_LIMITS);
    expect(again.ok && partBytes(again.doc, "/left.xml" as PartName)).toEqual({ ok: true, bytes });
    expect(openPackage(docx({ "word/styles.xml": bytes }), DEFAULT_LIMITS).ok).toBe(false);
    expect(openPackage(docx({ "word/_rels/left.xml.rels": bytes }), DEFAULT_LIMITS).ok).toBe(false);
  });

  test.each([-1, 1])("an entry that inflates to another size than it declares, by %i, is refused as a malformed archive", (by) => {
    const bytes = docx();
    const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const central = v.getUint32(bytes.length - 6, true);
    const local = v.getUint32(central + 42, true);
    const size = v.getUint32(central + 24, true) + by;
    v.setUint32(central + 24, size, true);
    v.setUint32(local + 22, size, true);
    const r = openPackage(bytes, DEFAULT_LIMITS);
    expect(r.ok ? "opened" : r.refusal.detail).toMatch(/^entry "[^"]+" inflates (?:past its declared|to) \d+ bytes/u);
  });

  test("a part's content type comes from its own entry before its extension's default", () => {
    const doc = open(docx());
    expect(packagePart(doc, DOC_PART)?.contentType).toBe(MAIN);
    expect(
      contentTypeOf(
        { defaults: new Map([["xml", "application/xml"]]), named: new Map() },
        "/a/b.XML" as PartName,
      ),
    ).toBe("application/xml");
  });
});
