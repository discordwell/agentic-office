// Headers and footers that stay as they are: one that holds only a picture, and every one of a document whose editing
// Word restricts.
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { mintInitialAnchors } from "../anchors/mint.ts";
import { applyIn, blocksOf, p, r } from "../comments/stories.fixture.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { entropy } from "../wml/seeded.fixture.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS = `xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"`;
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const LOGO =
  '<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="Logo"/></wp:inline></w:drawing></w:r>';

interface Pack {
  /** The body's paragraphs, before its last w:sectPr. */
  readonly body: string;
  /** The body's last w:sectPr's children. */
  readonly sect: string;
  /** [file, "header" or "footer", inner XML]: related as rH1, rH2 and on in this order. */
  readonly parts: readonly (readonly [string, "header" | "footer", string])[];
  /** w:settings' children, or no settings part. */
  readonly settings?: string;
}

function pack(o: Pack): DocState {
  const decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const types = o.parts.map(
    ([f, k]) => `<Override PartName="/word/${f}" ContentType="${ML}.${k}+xml"/>`,
  );
  const rels = o.parts.map(
    ([f, k], i) => `<Relationship Id="rH${i + 1}" Type="${REL}/${k}" Target="${f}"/>`,
  );
  if (o.settings !== undefined) {
    types.push(`<Override PartName="/word/settings.xml" ContentType="${ML}.settings+xml"/>`);
    rels.push(`<Relationship Id="rS" Type="${REL}/settings" Target="settings.xml"/>`);
  }
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8(
      `${decl}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ML}.document.main+xml"/>${types.join("")}</Types>`,
    ),
    "_rels/.rels": strToU8(
      `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
    ),
    "word/document.xml": strToU8(
      `${decl}<w:document ${NS}><w:body>${o.body}<w:sectPr>${o.sect}</w:sectPr></w:body></w:document>`,
    ),
    "word/_rels/document.xml.rels": strToU8(
      `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`,
    ),
  };
  for (const [f, k, inner] of o.parts) {
    const root = k === "header" ? "w:hdr" : "w:ftr";
    files[`word/${f}`] = strToU8(`${decl}<${root} ${NS}>${inner}</${root}>`);
  }
  if (o.settings !== undefined)
    files["word/settings.xml"] = strToU8(`${decl}<w:settings ${NS}>${o.settings}</w:settings>`);
  const opened = openPackage(
    zipSync(files, { level: 6, mtime: new Date("2026-01-01T00:00:00Z") }),
    DEFAULT_LIMITS,
  );
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, entropy(9)) };
}

const ref = (kind: "header" | "footer", type: string, n: number): string =>
  `<w:${kind}Reference w:type="${type}" r:id="rH${n}"/>`;
const firstAnchor = (s: DocState, scope: "hdr1" | "hdr2" | "ftr1") => {
  const b = blocksOf(s, scope)[0];
  if (b === undefined) throw new Error(`${scope} shows no block`);
  return b.anchor;
};
const edit = (anchor: AnchorId, expect: string, replace: string): DocOp => ({
  op: "replace_text",
  anchor,
  expect,
  replace,
});

describe("what the document itself protects, under a policy that protects nothing", () => {
  const RESTRICT = '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>';
  const memo = (settings?: string, header = p(r("Agreement · Thornleigh"))): DocState =>
    pack({
      body: p(r("Thornleigh cleans the offices.")),
      sect: ref("header", "default", 1) + ref("footer", "default", 2),
      parts: [
        ["header1.xml", "header", header],
        ["footer1.xml", "footer", p(r("Minutes of 9 March 2027"))],
      ],
      ...(settings === undefined ? {} : { settings }),
    });

  it("a document that restricts editing refuses every header and footer edit, and says why", () => {
    const s = memo(RESTRICT);
    for (const [scope, from] of [
      ["hdr1", "Thornleigh"],
      ["ftr1", "9 March"],
    ] as const) {
      const out = applyIn(s, [edit(firstAnchor(s, scope), from, "x")]);
      expect(out.ok ? null : out.reason).toMatchObject({
        code: "protected_part",
        part: "restricted_editing",
      });
    }
  });

  it("protection that only tracks changes, or is not enforced, leaves headers open", () => {
    for (const settings of [
      '<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>',
      '<w:documentProtection w:edit="readOnly" w:enforcement="0"/>',
    ]) {
      const s = memo(settings);
      const out = applyIn(s, [edit(firstAnchor(s, "hdr1"), "Thornleigh", "Glenhurst")]);
      expect(out.ok).toBe(true);
    }
  });

  it("a header that holds only a picture is a letterhead, refused; a footer with words beside it stays open", () => {
    const s = memo(undefined, p(LOGO));
    const into: DocOp = {
      op: "insert_blocks",
      where: "after",
      anchor: firstAnchor(s, "hdr1"),
      blocks: [{ text: "Glenhurst" }],
    };
    const out = applyIn(s, [into]);
    expect(out.ok ? null : out.reason).toMatchObject({
      code: "protected_part",
      part: "letterhead",
    });
    const footer = applyIn(s, [edit(firstAnchor(s, "ftr1"), "9 March", "13 April")]);
    expect(footer.ok).toBe(true);
  });
});
