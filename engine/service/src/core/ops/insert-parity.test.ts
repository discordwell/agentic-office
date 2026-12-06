// doc.insert where Word allows it, each case through applyOps, as the neighbouring tests call it. Each write passes
// the guard and the hard checks, and rejecting the turn's revisions gives the base's paragraphs and properties back.
import type { CheckContext, DocState, OpEffect } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { checkDraft, storyPrints } from "../checks/index.ts";
import { verifyEffect } from "../guard/index.ts";
import { DEFAULT_LIMITS, mainDocumentPart } from "../opc/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, mainXml, open, reopen, STAMP, texts } from "./ops.fixture.ts";

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>' +
  '<w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/>' +
  '<w:basedOn w:val="Normal"/><w:next w:val="ListParagraph"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>';
const NUMBERING =
  '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
  '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
const heading = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr>${r(text)}</w:p>`;
const item = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${r(text)}</w:p>`;
const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const table = (...cells: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${cells.map(() => '<w:gridCol w:w="4000"/>').join("")}</w:tblGrid><w:tr>${cells.map(cell).join("")}</w:tr></w:tbl>`;
const FLOATING =
  '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" ' +
  'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="914400" cy="914400"/><wp:wrapSquare wrapText="bothSides"/>' +
  '<wp:docPr id="1" name="Map" descr="A map"/></wp:anchor></w:drawing></w:r>';

const BODY = [
  heading("Intro"),
  p(r("The clinic shall report every case.")),
  item("first"),
  item("second"),
  table(heading("Cell head"), p(r("Cell body"))),
  p(r("Between the tables.")),
  table(p(r("Second table"))),
  p(FLOATING),
  p(r("After the picture.")),
  p(r("The last words.")),
].join("");
const base = (): DocState => open({ body: BODY, styles: STYLES, numbering: NUMBERING });

/** Every text block declared, and the blocks the write inserted: a new table, its rows and cells. */
const ctx = (state: DocState, inserted: OpEffect["inserted"]): CheckContext => ({
  mode: "tracked",
  stamp: STAMP,
  limits: DEFAULT_LIMITS,
  declared: [
    ...texts(state).map((b) => ({ anchor: b.anchor, text: b.text })),
    ...inserted.map((i) => ({ anchor: i.anchor, text: i.text })),
  ],
  parts: [mainDocumentPart(state.doc)],
  decisions: [],
  comments: [],
});
const keys = (s: DocState) => revisionsOf(s.doc).entries.map((e) => e.key);
const prints = (s: DocState) =>
  storyPrints(s).map((x) => x.prints.map((y) => `${y.what}:${y.text}`));
const block = (s: DocState, text: string) => texts(s).find((b) => b.text === text);

/**
 * Applies ops in tracked mode: the guard and the hard checks silent, and Reject All gives the base back. In direct
 * mode the same ops leave no revision.
 */
function tracked(b: DocState, ops: readonly DocOp[]): DocState {
  expect(revisionsOf(applied(b, ops, "direct").next.doc).entries).toEqual([]);
  const out = applied(b, ops);
  const next = reopen(out.next);
  expect(verifyEffect(b, next, out.effect)).toEqual([]);
  const failing = checkDraft(b, next, [], ctx(next, out.effect.inserted)).flatMap((x) =>
    x.state === "fail" ? x.statements.map((s) => JSON.stringify(s)) : [],
  );
  expect(failing).toEqual([]);
  expect(prints(rejectRevisions(next, keys(next)))).toEqual(prints(b));
  return next;
}

const after = (anchor: AnchorId, text: string, like?: AnchorId): DocOp => ({
  op: "insert_blocks",
  where: "after",
  anchor,
  blocks: [like === undefined ? { text } : { text, like }],
});

describe("Word parity of doc.insert", () => {
  test("a paragraph inserted after one takes its style's next style, and a list item stays a list item", () => {
    const b = base();
    const next = tracked(b, [
      after(anchorOf(b, "Intro"), "Under the heading."),
      after(anchorOf(b, "second"), "third"),
    ]);
    const added = block(next, "Under the heading.");
    expect([added?.style, added?.kind, added?.list]).toEqual(["Normal", "paragraph", null]);
    expect(block(next, "third")?.list?.label).toBe("3.");
    const before = tracked(b, [
      {
        op: "insert_blocks",
        where: "before",
        anchor: anchorOf(b, "Intro"),
        blocks: [{ text: "Above." }],
      },
    ]);
    expect(block(before, "Above.")?.style).toBe("Heading 1");
  });

  test("an insert after a container's last paragraph may differ from it, and Reject gives the old paragraph back", () => {
    const b = base();
    const next = tracked(b, [
      after(anchorOf(b, "Cell head"), "Cell note.", anchorOf(b, "The clinic")),
      after(anchorOf(b, "The last words."), "Closing heading.", anchorOf(b, "Intro")),
    ]);
    const kinds = ["The last words.", "Closing heading."].map((t) => block(next, t)?.kind);
    expect(kinds).toEqual(["paragraph", "heading"]);
    // A cell's paragraph shows its table's style, so the cell's new last paragraph is read in the markup: it holds
    // the old mark with the like's properties (none) and records Heading 1.
    expect(mainXml(next)).toMatch(
      /Cell head<\/w:t><\/w:r><\/w:p><w:p><w:pPr><w:pPrChange [^>]*><w:pPr><w:pStyle w:val="Heading1"\/>/,
    );
  });

  test("a table may go at the end of a container or beside another table, with a paragraph between", () => {
    const b = base();
    const places = [
      ["The last words.", "after"],
      ["Between the tables.", "after"],
      ["Between the tables.", "before"],
      ["Cell body", "after"],
    ] as const;
    for (const [words, where] of places) {
      const op: DocOp = {
        op: "insert_blocks",
        where,
        anchor: anchorOf(b, words),
        blocks: [{ rows: [["a", "b"]] }],
      };
      const xml = mainXml(tracked(b, [op]));
      // No table touches another, ends a cell, or ends the body.
      expect([words, where, /<\/w:tbl>(<w:tbl>|<\/w:tc>|<w:sectPr)/.test(xml)]).toEqual([
        words,
        where,
        false,
      ]);
    }
  });

  test("an insert before a paragraph that follows a floating picture is placed after the picture's paragraph", () => {
    const b = base();
    const next = tracked(b, [
      {
        op: "insert_blocks",
        where: "before",
        anchor: anchorOf(b, "After the picture."),
        blocks: [{ text: "New." }],
      },
    ]);
    const shown = texts(next).map((x) => x.text);
    expect(shown.indexOf("New.")).toBe(shown.indexOf("After the picture.") - 1);
    expect(mainXml(next)).toMatch(/<\/wp:anchor><\/w:drawing><\/w:r><\/w:p><w:p>.*New\./);
  });
});
