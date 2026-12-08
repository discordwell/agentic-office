// The read side on shapes the generator does not write: fields across runs and paragraphs, hidden text, revisions
// of every kind, a paragraph a pending change deletes whole, note numbers by reference order, another prefix for
// the main namespace, markup compatibility, merged cells, table rows with pending changes, list labels in computed
// formats and one that is not, and search hits that name the span doc.edit changes.
import type { DocState, SearchQuery, TextBlock, ViewContext } from "@agentic-office/contracts";
import type { AnchorId, DraftRev, Entropy, FileId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { mintInitialAnchors } from "../anchors/index.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { unsafeShape } from "../revisions/read/index.ts";
import { docx, p, r, type FixtureParts } from "../wml/docx.fixture.ts";
import { foldText, project, resolveSpan, search, sourceSpan, type Span } from "./index.ts";
import {
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
} from "@agentic-office/contracts";

let state = 7;
const ENTROPY: Entropy = {
  bytes: (n) =>
    Uint8Array.from({ length: n }, () => {
      state = (Math.imul(state, 1103515245) + 12345) >>> 0;
      return state >>> 24;
    }),
};
const VIEW: ViewContext = {
  file: "f" as FileId,
  name: "read.docx",
  draft: 0 as DraftRev,
  mode: "tracked",
  viewer: { principal: "u", kind: "agent", author: "ao agent (Dana Okafor)" },
  policy: {
    modeOf: () => "tracked",
    protectedParts: () => [],
    docArm: () => CONTROL_SWITCHES,
    sheetView: () => CONTROL_SHEET_VIEW,
    sheetArm: () => CONTROL_SHEET_ARM,
    deckView: () => CONTROL_DECK_VIEW,
    deckArm: () => CONTROL_DECK_ARM,
    pdfView: () => CONTROL_PDF_VIEW,
    pdfArm: () => CONTROL_PDF_ARM,
    maxOpsPerTurn: 1000,
  },
  changedSinceBase: [],
};

function open(parts: FixtureParts): DocState {
  const opened = openPackage(docx(parts), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, ENTROPY) };
}

function texts(parts: FixtureParts, scope: "body" | "fn" = "body"): TextBlock[] {
  return project(open(parts), { scope, limit: 200, budgetChars: 100_000 }, VIEW).blocks.filter(
    (b): b is TextBlock => "text" in b,
  );
}

const by = (id: number, author = "Priya Raman"): string =>
  `w:id="${id}" w:author="${author}" w:date="2026-11-02T10:31:00Z"`;
const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;

describe("reading", () => {
  test("a complex field is one atom with its name and last result, a nested one inside it", () => {
    const body = p(
      r("Page "),
      fld("begin"),
      `<w:r><w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>`,
      fld("separate"),
      r("4"),
      fld("end"),
      r(" of "),
      fld("begin"),
      `<w:r><w:instrText> IF </w:instrText></w:r>`,
      fld("begin"),
      `<w:r><w:instrText> NUMPAGES </w:instrText></w:r>`,
      fld("separate"),
      r("9"),
      fld("end"),
      fld("separate"),
      r("nine"),
      fld("end"),
    );
    expect(texts({ body }).map((b) => b.text)).toEqual([
      'Page ⟦field PAGE: "4"⟧ of ⟦field IF { NUMPAGES }: "nine"⟧',
    ]);
  });

  test("a field that spans paragraphs shows its part in each", () => {
    const body = `${p(fld("begin"), `<w:r><w:instrText> TOC </w:instrText></w:r>`, fld("separate"), r("Intro"))}${p(r("Terms"), fld("end"), r(" after"))}`;
    expect(texts({ body }).map((b) => b.text)).toEqual([
      '⟦field TOC: "Intro"⟧',
      '⟦field TOC: "Terms"⟧ after',
    ]);
  });

  // Word shows a contents entry as 31⇥Tax⇥37: the page number after the entry's words, never "3731⇥Tax".
  test("a contents entry's page number, a field inside its entry's link, reads after the entry's words", () => {
    const entry = `<w:hyperlink w:anchor="_Toc1">${r("31")}<w:r><w:tab/></w:r>${r("Tax")}<w:r><w:tab/></w:r>${fld("begin")}<w:r><w:instrText> PAGEREF _Toc1 \\h </w:instrText></w:r>${fld("separate")}${r("37")}${fld("end")}</w:hyperlink>`;
    const body = p(
      fld("begin"),
      `<w:r><w:instrText> TOC \\h </w:instrText></w:r>`,
      fld("separate"),
      entry,
      fld("end"),
    );
    expect(texts({ body }).map((b) => b.text)).toEqual(['⟦field TOC: "31⇥Tax⇥37"⟧']);
  });

  test("hidden text is an atom, and a block of only hidden text says so", () => {
    const body = `${p(r("Seen "), r("unseen", "<w:vanish/>"))}${p(r("all unseen", "<w:vanish/>"))}`;
    const [some, all] = texts({ body });
    expect(some?.text).toBe('Seen ⟦hidden text: "unseen"⟧');
    expect(some?.facts).toEqual(["hidden_text"]);
    expect(all?.facts).toEqual(["all_hidden"]);
  });

  test("an inline control's hidden text is its block's fact, and all of it when the block shows nothing else", () => {
    const control = (...runs: string[]): string =>
      `<w:sdt><w:sdtPr><w:tag w:val="note"/></w:sdtPr><w:sdtContent>${runs.join("")}</w:sdtContent></w:sdt>`;
    const hidden = r("unseen", "<w:vanish/>");
    const body = `${p(r("Seen "), control(hidden))}${p(control(hidden))}${p(control(r("Shown "), hidden))}`;
    expect(texts({ body }).map((b) => b.facts)).toEqual([
      ["hidden_text"],
      ["all_hidden"],
      ["hidden_text"],
    ]);
  });

  test("pending changes: the accepted view in the text, every revision listed under its block", () => {
    const body = p(
      r("Fee "),
      `<w:ins ${by(1)}>${r("now ")}</w:ins>`,
      `<w:del ${by(2)}><w:r><w:delText>old </w:delText></w:r></w:del>`,
      `<w:ins ${by(3)}><w:del ${by(4, "Sam Lee")}><w:r><w:delText>gone </w:delText></w:r></w:del></w:ins>`,
      `<w:moveTo ${by(5)}>${r("moved")}</w:moveTo>`,
    );
    const [b] = texts({ body });
    expect(b?.text).toBe("Fee now moved");
    expect(b?.pending.map((x) => `${x.key} ${x.kind} ${x.author} ${x.text}`)).toEqual([
      "rev:1 insertion Priya Raman now ",
      "rev:2 deletion Priya Raman old ",
      "rev:3 insertion Priya Raman gone ",
      "rev:4 deletion Sam Lee gone ",
      "rev:5 move Priya Raman moved",
    ]);
  });

  test("a paragraph a pending change deletes whole is not shown; its changes go under the next block", () => {
    const gone = `<w:p><w:pPr><w:rPr><w:del ${by(7)}/></w:rPr></w:pPr><w:del ${by(8)}><w:r><w:delText>Old clause.</w:delText></w:r></w:del></w:p>`;
    const blocks = texts({ body: `${p(r("First."))}${gone}${p(r("Next."))}` });
    expect(blocks.map((b) => b.text)).toEqual(["First.", "Next."]);
    expect(blocks.map((b) => b.ordinal)).toEqual([1, 2]);
    expect(blocks[1]?.pending.map((x) => x.kind)).toEqual(["deletion", "para_mark_deletion"]);
  });

  test("with no text block after it, a paragraph deleted whole lists its changes under the block before", () => {
    const gone = `<w:p><w:pPr><w:rPr><w:del ${by(7)}/></w:rPr></w:pPr><w:del ${by(8)}><w:r><w:delText>Old clause.</w:delText></w:r></w:del></w:p>`;
    const control = `<w:sdt><w:sdtContent>${p(r("Inside."))}</w:sdtContent></w:sdt>`;
    const pending = (body: string): string[][] =>
      texts({ body }).map((b) => [b.text, ...b.pending.map((x) => x.kind)]);
    const expected = [["Keep.", "deletion", "para_mark_deletion"]];
    expect(pending(`${p(r("Keep."))}${gone}`)).toEqual(expected);
    expect(pending(`${p(r("Keep."))}${gone}${control}`)).toEqual(expected);
  });

  test("a cell's column counts the grid columns of the merged cells before it", () => {
    const cell = (text: string, span = 1): string =>
      `<w:tc>${span > 1 ? `<w:tcPr><w:gridSpan w:val="${span}"/></w:tcPr>` : ""}${p(r(text))}</w:tc>`;
    const body = `<w:tbl><w:tr>${cell("A", 2)}${cell("B")}</w:tr><w:tr>${cell("C")}${cell("D")}${cell("E")}</w:tr></w:tbl>`;
    expect(texts({ body }).map((b) => `${b.text}${b.inCell?.column}`)).toEqual([
      "A1",
      "B3",
      "C1",
      "D2",
      "E3",
    ]);
  });

  const tr = (trPr: string, ...runs: string[]): string =>
    `<w:tr>${trPr === "" ? "" : `<w:trPr>${trPr}</w:trPr>`}<w:tc>${p(...runs)}</w:tc></w:tr>`;
  const deletedRow = (id: number, text: string): string =>
    tr(
      `<w:del ${by(id)}/>`,
      `<w:del ${by(id + 1)}><w:r><w:delText>${text}</w:delText></w:r></w:del>`,
    );

  test("table rows: a deleted row is not shown and its deletion is listed at its place on the rows, an inserted one lists its insertion, and a row revision's markup is judged", () => {
    const added = tr('<w:ins w:id="7" w:date="2026-11-02T10:31:00Z"/>', r("Added"));
    const body = `<w:tbl>${tr("", r("Kept"))}${deletedRow(5, "Gone")}${added}</w:tbl>${p(r("After."))}`;
    const doc = open({ body });
    const blocks = project(doc, { scope: "body", limit: 200, budgetChars: 100_000 }, VIEW).blocks;
    const text = (t: string): TextBlock | undefined =>
      blocks.find((b): b is TextBlock => "text" in b && b.text === t);
    const table = blocks.find((b) => b.kind === "table");
    const rows = blocks.flatMap((b) => (b.kind === "row" ? [b] : []));
    expect({
      rows: table?.kind === "table" ? table.rows : null,
      rowBlocks: rows.length,
      texts: blocks.flatMap((b) => ("text" in b ? [b.text] : [])),
      added: text("Added")?.pending.map((c) => [c.kind, c.author, c.text]),
      onRows: rows.map((w) => w.pending.map((c) => [c.kind, c.author, c.text])),
      row: text("Added")?.inCell?.row,
      shapes: ["Kept", "Added"].map((t) => unsafeShape(doc, text(t)?.anchor ?? ("" as AnchorId))),
    }).toEqual({
      rows: 2,
      rowBlocks: 2,
      texts: ["Kept", "Added", "After."],
      added: [["insertion", "", "Added"]],
      onRows: [
        [],
        [
          ["row_deletion", "Priya Raman", "Gone"],
          ["row_insertion", "", "Added"],
        ],
      ],
      row: 2,
      shapes: [
        null,
        {
          code: "unsafe_revision_shape",
          anchor: text("Added")?.anchor,
          shape: "revision_without_author",
        },
      ],
    });
  });

  test("a table whose every row is deleted is not shown, and its changes go under the next block", () => {
    const body = `<w:tbl>${deletedRow(5, "Old")}${deletedRow(7, "Older")}</w:tbl>${p(r("After."))}`;
    expect(
      texts({ body }).map((b) => [b.text, ...b.pending.map((x) => `${x.kind} ${x.text}`)]),
    ).toEqual([["After.", "deletion ", "deletion Old", "deletion ", "deletion Older"]]);
  });

  test("note references number in the order the body refers to them, whatever their ids", () => {
    const note = (id: number, text: string): string =>
      `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r>${r(` ${text}`)}</w:p></w:footnote>`;
    const ref = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
    const parts = {
      body: p(r("A"), ref(5), r(" B"), ref(2)),
      footnotes: `${note(2, "second")}${note(5, "first")}`,
    };
    expect(texts(parts).map((b) => b.text)).toEqual(["A⟦fn 1⟧ B⟦fn 2⟧"]);
    expect(texts(parts, "fn").map((b) => b.text)).toEqual(["⟦fn 2⟧ second", "⟦fn 1⟧ first"]);
  });

  test("the main namespace under another prefix, a link, and a markup-compatibility choice read alike", () => {
    const body =
      `<v:p xmlns:v="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><v:r><v:t>Other prefix</v:t></v:r></v:p>` +
      p(`<w:hyperlink r:id="rLink">${r("portal")}</w:hyperlink>`) +
      p(
        `<mc:AlternateContent><mc:Choice Requires="w14">${r("chosen")}</mc:Choice><mc:Fallback>${r("fallback")}</mc:Fallback></mc:AlternateContent>`,
      );
    const blocks = texts({ body });
    expect(blocks.map((b) => b.text)).toEqual(["Other prefix", "portal", "chosen"]);
    expect(blocks[1]?.inline).toEqual([
      {
        t: "link",
        target: "https://example.org/x",
        children: [{ t: "text", text: "portal", marks: [] }],
      },
    ]);
  });
});

describe("list labels", () => {
  const level = (ilvl: number, fmt: string, text: string, start = 1): string =>
    `<w:lvl w:ilvl="${ilvl}"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/></w:lvl>`;
  const numbering =
    `<w:abstractNum w:abstractNumId="1">${level(0, "upperRoman", "%1.")}${level(1, "upperLetter", "%2)")}${level(2, "lowerRoman", "(%3)")}${level(3, "lowerLetter", "%4.", 26)}${level(4, "bullet", "")}${level(5, "ordinal", "%6")}${level(6, "decimal", "%1.%7")}${level(7, "chicago", "%8")}</w:abstractNum>` +
    `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`;
  const item = (numId: number, ilvl: number): string =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>${r("item")}</w:p>`;

  const english = `<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US"/></w:rPr></w:rPrDefault></w:docDefaults>`;
  test("labels are computed in each format a source defines, levels restart, an override restarts the list, and a format none defines has no label", () => {
    const body = [
      item(1, 0),
      item(1, 1),
      item(1, 1),
      item(1, 2),
      item(1, 3),
      item(1, 3),
      item(1, 4),
      item(1, 5),
      item(1, 7),
      item(1, 0),
      item(1, 6),
      item(1, 1),
      item(2, 0),
    ].join("");
    expect(texts({ body, numbering, styles: english }).map((b) => b.list?.label ?? "none")).toEqual(
      ["I.", "A)", "B)", "(i)", "z.", "aa.", "•", "1st", "none", "II.", "II.1", "A)", "I."],
    );
  });

  test("a numbered list keeps counting through a block content control", () => {
    const control = `<w:sdt><w:sdtContent>${item(1, 0)}<w:tbl><w:tr><w:tc>${item(1, 0)}</w:tc></w:tr></w:tbl></w:sdtContent></w:sdt>`;
    const body = `${item(1, 0)}${control}${item(1, 0)}`;
    expect(texts({ body, numbering }).map((b) => b.list?.label)).toEqual(["I.", "IV."]);
  });

  test("a heading numbered through its style shows its computed number", () => {
    const styles = `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>`;
    const body = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${r("Scope")}</w:p>`;
    const [h] = texts({ body, styles, numbering });
    expect([h?.kind, h?.style, h?.headingLevel, h?.list?.label]).toEqual([
      "heading",
      "Heading 1",
      1,
      "I.",
    ]);
  });
});

/** The span doc.edit changes: `expect` found in the folded text unless exact, letter case kept. */
function editSpan(text: string, expect: string, occurrence: number, exact: boolean): Span | string {
  const hay = exact ? null : foldText(text);
  const found = resolveSpan(hay?.text ?? text, exact ? expect : foldText(expect).text, occurrence);
  if (!found.ok) return found.why;
  return hay === null ? found.span : sourceSpan(hay, found.span.from, found.span.to);
}

describe("search", () => {
  const cases: readonly { readonly text: string; readonly query: SearchQuery }[] = [
    { text: "Fee fee FEE fee", query: { text: "fee", ignoreCase: true } },
    { text: "fee Fee fee", query: { text: "fee", ignoreCase: true } },
    { text: "It’s it's IT’S", query: { text: "it's", ignoreCase: true } },
    { text: "it’s it's it’s", query: { text: "it's" } },
    { text: "it’s it's", query: { text: "it's", exact: true } },
    { text: "it’s it's", query: { regex: "it's" } },
  ];

  test.each(cases)("$query on '$text': each hit's match and occurrence edit that hit", (c) => {
    const out = search(open({ body: p(r(c.text)) }), c.query, { limit: 20 }, VIEW);
    // The block is short, so each hit's context before is the whole text before its match.
    const own = out.hits.map((h) => ({
      from: h.before.length,
      to: h.before.length + h.match.length,
    }));
    const edited = out.hits.map((h) =>
      editSpan(c.text, h.match, h.occurrence, c.query.exact === true),
    );
    expect({ edited, some: own.length > 0 }).toEqual({ edited: own, some: true });
  });

  test("an invalid pattern is an error, never a search that found nothing", () => {
    const doc = open({ body: p(r("fee ( here")) });
    expect(() => search(doc, { regex: "(" }, { limit: 20 }, VIEW)).toThrow(SyntaxError);
  });
});
