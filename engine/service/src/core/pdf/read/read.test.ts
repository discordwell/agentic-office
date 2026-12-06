import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import {
  appendByHand,
  buildLinearized,
  buildPdf,
  lastStartxref,
  streamBody,
  type BuildObject,
} from "../objects/testing/build.ts";
import type { PdfModel } from "./model.ts";
import { readPdf } from "./read.ts";
import {
  fakeEngineDoc,
  imageObject,
  pathObject,
  type FakePage,
  type TextRun,
} from "./testing/engine.ts";
import { countingAnchors, noForm } from "./testing/index.ts";

async function modelOf(bytes: Uint8Array, pages: readonly FakePage[]): Promise<PdfModel> {
  const opened = await openObjects(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return readPdf(
    { doc: opened.doc, engine: fakeEngineDoc(pages) },
    { anchors: countingAnchors(), form: noForm },
  );
}

/** A catalog with `extra` keys, a page tree of `count` pages each with an empty content stream, then `more`. */
function file(
  count: number,
  extra = "",
  pageKeys: (i: number) => string = () => "",
  more: BuildObject[] = [],
): Uint8Array {
  const kids = Array.from({ length: count }, (_, i) => `${10 + 2 * i} 0 R`).join(" ");
  const pages = Array.from({ length: count }, (_, i): BuildObject[] => [
    {
      num: 10 + 2 * i,
      body: `<< /Type /Page /Parent 2 0 R /Contents ${11 + 2 * i} 0 R ${pageKeys(i)} >>`,
    },
    { num: 11 + 2 * i, body: streamBody("", "") },
  ]).flat();
  return buildPdf(
    [
      { num: 1, body: `<< /Type /Catalog /Pages 2 0 R ${extra} >>` },
      {
        num: 2,
        body: `<< /Type /Pages /Kids [${kids}] /Count ${count} /MediaBox [0 0 612 792] >>`,
      },
      ...pages,
      ...more,
    ],
    "/Root 1 0 R",
  );
}

const lines = (
  x: number,
  first: number,
  pitch: number,
  texts: readonly string[],
  o: Partial<TextRun> = {},
): TextRun[] => texts.map((text, i) => ({ text, x, baseline: first + i * pitch, ...o }));
const blocks = (m: PdfModel, page = 0): string[] =>
  (m.pages[page]?.blocks ?? []).map((b) => `${b.kind}: ${b.text}`);

describe("pages and what they inherit", () => {
  test("a page that takes /MediaBox and /Rotate from the tree says so, and its size is read after /Rotate", async () => {
    const bytes = buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        {
          num: 2,
          body: "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 612 792] /Rotate 90 >>",
        },
        { num: 3, body: "<< /Type /Page /Parent 2 0 R /CropBox [0 0 612 792] >>" },
        { num: 4, body: "<< /Type /Page /Parent 2 0 R /Rotate 0 /MediaBox [0 0 595.28 841.89] >>" },
      ],
      "/Root 1 0 R",
    );
    const m = await modelOf(bytes, [{}, {}]);
    expect(m.pages.map((p) => [p.inherited, p.rotate, p.size])).toEqual([
      [["MediaBox", "Rotate"], 90, "Letter landscape"],
      [[], 0, "A4 portrait"],
    ]);
  });

  test("page labels read as a viewer prints them", async () => {
    const m = await modelOf(
      file(4, "/PageLabels << /Nums [0 << /S /r >> 2 << /S /D /P (A-) /St 3 >>] >>"),
      [{}, {}, {}, {}],
    );
    expect(m.pages.map((p) => p.label)).toEqual(["i", "ii", "A-3", "A-4"]);
  });
});

describe("revisions by the /Prev chain", () => {
  test("a linearized original is one revision, whatever its first-page startxref names", async () => {
    for (const namesSelf of [true, false]) {
      const m = await modelOf(buildLinearized(namesSelf), [{}, {}]);
      expect([m.revisions.length, m.xref.linearized]).toEqual([1, true]);
    }
  });

  test("an appended update is a second revision, and the file is no longer linearized", async () => {
    const base = buildLinearized(false);
    const appended = appendByHand(
      base,
      [{ num: 1, body: "<< /Type /Catalog /Pages 2 0 R /Lang (en) >>" }],
      "/Root 1 0 R",
      lastStartxref(base),
      40,
    );
    const m = await modelOf(appended, [{}, {}]);
    expect([m.revisions.length, m.xref.linearized, m.revisions[1]?.objects]).toEqual([2, false, 1]);
    expect(m.hidden).toContainEqual({ fact: "earlier_revisions", count: 1 });
  });
});

describe("lines into blocks", () => {
  test("a gap, a larger size and a list marker each start a block; a hanging indent continues its item", async () => {
    const m = await modelOf(file(1), [
      {
        runs: [
          { text: "Notice of public hearing", x: 72, baseline: 80, size: 18 },
          ...lines(72, 110, 12, [
            "The board will hear comments on",
            "the proposed fee in the Board",
            "Room at 6 pm.",
          ]),
          ...lines(72, 160, 12, ["Written comments may be sent", "to the Clerk."]),
          { text: "1. Pay the fee by", x: 72, baseline: 200 },
          { text: "the first of March.", x: 87, baseline: 212 },
          { text: "2. Keep the receipt.", x: 72, baseline: 224 },
        ],
      },
    ]);
    expect(blocks(m)).toEqual([
      "heading: Notice of public hearing",
      "paragraph: The board will hear comments on the proposed fee in the Board Room at 6 pm.",
      "paragraph: Written comments may be sent to the Clerk.",
      "list_item: 1. Pay the fee by the first of March.",
      "list_item: 2. Keep the receipt.",
    ]);
  });

  test("two columns read column by column, top to bottom", async () => {
    const left = [
      "The left column holds the first",
      "words that a person reads on",
      "this page of the notice.",
    ];
    const right = [
      "The right column holds the words",
      "that a person reads after the",
      "left column has ended.",
    ];
    const m = await modelOf(file(1), [
      { runs: [...lines(72, 100, 12, left), ...lines(330, 100, 12, right)] },
    ]);
    expect(blocks(m)).toEqual([`paragraph: ${left.join(" ")}`, `paragraph: ${right.join(" ")}`]);
  });

  test("cells aligned over three rows are one table", async () => {
    const rows = [
      ["Class", "Current", "New"],
      ["Single-family", "$6.50", "$7.25"],
      ["Multi-family", "$4.10", "$4.60"],
    ];
    const runs = rows.flatMap((r, i) =>
      r.map((text, j) => ({ text, x: 72 + 150 * j, baseline: 100 + 14 * i })),
    );
    const m = await modelOf(file(1), [{ runs }]);
    expect(m.pages[0]?.blocks.map((b) => b.kind)).toEqual(["table"]);
  });

  test("a table reads row by row, left to right, when its first cell sits a point low", async () => {
    const rows = [
      ["Class", "Current", "New"],
      ["Single-family", "$6.50", "$7.25"],
      ["Multi-family", "$4.10", "$4.60"],
    ];
    const runs = rows.flatMap((r, i) =>
      r.map((text, j) => ({ text, x: 72 + 150 * j, baseline: 100 + 14 * i + (j === 0 ? 1 : 0) })),
    );
    const m = await modelOf(file(1), [{ runs }]);
    expect(blocks(m)).toEqual([`table: ${rows.flat().join(" ")}`]);
  });

  test("a line in the same place on three pages is a header; a page number stays a page number", async () => {
    const page = (n: number): FakePage => ({
      runs: [
        { text: "Marlow County notice", x: 72, baseline: 40 },
        ...lines(72, 200, 12, [`Body text of page ${n} of the notice.`]),
        { text: `Page ${n}`, x: 290, baseline: 760 },
      ],
    });
    const m = await modelOf(file(3), [page(1), page(2), page(3)]);
    for (const p of [0, 1, 2])
      expect(m.pages[p]?.blocks.map((b) => b.kind)).toEqual(["header", "paragraph", "page_number"]);
    const two = await modelOf(file(2), [page(1), page(2)]);
    expect(two.pages[0]?.blocks[0]?.kind).toBe("paragraph");
  });

  test("every block has an anchor from the anchors seam, by page and index", async () => {
    const m = await modelOf(file(1), [
      { runs: lines(72, 100, 30, ["One block.", "Another block."]) },
    ]);
    const anchors = m.pages[0]?.blocks.map((b) => b.anchor) ?? [];
    expect(new Set(anchors).size).toBe(2);
    expect(anchors.every((a) => /^[0-9a-z]{6}$/u.test(a))).toBe(true);
  });
});

describe("text kinds, blank pages and hidden text", () => {
  const FULL = { x0: 0, top: 0, x1: 612, bottom: 792 };
  test("each page's kind follows what it draws", async () => {
    const m = await modelOf(file(6), [
      { runs: lines(72, 100, 12, ["Real text."]) },
      { objects: [imageObject(0, FULL)] },
      {
        objects: [imageObject(0, FULL)],
        runs: lines(72, 100, 12, ["Recognised words"], { mode: 3, obj: 1 }),
      },
      {
        objects: [imageObject(0, FULL)],
        runs: lines(72, 100, 12, ["A caption on the scan"], { obj: 1 }),
      },
      { objects: [pathObject(0, { x0: 72, top: 72, x1: 300, bottom: 200 }, "#ffffff")] },
      { objects: [pathObject(0, { x0: 72, top: 72, x1: 300, bottom: 200 }, "#999999")] },
    ]);
    expect(m.pages.map((p) => [p.text, p.blank])).toEqual([
      ["real", false],
      ["scanned", false],
      ["ocr_layer", false],
      ["mixed", false],
      ["none", true],
      ["none", false],
    ]);
    expect(m.hidden.filter((h) => h.fact === "invisible_text")).toEqual([]);
    expect(m.pages[2]?.blocks.map((b) => b.text)).toEqual(["Recognised words"]);
  });

  test("white text on white, invisible text with no scan and text under a later box are hidden facts", async () => {
    const m = await modelOf(file(1), [
      {
        runs: [
          ...lines(72, 100, 12, ["Seen words."], { obj: 0 }),
          ...lines(72, 140, 12, ["White words"], { color: "#ffffff", obj: 1 }),
          ...lines(72, 180, 12, ["Invisible"], { mode: 3, obj: 2 }),
          ...lines(72, 220, 12, ["Covered"], { obj: 3 }),
        ],
        objects: [pathObject(4, { x0: 60, top: 200, x1: 300, bottom: 230 }, "#000000")],
      },
    ]);
    expect(m.hidden).toEqual([
      { fact: "invisible_text", page: 1, chars: 9 },
      { fact: "white_text", page: 1, chars: 11 },
      { fact: "covered_text", page: 1, chars: 7 },
    ]);
    expect(m.pages[0]?.blocks.map((b) => b.text)).toEqual(["Seen words.", "Covered"]);
  });

  test("white text over a dark band is no hidden fact", async () => {
    const m = await modelOf(file(1), [
      {
        runs: lines(72, 100, 12, ["Part I"], { color: "#ffffff", obj: 1 }),
        objects: [pathObject(0, { x0: 60, top: 85, x1: 300, bottom: 105 }, "#000000")],
      },
    ]);
    expect(m.hidden).toEqual([]);
  });
});
