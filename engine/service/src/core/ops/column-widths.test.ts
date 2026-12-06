// Widths after a column edit (table-widths.ts), and the effect guard's refusal of a write that leaves a reshaped
// table with rows Word would draw squeezed (guard/widths.ts).
import type { DocState } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { replaceParts } from "../opc/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { mainXml, open } from "./ops.fixture.ts";
import { failures, grid, rowsOf, span, write } from "./tables.fixture.ts";

const cell = (text: string, width: string, pr = ""): string =>
  `<w:tc><w:tcPr><w:tcW ${width}/>${pr}</w:tcPr>${p(r(text))}</w:tc>`;
const pct = (w: number): string => `w:w="${w}" w:type="pct"`;
const dxa = (w: number): string => `w:w="${w}" w:type="dxa"`;
const table = (tblW: string, gridCols: readonly number[], rows: readonly string[][]): string =>
  `<w:tbl><w:tblPr><w:tblW ${tblW}/></w:tblPr><w:tblGrid>${gridCols
    .map((x) => `<w:gridCol w:w="${x}"/>`)
    .join(
      "",
    )}</w:tblGrid>${rows.map((cells) => `<w:tr>${cells.join("")}</w:tr>`).join("")}</w:tbl>`;

/** A memo's cost table as its author made it: five pct cells a row summing to 5000, on a 9360 grid. */
const MEMO_PCT = [1700, 750, 750, 750, 1050];
const MEMO_ROWS = [
  ["Option", "Rent per sq ft", "Rent, year 1", "One-off costs", "Cost over five years"],
  ["Renew at Marrowby", "$13.85", "$581,700", "None", "$3,088,324"],
  ["Move to Corrigan Road", "$12.60", "$693,000", "$674,800", "$4,139,800"],
];
/** Words short enough that every kept column can give way in proportion. */
const SHORT_ROWS = [
  ["Option", "Rent", "Year 1", "One-off", "Five years"],
  ["Renew", "$14", "$582k", "None", "$3.1M"],
  ["Move", "$13", "$693k", "$675k", "$4.1M"],
];
const memo = (texts: readonly (readonly string[])[] = MEMO_ROWS): DocState => {
  const row = (cells: readonly string[]): string[] =>
    cells.map((t, k) => cell(t, pct(MEMO_PCT[k] ?? 0)));
  return open({
    body: [
      p(r("The options side by side.")),
      table(pct(5000), [3182, 1404, 1404, 1404, 1966], texts.map(row)),
      p(r("After.")),
    ].join(""),
  });
};

/** Each row's cells' widths, as [unit, value], the cells a pending change deletes left out. */
function widths(s: DocState): [string, number][][] {
  const xml = mainXml(s);
  return [...xml.matchAll(/<w:tr>(.*?)<\/w:tr>/gu)].map((row) =>
    [...(row[1] ?? "").matchAll(/<w:tc>(.*?)<\/w:tc>/gu)]
      .filter((c) => !(c[1] ?? "").includes("<w:cellDel"))
      .map((c) => {
        const tcW = /<w:tcW w:w="(\d+)" w:type="(\w+)"\/>/u.exec(c[1] ?? "");
        return [tcW?.[2] ?? "none", Number(tcW?.[1] ?? 0)];
      }),
  );
}
const gridNow = (s: DocState): number[] =>
  [
    ...(/<w:tblGrid>(.*?)(<w:tblGridChange|<\/w:tblGrid>)/u.exec(mainXml(s))?.[1] ?? "").matchAll(
      /w:w="(\d+)"/gu,
    ),
  ].map((m) => Number(m[1]));
const total = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);
const cellAnchor = (s: DocState, row: number, k: number): never =>
  (rowsOf(s)[row]?.grid[k]?.anchor ?? "") as never;

describe.each(["tracked", "direct"] as const)("a column's widths, %s", (mode) => {
  test("a column added to a row of pct cells: every row in pct summing to 5000, the grid at its total", () => {
    const base = memo(SHORT_ROWS);
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: cellAnchor(base, 0, 4),
          blocks: [{ cells: ["Trade-off", "Low", "Room"] }],
        },
      ],
      mode,
    );
    expect(grid(out.next)[0]?.at(-1)).toBe("Trade-off");
    const rows = widths(out.next);
    expect(rows.map((row) => [new Set(row.map(([u]) => u)), total(row.map(([, w]) => w))])).toEqual(
      rows.map(() => [new Set(["pct"]), 5000]),
    );
    const after = gridNow(out.next);
    expect([after.length, total(after)]).toEqual([6, 9360]);
    // Every line fits, so the widths follow the text: "Five years" and "Trade-off" take more than "Rent".
    expect([after[4] ?? 0, after[5] ?? 0].every((x) => x > (after[1] ?? 0))).toBe(true);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
    const back = mode === "tracked" ? rejectRevisions(out.next, out.effect.revisions) : base;
    expect([widths(back), gridNow(back)]).toEqual([widths(base), gridNow(base)]);
  });

  test("a kept column whose longest word would break gives way less than in proportion", () => {
    const base = memo();
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: cellAnchor(base, 0, 4),
          blocks: [{ cells: ["Main trade-off", "Lowest five-year cost", "Room to grow"] }],
        },
      ],
      mode,
    );
    const after = gridNow(out.next);
    const old = after.slice(0, 5);
    // "$581,700" and "$693,000" hold their column above its share of the first five: 1404 of 9360.
    expect([total(after), (old[2] ?? 0) / total(old) > 1404 / 9360]).toEqual([9360, true]);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
  });

  test("a column inside a spanning title: the title spans one more and stays 5000", () => {
    const base = open({
      body: [
        table(
          pct(5000),
          [3000, 3000, 3360],
          [
            [cell("Fees", pct(5000), span(3))],
            [cell("Area", pct(1600)), cell("Home", pct(1600)), cell("Shop", pct(1800))],
          ],
        ),
        p(r("After.")),
      ].join(""),
    });
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: cellAnchor(base, 1, 0),
          blocks: [{ cells: ["", "Rural"] }],
        },
      ],
      mode,
    );
    expect(rowsOf(out.next)[0]?.grid[0]?.span).toBe(3 + 1);
    expect(widths(out.next).map((row) => total(row.map(([, w]) => w)))).toEqual([5000, 5000]);
    expect(total(gridNow(out.next))).toBe(9360);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
  });

  test("a column deleted from rows of dxa cells: the others share the table's width", () => {
    const base = open({
      body: [
        table(
          dxa(9360),
          [2000, 3000, 4360],
          [
            [cell("Area", dxa(2000)), cell("Fee", dxa(3000)), cell("Notes", dxa(4360))],
            [cell("Home", dxa(2000)), cell("$6.50", dxa(3000)), cell("Weekly", dxa(4360))],
          ],
        ),
        p(r("After.")),
      ].join(""),
    });
    const out = write(
      base,
      [
        {
          op: "delete_blocks",
          targets: [{ anchor: cellAnchor(base, 0, 1), expect: "Fee | $6.50" }],
        },
      ],
      mode,
    );
    expect(widths(out.next).map((row) => row.map(([u]) => u))).toEqual([
      ["dxa", "dxa"],
      ["dxa", "dxa"],
    ]);
    expect(widths(out.next).map((row) => total(row.map(([, w]) => w)))).toEqual([9360, 9360]);
    expect(total(gridNow(out.next))).toBe(9360);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
  });
});

describe("the effect guard on a table's widths", () => {
  test("refuses a column write that leaves a row mixing pct and dxa cells", () => {
    const base = memo();
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: cellAnchor(base, 0, 4),
          blocks: [{ cells: ["Main trade-off", "Lowest", "Room"] }],
        },
      ],
      "direct",
    );
    const planted = mainXml(out.next).replace(
      /<w:tcW w:w="\d+" w:type="pct"\/>((?:(?!<w:tc>).)*<\/w:tc><\/w:tr>)/gu,
      '<w:tcW w:w="1966" w:type="dxa"/>$1',
    );
    const r2 = replaceParts(out.next.doc, [
      { part: "/word/document.xml" as PartName, text: planted },
    ]);
    if (!r2.ok) throw new Error(r2.refusal.detail);
    const diffs = verifyEffect(base, { doc: r2.doc, anchors: out.next.anchors }, out.effect);
    expect(diffs.map((d) => [d.what, d.detail])).toEqual([
      ["table_widths", "row 1 mixes dxa and pct widths"],
    ]);
  });
});
