// How a sheet prints in Excel, estimated without drawing. Each fact is planted on a sheet built here and left out
// of another.
import { describe, expect, it } from "vitest";
import { model, row, sheetData } from "../sml/fixtures/book.fixture.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { defaultPrint, pagesAcross, printPagesOf } from "./index.ts";

const cols = (widths: readonly number[]): string =>
  `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>`;
const letters = (n: number): string => String.fromCharCode(64 + n);
/** One row of numbers across `n` columns, and `rows` rows of them. */
function grid(n: number, rows: number, extra: readonly string[] = []): string {
  const out: string[] = [];
  for (let r = 1; r <= rows; r++)
    out.push(
      row(
        r,
        Array.from({ length: n }, (_, i) => [`${letters(i + 1)}${r}`, `<v>${r + i}</v>`] as const),
      ),
    );
  return sheetData(...out, ...extra);
}
const FIT = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>';
function book(body: string, strings: readonly string[] = []): { m: WorkbookModel; s: SheetModel } {
  const m = model({ sheets: [{ name: "Data", body }], strings });
  const s = m.sheets[0];
  if (s === undefined) throw new Error("no sheet");
  return { m, s };
}
const page = (orientation: "portrait" | "landscape", fit: boolean): string =>
  `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup orientation="${orientation}"${fit ? ' fitToWidth="1" fitToHeight="0"' : ""}/>`;

describe("printing: pages across", () => {
  it("columns 492 points wide fit a portrait page; one more column of 72 points goes to page 2", () => {
    const wide = book(`${cols([12, 44, 14, 12, 12, 14])}${grid(6, 3)}${page("portrait", false)}`);
    const narrow = book(`${cols([12, 44, 14, 12])}${grid(4, 3)}${page("portrait", false)}`);
    expect([
      printPagesOf(wide.m, wide.s).columns,
      printPagesOf(narrow.m, narrow.s).columns,
    ]).toEqual([["A:D", "E:F"], ["A:D"]]);
  });

  it("one page wide comes to the whole percent that fits, and names the columns that take half the width", () => {
    const widths = [6, 11, 10, 14, 56, 108, 22, 13, 15, 9, 14];
    const tight = book(`${FIT}${cols(widths)}${grid(11, 3)}${page("landscape", true)}`);
    const easy = book(`${FIT}${cols([10, 10, 10])}${grid(3, 3)}${page("landscape", true)}`);
    const t = printPagesOf(tight.m, tight.s);
    const e = printPagesOf(easy.m, easy.s);
    // 278 width units are 2224 pixels, 1668 points; 691.2 / 1668 is 41.4%.
    expect([t.wide, t.scale, t.widest, e.scale, e.widest]).toEqual([
      1,
      41,
      "E and F are 56 and 108 wide",
      100,
      null,
    ]);
  });
});

describe("printing: text, charts and rows", () => {
  it("unwrapped text that runs past a portrait page sets the printed width; wrapped text does not", () => {
    const note = `${"A note long enough to run across many empty cells to its right, far past column C. ".repeat(3)}End.`;
    const cell = (wrap: boolean): string =>
      row(5, [["A5", "<v>0</v>", `t="s"${wrap ? ' s="1"' : ""}`]]);
    const styles =
      '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>';
    const runs = model({
      sheets: [{ name: "Data", body: `${grid(3, 3, [cell(false)])}${page("portrait", false)}` }],
      strings: [note],
    });
    const wraps = model({
      sheets: [{ name: "Data", body: `${grid(3, 3, [cell(true)])}${page("portrait", false)}` }],
      strings: [note],
      styles,
    });
    const r = runs.sheets[0];
    const w = wraps.sheets[0];
    if (r === undefined || w === undefined) throw new Error("no sheet");
    expect([
      printPagesOf(runs, r).spill?.startsWith("A5's text runs to column"),
      printPagesOf(wraps, w).spill,
    ]).toEqual([true, null]);
  });

  it("a block of columns past the first page's edge prints across two pages; one inside page 1 on one", () => {
    const { m, s } = book(
      `${cols([28, 18, 18, 18, 11, 22])}${grid(6, 3)}${page("portrait", false)}`,
    );
    expect([pagesAcross(m, s, 8, 17), pagesAcross(m, s, 1, 3)]).toEqual([[2, 3], [1]]);
  });

  it("49 rows of 15 points, printed at 14.25, put row 49 alone on page 2; 48 rows fit one page", () => {
    const long = book(`${grid(3, 49)}${page("portrait", false)}`);
    const short = book(`${grid(3, 48)}${page("portrait", false)}`);
    const l = printPagesOf(long.m, long.s);
    const s = printPagesOf(short.m, short.s);
    expect([l.tall, l.lastRows, s.tall, s.lastRows]).toEqual([2, "row 49", 1, null]);
  });

  // A list's formulas filled past its data give "" and can print a last page that shows nothing.
  it("formulas that give empty text past the data print pages that show nothing, and the pages say so", () => {
    const empty = (r: number): string =>
      row(r, [[`A${r}`, '<f>IF(B1="","","x")</f><v></v>', 't="str"']]);
    const rows = (from: number, to: number): string[] =>
      Array.from({ length: to - from + 1 }, (_, i) => empty(from + i));
    // 48 rows fill a page; 60 rows of numbers end on page 2, and empty formulas to row 120 reach page 3.
    const padded = book(`${grid(3, 60, rows(61, 120))}${page("portrait", false)}`);
    const short = book(`${grid(3, 60, rows(61, 90))}${page("portrait", false)}`);
    const p = printPagesOf(padded.m, padded.s);
    const s = printPagesOf(short.m, short.s);
    expect([p.tall, p.blank, s.tall, s.blank]).toEqual([
      3,
      "page 3 of 3 down prints nothing: rows 61 to 120 show nothing",
      2,
      undefined,
    ]);
  });

  // A recalculation cut off by its deadline can leave a list's formulas with no value.
  it("formulas with no value yet are not called blank: Excel computes them when it opens the file", () => {
    const pending = (r: number): string => row(r, [[`A${r}`, "<f>B1+1</f>"]]);
    const rows = Array.from({ length: 60 }, (_, i) => pending(61 + i));
    const b = book(`${grid(3, 60, rows)}${page("portrait", false)}`);
    const p = printPagesOf(b.m, b.s);
    expect([p.tall, p.blank]).toEqual([3, undefined]);
  });
});

describe("printing: the default set-up of a sheet filled from nothing", () => {
  it("is landscape when its columns are wider than a portrait page, portrait when not, and one page wide", () => {
    const wide = book(`${cols([20, 20, 20, 20, 20, 20])}${grid(6, 3)}`);
    const narrow = book(`${cols([10, 10, 10])}${grid(3, 3)}`);
    expect(
      [defaultPrint(wide.m, wide.s), defaultPrint(narrow.m, narrow.s)].map((d) => [
        d.fitWidth,
        d.landscape,
      ]),
    ).toEqual([
      [true, true],
      [true, false],
    ]);
  });

  it("repeats the header row atop every page when the sheet runs past one page down", () => {
    const head = row(1, [
      ["A1", "<v>0</v>", 't="s"'],
      ["B1", "<v>1</v>", 't="s"'],
    ]);
    const body = (n: number): string[] =>
      Array.from({ length: n }, (_, i) =>
        row(i + 2, [
          [`A${i + 2}`, `<v>${i}</v>`],
          [`B${i + 2}`, `<v>${i * 2}</v>`],
        ]),
      );
    const long = model({
      sheets: [{ name: "Data", body: sheetData(head, ...body(80)) }],
      strings: ["Item", "Cost"],
    });
    const short = model({
      sheets: [{ name: "Data", body: sheetData(head, ...body(10)) }],
      strings: ["Item", "Cost"],
    });
    const [l, s] = [long.sheets[0], short.sheets[0]];
    if (l === undefined || s === undefined) throw new Error("no sheet");
    expect([defaultPrint(long, l).titleRows, defaultPrint(short, s).titleRows]).toEqual([
      { first: 1, last: 1 },
      null,
    ]);
  });
});
