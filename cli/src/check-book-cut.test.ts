// ao check on a workbook whose change cut off a text it left alone: a heading that ran on over the empty cell beside it
// until that cell was filled, or one whose column was made narrower, with the width that shows it; and nothing of one
// that was cut before, that still shows, or that the change wrote, which is said with what it wrote.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

interface Paling {
  readonly width?: number;
  readonly heading?: string;
  /** What the change puts beside the last heading. */
  readonly beside?: string;
  readonly above?: boolean;
  /** The width of the column beside the headings. */
  readonly last?: number;
}
/** Sheet "Palings": three hurdles with their dowels, the second heading wider than its column. */
function palings({ width = 12, heading = "Dowels to drive in this year", beside, above = false, last = 14 }: Paling = {}): string {
  const s = new XSheet("Palings");
  const top = above ? 3 : 1;
  s.cols.push({ min: 1, max: 1, width: 16 }, { min: 2, max: 2, width }, { min: 3, max: 3, width: last });
  if (above) s.put(1, 1, { v: "Hurdles" });
  s.line(top, 1, [{ v: "Hurdle" }, { v: heading }]);
  if (beside !== undefined) s.put(top, 3, { v: beside });
  for (const [k, name] of ["Wattle", "Hornbeam", "Dogwood"].entries()) s.line(top + k + 1, 1, [{ v: name }, { v: 12 + k }]);
  return bookFile("Palings.xlsx", [s]);
}

it("names a heading cut off since the cell beside it was filled, with the width that shows it", async () => {
  const said = await findings(palings({ beside: "Crossbars" }), palings());
  expect(said).toEqual([expect.stringMatching(/^- sheet "Palings", B1: its text is cut off by the next cell, where it showed whole before the change\. Set the width of column B to \d+ \(it is 12\), or wrap it\.$/u)]);
  const width = Number(/ to (\d+) /u.exec(said[0] ?? "")?.[1]);
  expect(await findings(palings({ beside: "Crossbars", width }), palings())).toEqual([]);
});

it("asks for a wrap where one line of the text would make the column wider than a page", async () => {
  const heading = "Dowels to drive in this year, those of the lower hurdles first, since the river takes them each spring before the sheep are out";
  expect(await findings(palings({ heading, beside: "Bars", last: 6 }), palings({ heading, last: 6 }))).toEqual([
    expect.stringMatching(/the change\. Width 60 holds it wrapped, where one line takes 1\d\d(?:\.\d+)? \(it is 12\): set that width on B and wrap it\.$/u),
  ]);
});

it("names it where rows were put in above it, and where its column was made narrower", async () => {
  expect(await findings(palings({ beside: "Crossbars", above: true }), palings())).toEqual([expect.stringContaining('sheet "Palings", B3: its text is cut off')]);
  expect(await findings(palings({ beside: "Crossbars" }), palings({ beside: "Crossbars", width: 30 }))).toEqual([expect.stringContaining('sheet "Palings", B1: its text is cut off')]);
});

it("says nothing of a heading that was cut off before, or that shows whole", async () => {
  expect(await findings(palings({ beside: "Crossbars" }), palings({ beside: "Crossbar" }))).toEqual([]);
  expect(await findings(palings({ beside: "Crossbars", width: 30 }), palings())).toEqual([]);
});

it("says nothing of a word that a column a hair narrower, as LibreOffice writes it, cuts by less than a letter", async () => {
  const december = (width: number): string => palings({ heading: "December", beside: "Crossbars", width });
  expect(await findings(december(8.6796875), december(9.140625))).toEqual([]);
  // With no old file known too: the last letter's right edge is all that a column without the padding cuts.
  expect(await findings(december(8.6796875))).toEqual([]);
  expect(await findings(december(6))).toEqual([expect.stringContaining('sheet "Palings", B1: shows its text cut off')]);
  expect(await findings(december(6), december(9.140625))).toEqual([expect.stringContaining('sheet "Palings", B1: its text is cut off')]);
});

it("says nothing of a heading that just fitted its column, which LibreOffice wrote a little narrower", async () => {
  const dowels = (width: number): string => palings({ beside: "Crossbars", width });
  expect(await findings(dowels(21.1171875), dowels(22.5))).toEqual([]);
  expect(await findings(dowels(16), dowels(30))).toEqual([expect.stringContaining('sheet "Palings", B1: its text is cut off')]);
});

it("says nothing of a new row's text that its column cut off in the rows above it too", async () => {
  const list = (rows: number, last = "To be bound with wire at the foot"): string => {
    const s = new XSheet("Palings");
    s.cols.push({ min: 1, max: 3, width: 14 });
    s.line(1, 1, [{ v: "Hurdle" }, { v: "Remark" }, { v: "Dowels" }]);
    for (let r = 2; r <= rows; r++) s.line(r, 1, [{ v: `Hurdle ${r}` }, { v: r === rows ? last : "To be bound with wire at the foot" }, { v: r }]);
    return bookFile("Palings.xlsx", [s]);
  };
  expect(await findings(list(7), list(6))).toEqual([]);
  expect(await findings(list(7, "Sound, but its dowels want oiling"), list(6))).toEqual([expect.stringContaining('sheet "Palings", B7: shows its text cut off')]);
});

it("asks for a width that shows a row's text once the empty column beside it is filled too, and not of one with no heading", async () => {
  const list = (heading: string, remark: string): string => {
    const s = new XSheet("Palings");
    s.cols.push({ min: 1, max: 2, width: 16 }, { min: 3, max: 3, width: 10 }, { min: 4, max: 4, width: 14 });
    s.line(1, 1, [{ v: "Hurdle" }, { v: "Remark" }, ...(heading === "" ? [] : [{ v: heading }])]);
    s.put(1, 4, { v: "Dowels" });
    for (const [k, name] of ["Wattle", "Hornbeam", "Dogwood", "Hazel"].entries()) {
      s.line(k + 2, 1, [{ v: name }, { v: k === 1 ? remark : "Sound" }]);
      s.put(k + 2, 4, { v: 12 + k });
    }
    return bookFile("Palings.xlsx", [s]);
  };
  const widthFor = async (heading: string): Promise<number> => {
    const said = await findings(list(heading, "To be bound with wire at the foot"), list(heading, "Sound"));
    expect(said).toEqual([expect.stringContaining('sheet "Palings", B3: shows its text cut off by a filled cell past the empty ones it runs over')]);
    return Number(/ Width (\d+) shows it whole \(it is 16\)/u.exec(said[0] ?? "")?.[1]);
  };
  const [headed, bare] = [await widthFor("Checked by"), await widthFor("")];
  expect(bare).toBeGreaterThan(16);
  expect(headed - bare).toBe(10);
});

it("says a heading the change wrote once, with what it wrote", async () => {
  const said = await findings(palings({ beside: "Crossbars", heading: "Dowels to drive in by the spring" }), palings());
  expect(said).toEqual([expect.stringContaining('sheet "Palings", B1: shows its text cut off by the next cell')]);
});

it("says two columns that cut their headings off in one line, each with its own width", async () => {
  const list = (widths: readonly [second: number, third: number]): string => {
    const s = new XSheet("Palings");
    s.cols.push({ min: 1, max: 1, width: 16 }, { min: 2, max: 2, width: widths[0] }, { min: 3, max: 3, width: widths[1] }, { min: 4, max: 4, width: 14 });
    s.line(1, 1, [{ v: "Hurdle" }, { v: "Dowels to drive in" }, { v: "Crossbars to bind with wire" }, { v: "Row" }]);
    for (const [k, name] of ["Wattle", "Hornbeam", "Dogwood"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + k }, { v: 4 + k }, { v: k + 1 }]);
    return bookFile("Palings.xlsx", [s]);
  };
  const said = await findings(list([10, 10]));
  expect(said).toEqual([expect.stringMatching(/^- sheet "Palings", B1, C1: show their text cut off by the next cell\. Set the width of column B to \d+(?:\.\d+)?, C to \d+(?:\.\d+)?, or wrap them/u)]);
  const [, second, third] = /column B to ([\d.]+), C to ([\d.]+)/u.exec(said[0] ?? "") ?? [];
  expect(await findings(list([Number(second), Number(third)]))).toEqual([]);
});

it("says of a long store's texts only a heading that is cut, of a short list each", async () => {
  const store = (rows: number, heading = "Remark"): string => {
    const s = new XSheet("Palings");
    s.cols.push({ min: 1, max: 3, width: 12 });
    s.line(1, 1, [{ v: "Hurdle" }, { v: heading }, { v: "Dowels" }]);
    for (let r = 2; r <= rows; r++) s.line(r, 1, [{ v: `Hurdle ${r}` }, { v: r === 30 ? "Split at the foot, to be bound with wire" : "Sound" }, { v: r }]);
    return bookFile("Palings.xlsx", [s]);
  };
  expect(await findings(store(1200))).toEqual([]);
  expect(await findings(store(1200, "Remark of the hurdle maker"))).toEqual([expect.stringMatching(/"Palings", B1.*text cut off/u)]);
  expect(await findings(store(40))).toEqual([expect.stringMatching(/"Palings", B30.*text cut off/u)]);
});

/** Sheet "Palings": three hurdles and, under them, the lines given, each with its row; then a note two rows further down. */
function putUnder(lines: readonly (readonly [row: number, name: string])[], note: number): string {
  const s = new XSheet("Palings");
  s.cols.push({ min: 1, max: 1, width: 16 }, { min: 2, max: 2, width: 12 });
  s.line(1, 1, [{ v: "Hurdle" }, { v: "Dowels" }]);
  for (const [k, name] of ["Wattle", "Hornbeam", "Dogwood"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + k }]);
  for (const [row, name] of lines) s.line(row, 1, [{ v: name }, { v: row }]);
  s.put(note, 1, { v: "Counted in March." });
  return bookFile("Palings.xlsx", [s]);
}

it("names a label cut off in a row put in under a list, with the blank rows below it moved down", async () => {
  const old = putUnder([], 6);
  const cut = "Hazel, from the lower wood and the hedge";
  const said = (row: number): RegExp => new RegExp(`^- sheet "Palings", A${row}: shows its text cut off by the next cell\\.`, "u");
  expect(await findings(putUnder([[5, cut]], 7), old)).toEqual([expect.stringMatching(said(5))]);
  expect(await findings(putUnder([[5, "Hazel"], [6, cut]], 8), old)).toEqual([expect.stringMatching(said(6))]);
  expect(await findings(putUnder([[5, cut], [7, "Osier"]], 8), old)).toEqual([expect.stringMatching(said(5))]);
  expect(await findings(putUnder([[5, "Osier"], [7, cut]], 8), old)).toEqual([expect.stringMatching(said(7))]);
});
