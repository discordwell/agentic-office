// What ao check asks for on texts cut off, and on figures shown as ###, keeps the sheet's pages across: widths that
// would push its last columns onto a page of their own are not asked for by themselves. A title in merged cells gets
// each column's width by name, or the height its lines take, as Excel fits no row to merged cells.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HEADS = ["Bay", "Load", "Yard", "In", "Out", "Least", "Held"];
const ROWS: readonly (readonly NonNullable<XCell["v"]>[])[] = [
  ["B1", "Tiles", "North", "3 Mar", "9 Mar", 4, 60],
  ["B2", "Sand", "South", "4 Mar", "8 Mar", 5, 75],
];
interface Yard {
  readonly widths?: readonly number[];
  readonly more?: readonly (readonly NonNullable<XCell["v"]>[])[];
  readonly title?: string;
}
/** Sheet "Loads", which one page across just holds: seven columns, those of `more` under them, a title over A:C. */
function loads({ widths = [8, 16, 14, 11, 11, 11, 11], more = [], title }: Yard = {}): string {
  const s = new XSheet("Loads");
  s.cols.push(...widths.map((width, k) => ({ min: k + 1, max: k + 1, width })));
  if (title !== undefined) {
    s.put(1, 1, { v: title });
    s.merges.push("A1:C1");
  }
  for (const [k, row] of [HEADS, ...ROWS, ...more].entries()) s.line(k + 3, 1, row.map((v, c) => (c === 5 && k > 0 ? { v, s: { numFmt: "#,##0.00" } } : { v })));
  return bookFile("Loads.xlsx", [s]);
}
const LONG = ["B3", "Roof battens, sawn, for the barn", "North", "5 Mar", "7 Mar", 6, 80];

it("asks for texts wrapped where the width for one line would push the last columns onto another page", async () => {
  expect(await findings(loads({ more: [LONG] }), loads())).toEqual([
    expect.stringMatching(/^- sheet "Loads", B6: shows its text cut off by the next cell\. Leave column B at width 16 and wrap it: one line would take width \d+, which (?:can print|prints) the sheet on 2 pages across, not 1\.$/u),
  ]);
});

it("reckons the widths of a sheet's columns together, and says so in one line", async () => {
  const widths = [8, 14, 12, 11, 11, 11, 11];
  const both = ["B3", "Roof tiles, grey slate", "North-west", "5 March, before noon", "7 Mar", 6, 80];
  expect(await findings(loads({ widths, more: [both] }), loads({ widths }))).toEqual([
    expect.stringMatching(/^- sheet "Loads", B6, D6: show their text cut off by the next cell\. Leave the columns as wide as they are and wrap them: one line would take B \d+ and D \d+, which (?:can print|print) the sheet on 2 pages across, not 1\.$/u),
  ]);
});

it("asks for a column narrower than the longest word of its texts to be that wide before they are wrapped", async () => {
  const widths = [8, 16, 14, 11, 11, 11, 11];
  const more = [["B3", "Battens", "North", "Waterproofed Monday", "Undelivered to noon", 6, 80]];
  const narrow = widths.map((w, k) => (k === 3 || k === 4 ? 8 : k === 1 ? 12 : w));
  expect(await findings(loads({ widths: narrow, more }), loads({ widths: narrow }))).toEqual([
    expect.stringMatching(/^- sheet "Loads", D6, E6: show their text cut off by the next cell\. Set the width of column D to 1[2-5] and E to 1[1-3], which hold their longest words and wrap them: one line would take D \d+ and E \d+, which (?:can print|print) the sheet on 2 pages across, not 1\.$/u),
  ]);
});

it("asks for the sheet one page wide with the width that a figure shown as ### needs, and with both it is quiet", async () => {
  const more = [["B3", "Slate", "North", "5 Mar", "7 Mar", 512345678, 80]];
  const [said, ...rest] = await findings(loads({ more }), loads());
  expect(rest).toEqual([]);
  expect(said).toMatch(/^- sheet "Loads", F6: shows ###, not its value\. Width \d+ shows it \(it is 11\): set that width on F, and set the sheet to one page wide \(openpyxl: [^)]*fitToPage = True, page_setup\.fitToHeight = 0\), which otherwise (?:can print|prints) on 2 pages across, not 1\.$/u);
});

it("asks for as many pages wide as a wide sheet prints now, where the width for a figure would push its columns onto one more", async () => {
  /** Fourteen figures a row, which two pages across just hold. */
  const wide = (held: number): string => {
    const s = new XSheet("Loads");
    const widths = [8, 7, 14, ...Array.from({ length: 12 }, () => 11)];
    s.cols.push(...widths.map((w, k) => ({ min: k + 1, max: k + 1, width: w })));
    for (const r of [3, 4, 5]) s.line(r, 1, widths.map((_, c) => (c === 0 ? { v: r === 3 ? "Bay" : `B${r}` } : r === 3 ? { v: `Load ${c}` } : { v: c === 1 && r === 5 ? held : 40 + c + r, s: { numFmt: "#,##0.00" } })));
    return bookFile("Loads.xlsx", [s]);
  };
  const [line] = await findings(wide(1234567), wide(45));
  expect(line).toMatch(
    /^- sheet "Loads", B5: shows ###, not its value\. Width 13 shows it \(it is 7\): set that width on B, and set the sheet to 2 pages wide \(openpyxl: sheet_properties\.pageSetUpPr\.fitToPage = True, page_setup\.fitToWidth = 2, page_setup\.fitToHeight = 0\), which otherwise (?:can print|prints) on 3 pages across, not 2\.$/u,
  );
});

it("names the width of each column a title is merged over, and the height that shows it wrapped", async () => {
  const widths = [8, 16, 14, 7, 7, 7, 7];
  const [said, ...rest] = await findings(loads({ widths, title: "Loads held in both of the yards by the middle of March" }), loads({ widths, title: "Loads" }));
  expect(rest).toEqual([]);
  expect(said).toMatch(/Set the width of column A to \d+, B to \d+, C to \d+, or wrap it and make row 1 30 points high, or merge it over D/u);
});

it("names six of the other columns' widths that together cost a page, and counts the rest", async () => {
  const heads = ["Tiles held", "Sand in bags", "Slate, grey", "Battens, cut", "Gravel, wet", "Ropes, tarred", "Paint, green", "Nails, boxed", "Hooks, brass", "Tar, in tins"];
  const bays = (width: number): string => {
    const s = new XSheet("Loads");
    s.cols.push({ min: 1, max: heads.length, width });
    s.line(1, 1, heads.map((v) => ({ v })));
    s.line(2, 1, heads.map((_, k) => ({ v: k + 1 })));
    return bookFile("Loads.xlsx", [s]);
  };
  // "Battens," is longer than a column 7 wide.
  expect(await findings(bays(7), bays(16))).toEqual([
    expect.stringMatching(/one line would take width \d+, which prints the sheet on 2 pages across, not 1, with (?:[B-G] \d+, ){5}G \d+ and 2 more\. 7 more like it: /u),
    expect.stringMatching(/"Loads", D1: .*Width 9 holds its longest word \(it is 7\): set that width on D and wrap it: one line would take width 12, which prints the sheet on 2 pages across, not 1, with /u),
  ]);
});
