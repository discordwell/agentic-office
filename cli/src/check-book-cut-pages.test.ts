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

it("asks for the sheet one page wide with the width that a figure shown as ### needs, and with both it is quiet", async () => {
  const more = [["B3", "Slate", "North", "5 Mar", "7 Mar", 512345678, 80]];
  const [said, ...rest] = await findings(loads({ more }), loads());
  expect(rest).toEqual([]);
  expect(said).toMatch(/^- sheet "Loads", F6: shows ###, not its value\. Width \d+ shows it \(it is 11\): set that width on F, and set the sheet to one page wide \(openpyxl: [^)]*fitToPage = True, page_setup\.fitToHeight = 0\), which otherwise (?:can print|prints) on 2 pages across, not 1\.$/u);
});

it("names the width of each column a title is merged over, and the height that shows it wrapped", async () => {
  const widths = [8, 16, 14, 7, 7, 7, 7];
  const [said, ...rest] = await findings(loads({ widths, title: "Loads held in both of the yards by the middle of March" }), loads({ widths, title: "Loads" }));
  expect(rest).toEqual([]);
  expect(said).toMatch(/Set the width of column A to \d+, B to \d+, C to \d+, or wrap it and make row 1 30 points high, or merge it over D/u);
});
