// ao check on totals that a change put into an empty column and left plain beside the bold ones of the year before.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const [BOLD, TONNES, BOLD_TONNES] = [{ font: { bold: true } }, { numFmt: "#,##0.0" }, { numFmt: "#,##0.0", font: { bold: true } }] as const;
const HAY = ["Upper", "Lower", "Mill"];

/** Sheet "Year": last year's tonnes in column C with bold totals, and this year's in column B where `total` gives the look of theirs; `short`: how many rows its totals leave out. */
function year(total: XCell["s"] | null, { bold = true, short = 0 }: { readonly bold?: boolean; readonly short?: number } = {}): string {
  const s = new XSheet("Year");
  s.cols.push({ min: 1, max: 3, width: 14 });
  const now = (cell: XCell): XCell => (total === null ? { v: "" } : cell);
  s.line(1, 1, ["Field", "This year", "Last year"].map((v) => ({ v, s: BOLD })));
  HAY.forEach((v, k) => s.line(k + 2, 1, [{ v }, now({ v: 41.5 + k, s: TONNES }), { v: 38.5 + k, s: TONNES }]));
  const last = bold ? BOLD_TONNES : TONNES;
  s.line(5, 1, [{ v: "Hay in all", s: BOLD }, now({ f: `SUM(B2:B${4 - short})`, v: 127.5, ...(total == null ? {} : { s: total }) }), { f: "SUM(C2:C4)", v: 118.5, s: last }]);
  return bookFile("Year.xlsx", [s]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("not bold"));
}

it("names new totals that are not bold beside the same ones that are", async () => {
  expect(await said(year(TONNES), year(null))).toEqual(['- sheet "Year", B5: the new total is not bold, as the same one beside it (C5) and the name of its row are. Set it bold.']);
});

it("says nothing where they are bold, or those beside them are not, or it is another formula, or it stood so", async () => {
  expect(await said(year(BOLD_TONNES), year(null))).toEqual([]);
  expect(await said(year(TONNES, { bold: false }), year(null, { bold: false }))).toEqual([]);
  expect(await said(year(TONNES, { short: 1 }), year(null))).toEqual([]);
  expect(await said(year(TONNES), year(TONNES))).toEqual([]);
});
