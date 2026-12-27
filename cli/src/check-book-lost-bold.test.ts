// ao check on a bold label that a script wrote anew a row further down, or with more words, and left plain.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOLD = { font: { bold: true } };
/** Sheet "Boats": a title, a list with its heading, and its mean under it; `mean`: the row and the look of the label there. */
function boats(names: readonly string[], mean: string, look: XCell["s"] | null, title: XCell["s"] | null = BOLD): string {
  const s = new XSheet("Boats");
  const cell = (v: string, st: XCell["s"] | null): XCell => (st === null || st === undefined ? { v } : { v, s: st });
  s.line(1, 1, [cell("Days on the water", title)]);
  s.line(3, 1, ["Boat", "Days"].map((v) => cell(v, BOLD)));
  names.forEach((v, k) => s.line(k + 4, 1, [{ v }, { v: 41 + k }]));
  s.line(names.length + 5, 1, [cell(mean, look), { f: `AVERAGE(B4:B${names.length + 3})`, v: 42 }]);
  return bookFile("Boats.xlsx", [s]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("bold"));
}
const [THREE, FOUR] = [["Skiff", "Gig", "Barge"], ["Skiff", "Gig", "Barge", "Punt"]];

it("names a bold label that is plain since it moved down, with more words too", async () => {
  expect(await said(boats(FOUR, "Mean of all", null), boats(THREE, "Mean of all", BOLD))).toEqual([
    '- sheet "Boats", A9: "Mean of all" was bold in A8 and is plain now, while the sheet\'s other bold words are bold still. Set it bold (openpyxl: the look goes with the cell, not with the value).',
  ]);
  expect(await said(boats(THREE, "Mean of all (days)", null), boats(THREE, "Mean of all", BOLD))).toEqual([expect.stringContaining('"Mean of all (days)" was bold in A8')]);
});

it("says nothing where it is bold, where bold was taken off words that stand as they stood, or off most of the sheet", async () => {
  expect(await said(boats(FOUR, "Mean of all", BOLD), boats(THREE, "Mean of all", BOLD))).toEqual([]);
  expect(await said(boats(THREE, "Mean of all", null), boats(THREE, "Mean of all", BOLD))).toEqual([]);
  expect(await said(boats(THREE, "Mean of the boats", null), boats(THREE, "Mean of all", BOLD))).toEqual([]);
});

it("says nothing of a part's heading that became a row with its figure, and names one that only moved", async () => {
  const budget = (...rows: readonly (readonly [v: string, n: number | null, isBold: boolean])[]): string => {
    const s = new XSheet("Budget");
    s.line(1, 1, [{ v: "Budget 2031", s: BOLD }]);
    rows.forEach(([v, n, isBold], k) => s.line(k + 3, 1, [isBold ? { v, s: BOLD } : { v }, ...(n === null ? [] : [{ v: n }])]));
    return bookFile("Budget.xlsx", [s]);
  };
  const [costs, income] = [[["Running costs", null, true], ["Rent", 400, false]], [["Income", null, true], ["Dues", 900, false]]] as const;
  const old = budget(...costs, ["Insurance", null, true], ["Skiffs", 210, false], ["Lofts", 95, false], ...income);
  expect(await said(budget(...costs, ["Fuel", 120, false], ["Insurance", 305, false], ...income), old)).toEqual([]);
  expect(await said(budget(...costs, ["Fuel", 120, false], ["Insurance", null, false], ["Skiffs", 210, false], ["Lofts", 95, false], ...income), old)).toEqual([expect.stringContaining('"Insurance" was bold in A5 and is plain now')]);
});

it("says nothing of a row that is called what the heading of its column was, once that heading says another word", async () => {
  const book = (third: string, rows: readonly (readonly [string, XCell["s"] | null])[]): string => {
    const s = new XSheet("Refit");
    s.line(1, 1, [{ v: "Refit 2031", s: BOLD }]);
    s.line(3, 1, ["Boat", "Coats", third, "Cost"].map((v) => ({ v, s: BOLD })));
    ["Skiff", "Gig", "Barge"].forEach((v, k) => s.line(k + 4, 1, [{ v }, { v: 2 + k }, { v: `Week ${k + 8}` }, { v: 60 + 5 * k }]));
    rows.forEach(([v, look], k) => s.line(k + 8, 3, [look === null || look === undefined ? { v } : { v, s: look }, { v: 195 + k }]));
    return bookFile("Refit.xlsx", [s]);
  };
  expect(await said(book("Ready", [["Boats", null], ["Varnish", null], ["Total", BOLD]]), book("Varnish", [["Total", BOLD]]))).toEqual([]);
});
