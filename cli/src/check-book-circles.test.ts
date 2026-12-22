// ao check on a workbook with formulas that read their own cell, which Excel warns of and shows as 0: a total whose
// range takes its own row in, a fee that is a share of the sum it is part of. Named once, with the range that mends it.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** The lines on circles of a check, with the old file or without. */
async function circles(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("circular"));
}

const FISH = [["Pilchard", 12, 18], ["Sprat", 9, 11], ["Gurnard", 7, 36], ["Ling", 3, 28]] as const;
/** Sheet "Landed": four fish with their crates and price, and under them the cells of a total row. */
function book(total: readonly (XCell | null)[], more: (s: XSheet) => void = () => {}): string {
  const s = new XSheet("Landed");
  s.cols.push({ min: 1, max: 6, width: 14 });
  s.line(1, 1, [{ v: "Fish" }, { v: "Crates" }, { v: "Price" }]);
  for (const [k, [name, crates, price]] of FISH.entries()) s.line(k + 2, 1, [{ v: name }, { v: crates }, { v: price }]);
  s.line(6, 1, [{ v: "Total" }, ...total]);
  more(s);
  return bookFile("Landed.xlsx", [s]);
}
const EXCEL = "Excel warns of a circular reference as it opens the file and shows 0 there";

describe("ao check on formulas that read their own cell", () => {
  it("names totals that take their own row in, with the range that ends above it", async () => {
    const now = book([{ f: "SUM(B2:B6)" }, { f: "SUM(C$2:C$6)" }]);
    const line = `- sheet "Landed", B6 to C6: read their own cells, \`=SUM(B2:B6)\` in B6: ${EXCEL}. Make B6 \`=SUM(B2:B5)\`, and the others so.`;
    expect(await circles(now)).toEqual([line]);
    expect(await circles(now, book([{ f: "SUM(B2:B5)" }, { f: "SUM(C$2:C$5)" }]))).toEqual([line]);
  });

  it("names two cells that read each other, and a column added up in itself", async () => {
    const now = book([{ f: "SUM(B2:B5)" }], (s) => {
      s.line(2, 5, [{ f: "F2*0.1" }, { f: "C2+E2" }]);
      s.line(8, 4, [{ f: "SUM(D:D)" }]);
    });
    expect(await circles(now)).toEqual([
      `- sheet "Landed", D8: reads its own cell, \`=SUM(D:D)\` in D8: ${EXCEL}. Let it read the cells it is to, its own not among them.`,
      `- sheet "Landed", E2 to F2: read one another in a circle, \`=F2*0.1\` in E2 and \`=C2+E2\` in F2: ${EXCEL}. Let one of them read a cell that comes from none of the others.`,
    ]);
  });

  it("says nothing of a range that ends above its cell by ROW, nor of a circle the old file held", async () => {
    expect(await circles(book([{ f: "SUM(B2:INDEX(B:B,ROW()-1))" }, { f: "SUM(C2:OFFSET(C6,-1,0))" }]))).toEqual([]);
    expect(await circles(book([{ f: "SUM(B2:B6)" }], (s) => s.line(8, 1, [{ v: "Checked" }])), book([{ f: "SUM(B2:B6)" }]))).toEqual([]);
  });
});
