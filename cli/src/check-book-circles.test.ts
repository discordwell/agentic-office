// ao check on a workbook with formulas that read their own cell, which Excel warns of and shows as 0: a total whose
// range takes its own row in, a fee that is a share of the sum it is part of, or what is left of a pot that is shared out
// by what is left. Named once, with the range that mends it or the way round.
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

  /** Workbook "Landed" with the shares of a pot by weight on one sheet, and on another the pot, less what is `left` over, and the share of it for a crate. */
  function shares(left: string): string {
    const [s, pot] = [new XSheet("Shares"), new XSheet("Pot")];
    s.cols.push({ min: 1, max: 3, width: 14 });
    pot.cols.push({ min: 1, max: 2, width: 18 });
    s.line(1, 1, [{ v: "Fish" }, { v: "Crates" }, { v: "Share" }]);
    for (const [k, [name, crates]] of FISH.entries()) s.line(k + 2, 1, [{ v: name }, { v: crates }, { f: `ROUND(B${k + 2}*Pot!$B$3,2)` }]);
    s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)" }, { f: "SUM(C2:C5)" }]);
    for (const [k, [name, cell]] of ([["Pot", { v: 620 }], ["Left over", { f: left }], ["For a crate", { f: "(B1-B2)/Shares!B6" }]] as const).entries()) pot.line(k + 1, 1, [{ v: name }, cell]);
    return bookFile("Landed.xlsx", [s, pot]);
  }

  it("names a circle over two sheets with the way round, and asks for that to be mended before the values are stored", async () => {
    const now = shares("B1-Shares!C6");
    const line = `- sheets "Shares" and "Pot": their formulas read one another in a circle, Shares!C2 reads Pot!B3, which reads Pot!B2, which reads Shares!C6, which reads Shares!C2: ${EXCEL}. Let one of them read a cell that comes from none of the others.`;
    const { text } = await runAo(["check", now], { PATH: "" });
    expect(text.split("\n")).toEqual([
      "Landed.xlsx, the worst first:",
      line,
      expect.stringMatching(/^- the workbook, .*: none of the 8 formulas holds a stored value: .*\. Mend the circle that some of them run in first, as it gives them no value; then run ao check on it with --values, which stores what ao works out\.$/u),
    ]);
    expect(await circles(now, shares("0*B1"))).toEqual([line]);
    const stored = (await runAo(["check", now, "--values"], { PATH: "" })).text;
    expect(stored).toMatch(/^Stored the value of 1 formula: .*7 formulas hold none still, as ao does not work them out: .*\. Some run in a circle: mend that first\.$/mu);
    expect(stored).toContain("Mend the circle that some of them run in first");
  });

  it("names the way round of a circle of many cells on one sheet, and the cells that an IF lets read themselves", async () => {
    const now = book([{ f: "SUM(B2:B5)" }], (s) => {
      for (let r = 2; r <= 5; r++) {
        s.put(r, 4, { f: `B${r}*F$2` });
        s.put(r, 5, { f: `IF(B${r}>8,E${r}+1,0)` });
      }
      s.line(1, 4, [{ v: "Fee" }, { v: "Days" }, { v: "Each" }, { v: "Left" }, { v: "Paid" }]);
      s.line(2, 6, [{ f: "G2/B6" }, { f: "620-H2" }, { f: "SUM(D2:D5)" }]);
    });
    expect(await circles(now)).toEqual([
      `- sheet "Landed", E2 to E3: read their own cells, \`=IF(B2>8,E2+1,0)\` in E2: ${EXCEL}. Let each read the cells it is to, its own not among them.`,
      `- sheet "Landed", D2 to D5 and F2 to H2: read one another in a circle, D2 reads F2, which reads G2, which reads H2, which reads D2: ${EXCEL}. Let one of them read a cell that comes from none of the others.`,
    ]);
  });

  it("names one through an IF only where the IF takes the way round", async () => {
    expect(await circles(shares("IF(B1>900,B1-Shares!C6,0)"))).toEqual([]);
    expect(await circles(shares("IF(B1>600,B1-Shares!C6,0)"))).toEqual([expect.stringContaining('sheets "Shares" and "Pot": their formulas read one another in a circle, ')]);
  });

  it("says nothing of a range that ends above its cell by ROW, nor of a circle the old file held", async () => {
    expect(await circles(book([{ f: "SUM(B2:INDEX(B:B,ROW()-1))" }, { f: "SUM(C2:OFFSET(C6,-1,0))" }]))).toEqual([]);
    expect(await circles(book([{ f: "SUM(B2:B6)" }], (s) => s.line(8, 1, [{ v: "Checked" }])), book([{ f: "SUM(B2:B6)" }]))).toEqual([]);
  });
});
