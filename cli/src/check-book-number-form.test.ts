// ao check on a workbook whose texts a script made numbers of, "R 187 750" or "12 March 2027": those left without the
// number format that the other numbers of their column have are named once, with the format.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const RAND = '"R" #,##0.00';
const DAY = "dd/mm/yyyy";
const PIECES = ["Winch", "Cleat", "Shackle", "Fairlead", "Tarpaulin", "Davit"];
/** Sheet "Rigging": a line a piece with what it cost and when it was bought. */
function book(cost: readonly XCell[], bought: readonly XCell[] = cost.map((_, k) => ({ v: 46_500 + k, s: { numFmt: DAY } }))): string {
  const s = new XSheet("Rigging");
  s.cols.push({ min: 1, max: 3, width: 18 });
  s.line(1, 1, [{ v: "Piece" }, { v: "Cost" }, { v: "Procured" }]);
  for (const [k, name] of PIECES.entries()) s.line(k + 2, 1, [{ v: name }, cost[k] ?? null, bought[k] ?? null]);
  return bookFile("Rigging.xlsx", [s]);
}
const rand = (v: number): XCell => ({ v, s: { numFmt: RAND } });

describe("ao check on texts that a change made numbers of", () => {
  it("names those without the form of the prices beside them, once, with the format", async () => {
    const old = book([rand(1200), { v: "R 187 750" }, rand(340.5), { v: "R 2 400,50" }, rand(90), rand(75)]);
    expect(await findings(book([rand(1200), { v: 187_750 }, rand(340.5), { v: 2400.5 }, rand(90), rand(75)]), old)).toEqual([
      `- sheet "Rigging", B3 and B5: numbers now, which were text, without the number format of the others in their column: B3 shows "187750" and would show "R 187,750.00" with it. Give them their column's format, \`"R" #,##0.00\`.`,
    ]);
    expect(await findings(book([rand(1200), rand(187_750), rand(340.5), rand(2400.5), rand(90), rand(75)]), old)).toEqual([]);
  });

  it("names a date that shows as its day's number", async () => {
    const cost = PIECES.map((_, k) => rand(10 * k + 5));
    const days = (third: XCell): XCell[] => PIECES.map((_, k) => (k === 2 ? third : { v: 46_500 + k, s: { numFmt: DAY } }));
    expect(await findings(book(cost, days({ v: 46_458 })), book(cost, days({ v: "12 March 2027" })))).toEqual([
      `- sheet "Rigging", C4: a number now, which was text, without the number format of the others in its column: C4 shows "46458" and would show "12/03/2027" with it. Give it its column's format, \`dd/mm/yyyy\`.`,
    ]);
    // As openpyxl writes a date that a script gives it.
    const [line] = await findings(book(cost, days({ v: 46_458, s: { numFmt: "yyyy-mm-dd h:mm:ss" } })), book(cost, days({ v: "12.03.27" })));
    expect(line).toContain('C4 shows "2027-03-12 0:00:00" and would show "12/03/2027" with it.');
  });

  it("names those of each column where a script made both prices and dates of texts, under a heading that is a year", async () => {
    const cells = (texts: boolean): string => {
      const s = new XSheet("Rigging");
      s.cols.push({ min: 1, max: 3, width: 18 });
      s.line(1, 1, [{ v: "Piece" }, { v: 2027 }, { v: "Procured" }]);
      const turned = (r: number): readonly [XCell, XCell] | null =>
        r === 3 ? [texts ? { v: "R 187 750" } : { v: 187_750 }, { v: 46_405, s: { numFmt: DAY } }] : r === 4 ? [rand(340.5), texts ? { v: "12 March 2027" } : { v: 46_458 }] : null;
      for (const [k, name] of PIECES.entries()) s.line(k + 2, 1, [{ v: name }, ...(turned(k + 2) ?? [rand(1200 + k), { v: 46_391 + k, s: { numFmt: DAY } }])]);
      return bookFile("Rigging.xlsx", [s]);
    };
    expect(await findings(cells(false), cells(true))).toEqual([
      `- sheet "Rigging", B3 and C4: numbers now, which were text, without the number format of the others in their column: B3 shows "187750" and would show "R 187,750.00" with it. Give them their column's format, \`"R" #,##0.00\` in B and \`dd/mm/yyyy\` in C.`,
    ]);
  });

  it("says nothing where the others have no one form, or the text named another money or none", async () => {
    const plain = { v: 187_750 };
    const text = { v: "187,750.00" };
    const euro: XCell = { v: 12, s: { numFmt: '#,##0.00 "€"' } };
    for (const others of [[rand(1200), rand(340.5), euro, rand(90), rand(75)], [{ v: 1200 }, { v: 340.5 }, rand(12), rand(90), rand(75)]] as const)
      expect(await findings(book([others[0], plain, ...others.slice(1)]), book([others[0], text, ...others.slice(1)]))).toEqual([]);
    const prices = [rand(340.5), rand(12), rand(90), rand(75)];
    expect(await findings(book([rand(1200), { v: 12 }, ...prices]), book([rand(1200), { v: "12 months" }, ...prices]))).toEqual([]);
    expect(await findings(book([rand(1200), { v: 12.5 }, ...prices]), book([rand(1200), { v: "12,50 €" }, ...prices]))).toEqual([]);
  });

  it("says nothing of an accounting format that openpyxl writes as Excel's own number for it", async () => {
    const old = book(PIECES.map((_, k) => ({ v: 1200 + k, s: { numFmt: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)' } })));
    const now = editedPart(new Uint8Array(readFileSync(old)), "xl/styles.xml", (text) => {
      const declared = /<numFmt numFmtId="(\d+)" formatCode="_\(\* #,##0_\);[^>]*>/u.exec(text);
      return text.replace(declared?.[0] ?? "", "").replaceAll(`numFmtId="${declared?.[1] ?? ""}"`, 'numFmtId="41"');
    });
    expect(await findings(written("Rigging.xlsx", now), old)).toEqual([]);
  });
});
