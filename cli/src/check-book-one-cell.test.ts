// ao check on formulas that Excel works out for a whole range only as array formulas, entered as plain ones.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const FISH = [["Pilchard", 12, 18], ["Sprat", 9, 11], ["Gurnard", 7, 36], ["Sprat", 3, 28]] as const;
/** Sheet "Landed": four catches in rows 2 to 5, a formula in E3 beside them and others from row 8 down in B. */
function book(beside: XCell, ...under: XCell[]): string {
  const s = new XSheet("Landed");
  s.cols.push({ min: 1, max: 6, width: 14 });
  s.line(1, 1, [{ v: "Fish" }, { v: "Crates" }, { v: "Price" }]);
  for (const [k, [name, crates, price]] of FISH.entries()) s.line(k + 2, 1, [{ v: name }, { v: crates }, { v: price }]);
  s.put(3, 5, beside);
  for (const [k, c] of under.entries()) s.put(k + 8, 2, c);
  return bookFile("Landed.xlsx", [s]);
}
const whole = (at: string, f: string, v: number): XCell => ({ f, v, store: { kind: "array", ref: at, dynamic: false } });
async function said(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("array formula"));
}

it("names a range that Excel takes one cell of, or #VALUE! for, in a function of a list", async () => {
  const [ifs, product, best] = ['SUM(IF(A2:A5="Sprat",B2:B5))', "SUM(B2:B5*C2:C5)", 'SUMPRODUCT(IF(A2:A5="Sprat",C2:C5))'];
  const now = book({ f: product, v: 640 }, { f: ifs, v: 12 }, { f: best, v: 39 });
  const [beside, under, ...more] = await said(now, book(whole("E3", product, 640), whole("B8", ifs, 12), whole("B9", best, 39)));
  expect(beside).toMatch(/^- sheet "Landed", E3: .* B3 alone of B2:B5 .*`=SUMPRODUCT\(B2:B5\*C2:C5\)`/u);
  expect(under).toMatch(/^- sheet "Landed", B8 to B9: .*#VALUE!.*ArrayFormula\("B8"/u);
  expect(more).toEqual([]);
});

it("says nothing of a function that takes the range whole, nor of an array formula", async () => {
  const plain = ["SUMPRODUCT(B2:B5*C2:C5)", "SUM(IF(B2>9,B2:B5,C2:C5))", 'LOOKUP(2,1/(A2:A5="Sprat"),B2:B5)', 'MATCH(1,INDEX((A2:A5="Sprat")*(B2:B5=3),0),0)', 'SUM(SUMIF(A2:A5,{"Sprat","Ling"},B2:B5))'];
  expect(await said(book(whole("E3", "SUM(B2:B5*C2:C5)", 640), ...plain.map((f) => ({ f, v: 1 }))))).toEqual([]);
});

it("stores no value of the whole range for one, which Excel does not show", async () => {
  const now = book({ f: "SUM(B2:B5*C2:C5)" }, { f: "SUM(B2:B5)" }, { f: "SUM(LEN(A2:A5))" }, { f: "SUM(B2:B5*C2:C5)", store: { kind: "array", ref: "B10", dynamic: false } });
  const { text } = await runAo(["check", now, "--values"], { PATH: "" });
  expect(text).toMatch(/^Stored the values of 2 formulas: .*B8 "" → 31\b.*B10 "" → 651\b/u);
});
