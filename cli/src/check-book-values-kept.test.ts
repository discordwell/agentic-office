// ao check on a workbook whose formulas a program saved without their values: one that reads nothing the change touched
// comes to what Excel last stored for it, though ao works it out otherwise or not at all; and where ao's own reckoning
// did not give Excel's value before the change, it neither names an error nor stores a value after it.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { bookWorked } from "@agentic-office/service/ao/check";
import { readBook } from "@agentic-office/service/ao/found";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** What Excel gives each of these, the last from an add-in; ao gives the first an error and has not the last. */
const FORMULAS: readonly (readonly [string, NonNullable<XCell["v"]>])[] = [
  ["B2*AVEDEV(TRUE,FALSE)", 15],
  ["C2+1", 16],
  ["SUM(B2:B3)", 71],
  ['[1]!POURED("Porter")', 30],
  ["B3*2", 82],
];
/** Sheet "Kegs": two taps with what each poured, and the formulas in column C, with their values or without. */
function kegs(poured: number, valued: boolean): string {
  const s = new XSheet("Kegs");
  s.line(1, 1, [{ v: "Tap" }, { v: "Poured" }]);
  s.line(2, 1, [{ v: "Porter" }, { v: poured }]);
  s.line(3, 1, [{ v: "Mild" }, { v: 41 }]);
  for (const [k, [f, v]] of FORMULAS.entries()) s.put(k + 2, 3, valued ? { f, v } : { f });
  return bookFile("Kegs.xlsx", [s]);
}
const ao = async (...args: string[]): Promise<string> => (await runAo(["check", ...args], { PATH: "" })).text;

it("stores Excel's own value of each formula where nothing it reads changed", async () => {
  const [old, now] = [kegs(30, true), kegs(30, false)];
  const said = await ao(now, "--against", old);
  expect(said).not.toMatch(/#DIV|#NAME/u);
  expect(said).toContain("Run ao check on it with --values, which works them out and stores them");
  expect(await ao(now, "--against", old, "--values")).toMatch(/^Stored the values of 5 formulas: .*C2 "" → 15.*C5 "" → 30/su);
  expect(await ao(now, "--against", old)).toBe(`Kegs.xlsx against Kegs.xlsx: the two files are the same, so there is no change to check.`);
});

it("does not promise every value where there was no time to work them out", () => {
  const [was, now] = [kegs(30, true), kegs(30, false)].map((f) => readBook(readFileSync(f)));
  if (typeof was !== "object" || typeof now !== "object") throw new Error("two books");
  expect(bookWorked(was, now, [], false).map((f) => f.fix)).toEqual(["Run ao check on it with --values, which stores what ao works out; Excel fills the rest when it opens the file"]);
});

it("leaves for Excel what reads the change through a formula ao does not reckon as Excel did", async () => {
  const [old, now] = [kegs(30, true), kegs(34, false)];
  expect(await ao(now, "--against", old)).not.toMatch(/#DIV|#NAME/u);
  const said = await ao(now, "--against", old, "--values");
  expect(said).toMatch(/^Stored the values of 3 formulas: .*C4 "" → 75.*C5 "" → 30.*C6 "" → 82/su);
  expect(said).toContain("2 formulas hold none still, as ao does not work them out: Kegs!C2:C3.");
});

it("knows a formula that Excel shared down a column once a program wrote it out in each cell", async () => {
  const [old, now] = [kegs(30, true), kegs(30, false)];
  const shared = editedPart(readFileSync(old), "xl/worksheets/sheet1.xml", (text) =>
    text.replace(/<f>B3\*2<\/f><v>82<\/v>/u, '<f t="shared" ref="C6:C7" si="0">B3*2</f><v>82</v>').replace(/<\/sheetData>/u, '<row r="7"><c r="C7"><f t="shared" si="0"/><v>8.5</v></c></row></sheetData>'),
  );
  writeFileSync(old, shared);
  writeFileSync(now, editedPart(readFileSync(now), "xl/worksheets/sheet1.xml", (text) => text.replace(/<\/sheetData>/u, '<row r="7"><c r="C7"><f>B4*2</f></c></row></sheetData>')));
  expect(await ao(now, "--against", old, "--values")).toMatch(/^Stored the values of 6 formulas: /u);
  editedPart(readFileSync(now), "xl/worksheets/sheet1.xml", (text) => {
    expect(text).toContain("<f>B4*2</f><v>8.5</v>");
    return text;
  });
});
