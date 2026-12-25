// ao check on a workbook a program wrote with rows held lower than their text: each sheet's in one line with the height
// that shows each, texts merged over columns apart, which Excel fits no row to; and nothing of a row that shows its text
// whole, that has no set height, or that was as low before.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** Three lines of 15 points each in a column 34 wide, two over 48. */
const LONG = "Take the shelves out, wash them in warm water, dry them, and put each back on the hooks it came from.";

/** Sheet "Chores": three nooks, each with what is done there, wrapped in a column 34 wide, and a line of large type under them. Rows get the heights given. */
function chores(heights: Readonly<Record<number, number>>, more?: (s: XSheet) => void): string {
  const s = new XSheet("Chores");
  s.cols.push({ min: 1, max: 1, width: 14 }, { min: 2, max: 2, width: 34 });
  s.line(1, 1, [{ v: "Nook" }, { v: "What is done" }]);
  for (const [k, [room, work]] of [["Larder", LONG], ["Scullery", "Wipe the sink."], ["Bootrack", LONG]].entries())
    s.line(k + 2, 1, [{ v: room ?? "" }, { v: work ?? "", s: { wrap: true } }]);
  s.put(6, 1, { v: "Yearly turnout", s: { font: { size: 24 } } });
  more?.(s);
  const file = bookFile("Chores.xlsx", [s]);
  let bytes: Uint8Array = new Uint8Array(readFileSync(file));
  for (const [row, height] of Object.entries(heights))
    bytes = withPart(bytes, "xl/worksheets/sheet1.xml", `<row r="${row}"`, `<row r="${row}" ht="${height}" customHeight="1"`);
  writeFileSync(file, bytes);
  return file;
}

it("names a row held lower than its wrapped text, with the height that shows it", async () => {
  expect(await findings(chores({ 2: 15 }), chores({}))).toEqual([
    '- sheet "Chores", B2: its row is too low for the text, which shows 1 of its 3 lines. Make row 2 45 points high, or take the height off, so that Excel fits it.',
  ]);
});

it("names all of a sheet in one line, a line of large type cut through too, with no old file known", async () => {
  expect(await findings(chores({ 2: 15, 3: 15, 4: 15, 6: 15 }))).toEqual([
    '- sheet "Chores", B2, B4 and A6: their rows are too low for the text, which shows 1 of its 3 lines in the first. Make rows 2 and 4 45 points high, row 6 33, or take the heights off, so that Excel fits them.',
  ]);
});

it("names a long text merged over columns, whose row Excel leaves at one line", async () => {
  const note = (s: XSheet): void => {
    s.put(8, 1, { v: LONG, s: { wrap: true } });
    s.merges.push("A8:B8");
  };
  expect(await findings(chores({}, note), chores({}))).toEqual([
    '- sheet "Chores", A8: Excel shows 1 of the 2 lines of its text, as it fits no row to merged cells. Make row 8 30 points high.',
  ]);
  expect(await findings(chores({ 8: 30 }, note))).toEqual([]);
});

it("says of two such texts how much shows of the first, and that the other is cut too", async () => {
  const notes = (s: XSheet): void => {
    for (const row of [8, 10]) {
      s.put(row, 1, { v: LONG, s: { wrap: true } });
      s.merges.push(`A${row}:B${row}`);
    }
  };
  expect(await findings(chores({}, notes), chores({}))).toEqual([
    '- sheet "Chores", A8 and A10: Excel shows 1 of the 2 lines of the text in A8, and not all of those in the other, as it fits no row to merged cells. Make rows 8 and 10 30 points high.',
  ]);
});

it("says nothing of rows that show their text, that fit themselves, or that were as low before", async () => {
  expect(await findings(chores({ 2: 45, 3: 15, 4: 60, 6: 33 }))).toEqual([]);
  expect(await findings(chores({}))).toEqual([]);
  expect(await findings(chores({ 2: 15 }, (s) => s.put(3, 3, { v: "Alcove" })), chores({ 2: 15 }))).toEqual([]);
});

it("says nothing of a height that Excel fitted to its text and openpyxl wrote again as one set by hand, till the text grows", async () => {
  const excel = chores({ 2: 30 });
  writeFileSync(excel, withPart(new Uint8Array(readFileSync(excel)), "xl/worksheets/sheet1.xml", 'ht="30" customHeight="1"', 'ht="30"'));
  expect(await findings(chores({ 2: 30 }), excel)).toEqual([]);
  expect(await findings(chores({ 2: 30 }, (s) => s.put(2, 2, { v: `${LONG} Then sweep.`, s: { wrap: true } })), excel)).toEqual([expect.stringContaining("B2: its row is too low for the text, which shows 2 of its")]);
});

it("asks for no high row where a note in a narrow column can run on over the empty cells beside it", async () => {
  /** A summary with its notes in column C, 14 wide, over a list as wide as the notes are long. */
  const summary = (beside: boolean) => (s: XSheet): void => {
    s.cols.push({ min: 3, max: 9, width: 14 });
    s.line(8, 1, [{ v: "Larder" }, { v: 14 }, { v: LONG, s: { wrap: true } }, ...(beside ? [{ v: "Yes" }] : [])]);
    s.line(10, 1, ["Nook", "Cloths", "Brushes", "Soap", "Wax", "Hooks", "Jars", "Lids", "Crates"].map((v) => ({ v })));
  };
  const low = async (beside: boolean): Promise<string[]> => (await findings(chores({ 8: 30 }, summary(beside)), chores({}))).filter((l) => l.includes("too low"));
  expect(await low(false)).toEqual([
    '- sheet "Chores", C8: its row is too low for the text, which shows 2 of its 7 lines. Take the wrap off C8, which then runs on over the empty cells beside it (openpyxl: cell.alignment = Alignment(wrap_text=False)), and the height off its row.',
  ]);
  expect(await low(true)).toEqual([expect.stringMatching(/Make row 8 \d+ points high, or take the height off, so that Excel fits it\.$/u)]);
});
