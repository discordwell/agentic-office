// ao check on a new text that is longer than its cell and runs out of the frame of a table's last column, over the empty
// cell beside it.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const LONG = "Not weighed on this day, only in spring";
interface Weirs {
  readonly notes?: readonly string[];
  readonly width?: number;
  readonly wrap?: boolean;
  /** What stands in the column after the last framed one, and whether that is framed too. */
  readonly beside?: string;
  readonly isFramed?: boolean;
  readonly height?: number;
}
/** Sheet "Weirs": three weirs in two framed columns, the second with a note on each. */
function weirs({ notes = ["Yes", "Yes", "Yes"], width = 16, wrap = false, beside, isFramed = true, height }: Weirs = {}): string {
  const s = new XSheet("Weirs");
  const look = isFramed ? ({ border: "thin" } as const) : {};
  s.cols.push({ min: 1, max: 1, width: 16 }, { min: 2, max: 2, width });
  s.line(1, 1, [{ v: "Weir", s: look }, { v: "Weighed", s: look }]);
  for (const [k, name] of ["Upper", "Middle", "Lower"].entries()) {
    s.line(k + 2, 1, [{ v: name, s: look }, { v: notes[k] ?? "", s: { ...look, wrap } }]);
    if (beside !== undefined) s.put(k + 2, 3, { v: beside, s: look });
  }
  const bytes = writeXlsx({ title: "Weirs", sheets: [s], names: [], date1904: false });
  return written("Weirs.xlsx", height === undefined ? bytes : withPart(bytes, "xl/worksheets/sheet1.xml", '<row r="4"', `<row r="4" ht="${height}" customHeight="1"`));
}
const LINE = '- sheet "Weirs", B4: its text is longer than its cell and runs out of the frame, over the empty column C. Wrap it in its cell';

it("names a new text that runs out of the frame of the last column", async () => {
  expect(await findings(weirs({ notes: ["Yes", "Yes", LONG] }), weirs())).toEqual([`${LINE}, with no height set on its row.`]);
  expect(await findings(weirs({ notes: ["Yes", "Yes", LONG], height: 15 }), weirs({ height: 15 }))).toEqual([`${LINE}, and take the height off row 4.`]);
  expect(await findings(weirs({ notes: ["Yes", LONG, LONG] }), weirs())).toEqual([
    '- sheet "Weirs", B3 to B4: their texts are longer than their cells and run out of the frame, over the empty column C. Wrap them in their cells, with no height set on their rows.',
  ]);
});

it("offers a width that holds a short one", async () => {
  const notes = ["Yes", "Yes", "Only in spring"];
  const said = await findings(weirs({ notes, width: 9 }), weirs({ width: 9 }));
  expect(said).toEqual([expect.stringMatching(/ Wrap it in its cell, with no height set on its row, or make column B \d+ wide\.$/u)]);
  const width = Number(/column B (\d+) wide/u.exec(said[0] ?? "")?.[1]);
  expect(await findings(weirs({ notes, width }), weirs({ width: 9 }))).toEqual([]);
});

it("says nothing of a text that fits, is wrapped or has no frame, or where the old list ran out so", async () => {
  const notes = ["Yes", "Yes", LONG];
  expect(await findings(weirs({ notes, width: 44 }), weirs())).toEqual([]);
  expect(await findings(weirs({ notes, wrap: true }), weirs())).toEqual([]);
  expect(await findings(weirs({ notes, isFramed: false }), weirs({ isFramed: false }))).toEqual([]);
  expect(await findings(weirs({ notes }), weirs({ notes }))).toEqual([]);
  expect(await findings(weirs({ notes: ["Yes", `${LONG} and autumn`, LONG] }), weirs({ notes }))).toEqual([]);
  // With no old file known, one that a person saved last is theirs.
  expect(await findings(weirs({ notes }))).toEqual([]);
  // Where it makes the sheet print wider, that is said, with the width at which it takes three lines and not twenty.
  const long = Array.from({ length: 4 }, () => LONG).join(", and ");
  expect(await findings(weirs({ notes: ["Yes", "Yes", long] }), weirs())).toEqual([expect.stringMatching(/^- sheet "Weirs", B4: the text runs on over the empty cells to about column [A-Z], so the sheet prints 2 pages across and not 1\. Set column B to width 60 and wrap B4 there\.$/u)]);
  // Beside a filled cell it is cut off, which is said so.
  expect((await findings(weirs({ notes, beside: "Oak" }), weirs({ beside: "Oak" }))).filter((l) => l.includes("frame"))).toEqual([]);
});
