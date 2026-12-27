// ao check on a workbook's long texts wrapped in a narrow column beside empty cells: named with the way to give them
// their width, never with a row to make higher; and done as said, nothing is left to say.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const TITLE = "Moorings let by the week from the first of May";
const LONG = "Every berth on the north bank and the south bank, with the week each was let, whom to, and what is still owed on it at the end of the season";

interface Look {
  readonly wrap?: boolean;
  /** The long text merged over the table's width, its row as high as that takes. */
  readonly merged?: boolean;
  readonly height?: number;
  /** The row that is so high. */
  readonly high?: number;
  readonly note?: string;
}
/** Sheet "Berths": a title and a longer text over a list whose first column is 7 wide. */
function berths({ wrap = true, merged = false, height, high = 2, note = "" }: Look = {}): string {
  const s = new XSheet("Berths");
  s.cols.push({ min: 1, max: 1, width: 7 }, { min: 2, max: 4, width: 22 });
  s.line(1, 1, [{ v: TITLE, s: { wrap } }]);
  s.line(2, 1, [{ v: LONG, s: { wrap: wrap || merged } }, { v: note }].slice(0, note === "" ? 1 : 2));
  if (merged) s.merges.push("A2:D2");
  s.line(4, 1, ["No.", "Berth", "Let to", "Owed"].map((v) => ({ v })));
  for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) s.line(k + 5, 1, [{ v: k + 1 }, { v: name }, { v: "a skiff" }, { v: 12 + k }]);
  const file = bookFile("Moorings.xlsx", [s]);
  if (height !== undefined) writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", (xml) => xml.replace(`<row r="${high}"`, `<row r="${high}" ht="${height}" customHeight="1"`)));
  return file;
}

it("names them, with the wrap to take off and the cells to merge", async () => {
  const [line, ...rest] = await findings(berths(), berths({ wrap: false }));
  expect(rest).toEqual([]);
  expect(line).toMatch(/^- sheet "Berths", A1 to A2: are texts wrapped in a column 7 wide with empty cells beside them, a word or two to a line: A2 takes \d\d lines or more\. Take the wrap off A1, which then runs on over the empty cells \(openpyxl: cell\.alignment = Alignment\(wrap_text=False\)\); merge A2 to D2, wrap the text there and make row 2 \d+ points high\.$/u);
  const height = Number(/make row 2 (\d+) points/u.exec(line ?? "")?.[1]);
  expect(await findings(berths({ wrap: false, merged: true, height }), berths({ wrap: false }))).toEqual([]);
});

it("asks for the height to go with the wrap that it was stored for", async () => {
  const [line = ""] = await findings(berths({ height: 90, high: 1 }), berths({ wrap: false }));
  expect(line).toContain("Take the wrap off A1, which then runs on over the empty cells (openpyxl: cell.alignment = Alignment(wrap_text=False)), and take the height off row 1, stored for the wrapped text; merge A2 to D2,");
  const [low = ""] = await findings(berths({ height: 15, high: 1 }), berths({ wrap: false }));
  expect(low).toContain("(wrap_text=False)); merge A2 to D2,");
});

it("asks for no higher row for one whose row shows its first line alone", async () => {
  expect((await findings(berths({ height: 15 }), berths({ wrap: false }))).join("\n")).not.toMatch(/too low|Make row/u);
});

it("says nothing of one that stood so before, or beside a filled cell", async () => {
  expect(await findings(berths(), berths())).toEqual([]);
  expect((await findings(berths({ note: "North" }), berths({ wrap: false, note: "North" }))).join("\n")).not.toContain("A1 to A2");
});

/** A sheet of notes in one column. */
const notes = (width: number | null, wrap: boolean, short = false): string => {
  const s = new XSheet("Read me");
  if (width !== null) s.cols.push({ min: 1, max: 1, width });
  ["Moorings", "Agreements finished before December are excluded throughout: whoever reopened afterwards appears separately, underneath everybody else, including neighbours whose agreements started afterwards.", "Transferred moorings count towards their previous leaseholder until somebody confirms otherwise in writing."].forEach((v, k) => s.line(k + 1, 1, [{ v: short ? v.slice(0, 12) : v, s: { wrap: wrap && k > 0 } }]));
  return bookFile("Moorings.xlsx", [s]);
};

it("asks for a wider column where notes stand so in the only one of their sheet, and for that width with the wrap where they run on", async () => {
  expect(await findings(notes(null, true), notes(null, false, true))).toEqual([expect.stringMatching(/^- sheet "Read me", A2 to A3: are texts wrapped in a column [89] wide .* Set column A to width (?:75|90)\.$/u)]);
  const [line = "", ...rest] = await findings(notes(null, false), notes(null, false, true));
  expect({ line, rest }).toEqual({ line: expect.stringMatching(/run on over the empty cells.* and not 1\. Set column A to width (?:75|90) and wrap A2 to A3 there\.$/u), rest: [] });
  expect(await findings(notes(Number(/to width (\d+)/u.exec(line)?.[1]), true), notes(null, false, true))).toEqual([]);
});

it("says nothing of a long note wrapped in the last column of a list that has no room for a wider one", async () => {
  const list = (wrap: boolean, note = `${LONG}, and by whom`): string => {
    const s = new XSheet("Berths");
    [7, 22, 22, 22, 9].forEach((width, k) => s.cols.push({ min: k + 1, max: k + 1, width }));
    s.line(1, 1, ["No.", "Berth", "Let to", "By", "Seen"].map((v) => ({ v })));
    for (let r = 2; r <= 9; r++) s.line(r, 1, [{ v: r - 1 }, { v: `Berth ${r}` }, { v: "a skiff" }, { v: "Per Strand" }]);
    s.put(12, 5, { v: note, s: { wrap } });
    return bookFile("Moorings.xlsx", [s]);
  };
  expect(await findings(list(true), list(false, "All seen"))).toEqual([]);
  expect(await findings(list(false), list(false, "All seen"))).toEqual([expect.stringMatching(/ Wrap E12 in its column, or set the print area to A1:E9/u)]);
});
