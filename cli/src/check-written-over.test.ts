// ao check on a list whose last entry a change wrote the next one over, in a workbook and in a Word file's table: the
// entry that is gone is named, and nothing where the new one was put in beside it or a cell of it set right.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Entry = readonly [string, string, string, string];
const HEAD: Entry = ["Issue", "Date", "By", "Change"];
const FIRST: readonly Entry[] = [
  ["0.8", "4 May", "RT", "First draft for the plot holders"],
  ["0.9", "11 May", "RT", "Watering turns added"],
  ["1.0", "2 June", "KL", "Compost rules as agreed at the meeting"],
];
const [draft, turns, agreed] = FIRST as readonly [Entry, Entry, Entry];
const NEXT: Entry = ["1.1", "9 June", "RT", "Turns for August filled in"];

const asBook = (entries: readonly Entry[]): string => {
  const s = new XSheet("Issues");
  s.cols.push({ min: 1, max: 3, width: 12 }, { min: 4, max: 4, width: 48 });
  [HEAD, ...entries].forEach((e, k) => s.line(k + 1, 1, e.map((v) => ({ v }))));
  return bookFile("Allotment rules.xlsx", [s]);
};
const asTable = (entries: readonly Entry[]): string => {
  const cell = (t: string): string => `<w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`;
  const rows = [HEAD, ...entries].map((e) => `<w:tr>${e.map(cell).join("")}</w:tr>`).join("");
  const table = `<w:tbl><w:tblPr><w:tblW w:w="8800" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2200"/>'.repeat(4)}</w:tblGrid>${rows}</w:tbl>`;
  return wordFile("Allotment rules.docx", para("These rules hold for every plot on the lower field.") + table + para("The gate is locked at dusk."));
};
const said = (at: string, where: "above" | "below"): string =>
  `- ${at}: the entry "1.0" (2 June, KL, Compost rules as agreed at the meeting) is gone: "1.1" was written over it. Put "1.0" back as it was, ${where} "1.1", unless the request asked for it to go.`;

describe.each([
  ["a workbook", asBook, 'sheet "Issues", row 4', 'sheet "Issues", row 2'],
  ["a Word file", asTable, 'the table "Issue Date By Change"', 'the table "Issue Date By Change"'],
])("ao check on a list of %s", (_, made, last, first) => {
  const lines = async (now: readonly Entry[], was: readonly Entry[]): Promise<string[]> =>
    (await runAo(["check", made(now), "--against", made(was)], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

  it("names the newest entry of a numbered one that the next was written over, at the list's foot or at its head", async () => {
    expect(await lines([draft, turns, NEXT], FIRST)).toEqual([said(last, "above")]);
    expect(await lines([NEXT, turns, draft], FIRST.toReversed())).toEqual([said(first, "below")]);
  });

  it("says nothing of an entry put in after it, of a number set right, or of one that is not the next", async () => {
    expect(await lines([...FIRST, NEXT], FIRST)).toEqual([]);
    expect(await lines([draft, turns, ["1.1", ...agreed.slice(1)] as unknown as Entry], FIRST)).toEqual([]);
    expect(await lines([draft, turns, ["1.4", NEXT[1], NEXT[2], NEXT[3]]], FIRST)).toEqual([]);
  });

  it("names the last row of one with no numbers where two new ones or more begin in its place", async () => {
    const paid: readonly Entry[] = [["4 May", "Ash", "Seed", "12.50"], ["11 May", "Birch", "Twine", "30.00"], ["2 June", "Cole", "Netting", "18.00"]];
    const [ash, birch, cole] = paid as readonly [Entry, Entry, Entry];
    const more: readonly Entry[] = [["9 June", "Dunn", "Water butt", "21.00"], ["11 June", "Esk", "Gloves", "7.00"]];
    expect(await lines([ash, birch, ...more], paid)).toEqual([
      `- ${last}: the last row of the list as it was (2 June, Cole, Netting, 18.00) is gone: the new rows begin in its place. Put it back above them, unless the request asked for it to go.`,
    ]);
    // Put in under it; one row in place of another; a cell of it set right, and rows under it; the list in another order.
    for (const now of [[...paid, ...more], [ash, birch, more[0] ?? HEAD], [ash, birch, ["2 June", "Cole", "Netting", "19.00"], ...more], [cole, ash, birch, ...more]] satisfies (readonly Entry[])[]) expect(await lines(now, paid)).toEqual([]);
  });
});
