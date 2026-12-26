// ao check on a new row of a Word table that lacks what the rows beside it have, as python-docx's `add_row` with
// `cell.text = …` leaves it.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

interface Row {
  readonly words: readonly [string, string, string];
  /** Whether its figures stand at the right, its first word is bold, and what lies under it. */
  readonly right?: boolean;
  readonly bold?: boolean;
  readonly fill?: string;
}
const cell = (words: string, right: boolean, bold: boolean, fill: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr><w:p>${right ? '<w:pPr><w:jc w:val="right"/></w:pPr>' : ""}<w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t>${words}</w:t></w:r></w:p></w:tc>`;
const dues = (...rows: readonly Row[]): string =>
  wordFile("Dues.docx", `${para("Each boat pays once a year.")}<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${[{ words: ["Boat", "Berths", "Due"], bold: true, fill: "1F3864" } as const, ...rows]
    .map(({ words, right = false, bold = false, fill = "" }: Row) => `<w:tr>${words.map((w, c) => cell(w, right && c > 0, bold && c === 0, fill)).join("")}</w:tr>`)
    .join("")}</w:tbl>${para("The list hangs at the slipway.")}`);
const BOATS = [["Skiff", "12", "£150"], ["Gig", "4", "£250"], ["Barge", "2", "£900"], ["Punt", "6", "£90"]] as const;
const CANOE = ["Canoe", "9", "£60"] as const;

async function said(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const FIX = "Set it as the row above is, or put a copy of that row there and write into its runs (python-docx: copy.deepcopy(row._tr)).";

it("names a new row whose figures stand at the left under columns that stand at the right", async () => {
  const rows = BOATS.map((words) => ({ words, right: true }));
  expect(await said(dues(...rows, { words: CANOE }), dues(...rows))).toEqual([
    `- the table "Boat | Berths | Due": in its new row "Canoe | 9 | £60", "Berths" and "Due" stand at the left, where the other rows have them at the right. ${FIX}`,
  ]);
  expect(await said(dues(...rows, { words: CANOE, right: true }), dues(...rows))).toEqual([]);
});

it("names one with no fill and no bold among rows that have both, and two of one fill one after the other", async () => {
  const same = BOATS.map((words) => ({ words, bold: true, fill: "DCE6F1" }));
  expect(await said(dues(...same, { words: CANOE }), dues(...same))).toEqual([
    `- the table "Boat | Berths | Due": in its new row "Canoe | 9 | £60", "Boat" is not bold as in the other rows and the fill of the other rows is missing. ${FIX}`,
  ]);
  const turns = BOATS.map((words, k) => ({ words, fill: k % 2 === 0 ? "DCE6F1" : "" }));
  expect(await said(dues(...turns, { words: CANOE }), dues(...turns))).toEqual([
    '- the table "Boat | Berths | Due": its rows were filled by turns, and two of one fill stand one after the other now, "Punt | 6 | £90" and "Canoe | 9 | £60". Fill the rows by turns again from there on.',
  ]);
  expect(await said(dues(...turns, { words: CANOE, fill: "DCE6F1" }), dues(...turns))).toEqual([]);
});

it("says nothing of a new row where the others differ among themselves, or of one like them", async () => {
  const mixed = BOATS.map((words, k) => ({ words, right: k > 1 }));
  expect(await said(dues(...mixed, { words: CANOE }), dues(...mixed))).toEqual([]);
  const plain = BOATS.map((words) => ({ words }));
  expect(await said(dues(...plain, { words: CANOE }), dues(...plain))).toEqual([]);
});
