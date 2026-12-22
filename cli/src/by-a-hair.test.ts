// Words that fit a row of a fixed height by less than Word may need are named by the save that made them so, once: level
// words where a line that breaks a letter sooner makes a line more than the row holds, upright ones with less than a
// letter's room along it. Upright words with no room are cut off, in a row of any height, as no row grows for them.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HEAD = "Whole as measured here, by a hair, since this save";
const CUT = "Word will draw these wrong, made by this save:";

/** A paragraph in Arial 10 pt, single lines, no space before or after: a line is 11.5 pt high. */
const para = (text: string): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** Two lines of the second column, 134.2 pt wide: the first 130.6 pt long, the second 121.7 pt or a short one. */
const TIGHT = "Water the tomatoes and tie in the long shoots to the wires";
const LOOSE = "Water the tomatoes and tie in the long shoots";

interface Row {
  readonly label: string;
  /** The first column's words run up the page. */
  readonly upright?: boolean;
  readonly job: string;
  /** Twentieths of a point, and whether the row may grow. */
  readonly high: number;
  readonly grows?: boolean;
}
/** A plan of two columns, `first` and 2900 twentieths of a point wide, with Word's own margins at a cell's sides. */
const plan = (rows: readonly Row[], first = 567): string =>
  `<w:p><w:r><w:t>Greenhouse plan</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="${first + 2900}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${first}"/><w:gridCol w:w="2900"/></w:tblGrid>${rows
    .map(
      (r) =>
        `<w:tr><w:trPr><w:trHeight w:val="${r.high}"${r.grows === true ? "" : ' w:hRule="exact"'}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${first}" w:type="dxa"/>${r.upright === false ? "" : '<w:textDirection w:val="btLr"/>'}</w:tcPr>${para(r.label)}</w:tc><w:tc><w:tcPr><w:tcW w:w="2900" w:type="dxa"/></w:tcPr>${para(r.job)}</w:tc></w:tr>`,
    )
    .join("")}</w:tbl><w:p/>`;

/** The plan opened and `words` written over `old`, pair by pair: what the save says, and the file. */
async function saved(file: string, pairs: readonly (readonly [old: string, words: string])[]): Promise<string> {
  editBody(file, (lines) => lines.map((l) => pairs.reduce((s, [old, words]) => s.replace(old, words), l)));
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  return r.text;
}
async function opened(rows: readonly Row[], first?: number): Promise<string> {
  const file = wordFile("Greenhouse plan.docx", plan(rows, first));
  await runAo(["open", file], {});
  return file;
}
const lineOf = (file: string, words: string): number => bodyLines(file).findIndex((l) => l.includes(words)) + 1;
/** The lines under a head, to the next line that is no item. */
function under(text: string, head: string): string[] {
  const lines = text.split("\n");
  const from = lines.findIndex((l) => l.startsWith(head));
  if (from < 0) return [];
  const rest = lines.slice(from + 1);
  const to = rest.findIndex((l) => !l.startsWith("- "));
  return to < 0 ? rest : rest.slice(0, to);
}

describe("upright words along a row", () => {
  // "Wednesday" is 52.8 pt long in Arial 10 pt, its letters 5.9 pt wide on average.
  const rows: Row[] = [
    { label: "One", job: "sow leeks", high: 1240 },
    { label: "Two", job: "water", high: 1120 },
    { label: "Six", job: "air the beds", high: 1000 },
    { label: "Ten", job: "feed", high: 1000, grows: true },
  ];

  it("are named with the row's height that holds them: by a hair within a letter of its end, cut off past it", async () => {
    const file = await opened(rows);
    const text = await saved(file, [
      ["One", "Wednesday"],
      ["Two", "Wednesday"],
      ["Six", "Wednesday"],
      ["Ten", "Wednesday"],
    ]);
    const at = (job: string): string => `- body.md line ${lineOf(file, job)}: the upright words of cell 1`;
    expect(under(text, HEAD)).toEqual([
      `${at("water")} fit by a hair, and Word may cut their last letters: 18.6 mm along a row 19.8 mm high; [height 21 mm] before the row's first | gives them room.`,
    ]);
    expect(under(text, CUT)).toEqual([
      `${at("air the beds")} need 18.6 mm along a row 17.6 mm high, which does not grow for them: their last letters are cut off; [height 21 mm] before the row's first | gives them room.`,
      `${at("feed")} need 18.6 mm along a row 17.6 mm high, which does not grow for them: their last letters are cut off; [height at least 21 mm] before the row's first | gives them room.`,
    ]);
    const next = await saved(file, [["sow leeks", "sow chard"]]);
    expect([under(next, HEAD), under(next, CUT)]).toEqual([[], []]);
  });

  it("have room again at the height named", async () => {
    const file = await opened(rows.slice(1, 2));
    expect(under(await saved(file, [["Two", "Wednesday"]]), HEAD)).toHaveLength(1);
    editBody(file, (lines) => lines.map((l) => l.replace("[height 19.8 mm]", "[height 21 mm]")));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(bodyLines(file).some((l) => l.includes("[height 21 mm]"))).toBe(true);
    expect(again.text).not.toContain("by a hair");
  });

  it("are not named where the file had them so, whatever else its row takes", async () => {
    const file = await opened([{ label: "Wednesday", job: "water", high: 1120 }]);
    const text = await saved(file, [["water", "water twice"]]);
    expect(text).not.toContain("by a hair");
  });

  it("are not named where a line breaks between two of them and the cell is wide enough for both", async () => {
    const file = await opened([{ label: "One", job: "water", high: 700 }], 1134);
    const text = await saved(file, [["One", "Early shift"]]);
    expect([under(text, HEAD), under(text, CUT)]).toEqual([[], []]);
  });

  it("are measured an em a letter in Chinese", async () => {
    const file = await opened([
      { label: "One", job: "water", high: 1120 },
      { label: "Two", job: "feed", high: 1240 },
    ]);
    const text = await saved(file, [
      ["One", "周三上午茶"],
      ["Two", "周三上午茶"],
    ]);
    expect(under(text, HEAD)).toEqual([
      expect.stringContaining("Word may cut their last letters: 17.6 mm along a row 19.8 mm high; [height 22 mm] before"),
    ]);
  });
});

describe("level words in a row of an exact height", () => {
  const level = (job: string): Row => ({ label: "One", upright: false, job, high: 500 });

  it("are named by a hair where a line that breaks a letter sooner makes one more than the row holds", async () => {
    const file = await opened([level("water")]);
    const text = await saved(file, [["water", TIGHT]]);
    expect(under(text, HEAD)).toEqual([
      `- body.md line ${lineOf(file, TIGHT)}: cell 2 fits by a hair, and Word may cut its last line: 2 lines, 23 pt, in a row exactly 25 pt high, and a line that breaks a letter sooner makes one more; [height at least 8.8 mm] before the row's first | lets it grow, or write fewer words.`,
    ]);
  });

  it("are not named where their last line has room for a letter, or their row grows", async () => {
    const file = await opened([level("water"), { ...level("feed"), grows: true }]);
    const text = await saved(file, [
      ["water", LOOSE],
      ["feed", TIGHT],
    ]);
    expect(text).not.toContain("by a hair");
  });
});
