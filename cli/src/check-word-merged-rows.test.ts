// ao check on a row of a Word table that stands under another merged cell since the row in which its own began went.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Row = readonly [season: string, merge: "restart" | "continue" | null, what: string];
const ROWS: readonly Row[] = [["Autumn", "restart", "Picking"], ["", "continue", "Baskets"], ["Winter", "restart", "Pruning"], ["", "continue", "Stakes"], ["Spring", null, "Nets"]];

const cell = (words: string, merge: Row[1]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${merge === null ? "" : merge === "restart" ? '<w:vMerge w:val="restart"/>' : "<w:vMerge/>"}</w:tcPr>${para(words)}</w:tc>`;
const table = (rows: readonly Row[]): string =>
  wordFile(
    "Orchard.docx",
    `${para("What is done when")}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map(([season, merge, what]) => `<w:tr>${cell(season, merge)}${cell(what, null)}</w:tr>`).join("")}</w:tbl>${para("The parish helps with the nets.")}`,
  );
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("merged cell"));
}
const MEND = `Let that row's cell begin the merged cell (<w:vMerge w:val="restart"/>), and write "Winter" in it.`;

it("names the row, the words it stands under and those it stood under", async () => {
  expect(await said(table(ROWS.toSpliced(2, 1)), table(ROWS))).toEqual([
    `- the text: the row "Stakes" of a table stands under "Autumn" now, and stood under "Winter": the merged cell began in a row that is gone, and what was left of it goes on with the cell above. ${MEND}`,
  ]);
});

it("names one that has no merged cell above it any more", async () => {
  expect(await said(table(ROWS.toSpliced(0, 3)), table(ROWS))).toEqual([
    `- the text: the row "Stakes" of a table stands beside an empty cell, where "Winter" stood: the merged cell began in a row that is gone, and what was left of it goes on with the cell above. ${MEND}`,
  ]);
});

it("says nothing where another row went, or the merged cell begins in the next row", async () => {
  expect(await said(table(ROWS.toSpliced(3, 1)), table(ROWS))).toEqual([]);
  expect(await said(table(ROWS.toSpliced(2, 2, ["Winter", "restart", "Stakes"])), table(ROWS))).toEqual([]);
  expect(await said(table(ROWS), table(ROWS))).toEqual([]);
  // The hour stands, and another club has it and the next one now.
  const hours = (club: Row, ...rest: readonly Row[]): string => table([["Autumn", null, "Six"], club, ...rest, ["Spring", null, "Ten"]]);
  expect(await said(hours(["Chess", "restart", "Seven"], ["", "continue", "Eight"], ["", "continue", "Nine"]), hours(["", null, "Seven"], ["Watch", "restart", "Eight"], ["", "continue", "Nine"]))).toEqual([]);
});
