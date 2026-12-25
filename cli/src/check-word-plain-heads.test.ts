// ao check on a Word file with a table whose heading row was bold and is plain now, its words as they were.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const bold = (text: string): string => `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (runs: string, props = ""): string => `<w:tc>${props === "" ? "" : `<w:tcPr>${props}</w:tcPr>`}<w:p>${runs}</w:p></w:tc>`;
const row = (cells: readonly string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const BORDERS = `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("")}</w:tblBorders>`;
const HEADS = ["Season", "Nets let", "Racks free"];
const ROWS = [["Spring", "14", "6"], ["Summer", "19", "1"]];

const table = (heads: readonly string[], rows: readonly string[], style = ""): string =>
  `<w:tbl><w:tblPr>${style}<w:tblW w:w="0" w:type="auto"/>${BORDERS}<w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row(heads)}${rows.join("")}</w:tbl>`;
const plain = (of: readonly string[]): string[] => of.map((t) => cell(run(t)));
const strong = (of: readonly string[]): string[] => of.map((t) => cell(bold(t)));
const BODY = ROWS.map((r) => row(plain(r)));
const file = (t: string): string => wordFile("Letting of the racks.docx", para("The racks were let in both seasons.") + t + para("The next letting is in May."));

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a table's heading row that was bold and is plain now", async () => {
  expect(await findings(file(table(plain(HEADS), BODY)), file(table(strong(HEADS), BODY)))).toEqual([
    '- the text: the heading row of a table was bold and is plain now, its words as they were: "Season | Nets let | Racks free". Set it bold again.',
  ]);
});

it("says nothing where a style sets the row bold, where it has a ground, or where the heading was reworded", async () => {
  const STYLE = '<w:style w:type="table" w:styleId="Racks"><w:name w:val="Racks"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>';
  const byStyle = file(table(plain(HEADS), BODY, '<w:tblStyle w:val="Racks"/>'));
  withStyles(byStyle, STYLE);
  expect(await findings(byStyle, file(table(strong(HEADS), BODY)))).toEqual([]);
  const ground = HEADS.map((t) => cell(run(t), '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>'));
  expect(await findings(file(table(ground, BODY)), file(table(strong(HEADS), BODY)))).toEqual([]);
  expect(await findings(file(table(plain(["Season", "Nets hired out", "Racks free"]), BODY)), file(table(strong(HEADS), BODY)))).toEqual([]);
});

it("says nothing where the rows below were bold too, as in a table that is no list under a heading", async () => {
  const all = ROWS.map((r) => row(strong(r)));
  expect(await findings(file(table(plain(HEADS), all)), file(table(strong(HEADS), all)))).toEqual([]);
});
