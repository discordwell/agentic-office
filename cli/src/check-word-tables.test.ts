// ao check on a Word file with a table whose columns are set wrong: a word its column breaks, a table that runs off the
// page or out of its column, each by its first row's words with widths that mend it, and nothing where the words fit, Word sets the widths
// itself, or the old file's table was as it is.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { editMain, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HIVES = [["Hive", "Honey taken in kg", "September"], ["By the lane", "12", "4"]];
const para = (t: string): string =>
  `<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const FIXED = '<w:tblLayout w:type="fixed"/>';
/** A file whose table of hives has columns this wide, in points; `grid`: as the table gives them, where its cells ask for others. */
const hives = (widths: readonly number[], layout = FIXED, grid = widths): string =>
  wordFile(
    "Hives.docx",
    `${para("Hives by the lane.")}<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0) * 20}" w:type="dxa"/>${layout}</w:tblPr>` +
      `<w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w * 20}"/>`).join("")}</w:tblGrid>${HIVES.map((r) => `<w:tr>${r.map((c, k) => `<w:tc><w:tcPr><w:tcW w:w="${(widths[k] ?? 0) * 20}" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`,
  );
const TABLE = '- the table "Hive | Honey taken in kg | September"';

it("names a word its column breaks, with widths that keep every word whole", async () => {
  const now = hives([200, 200, 45]);
  const said = `${TABLE}: its column 3, 45 pt wide, is narrower than "September", which Word breaks into "Septe" and "mber". Set its columns to 192, 192, 61 pt, which keeps every word whole.`;
  expect(await findings(now, hives([150, 150, 150]))).toEqual([said]);
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
  const other = copied(now, "was.docx");
  editMain(other, (xml) => xml.replace("September", "Midsummer"));
  expect(await findings(now, other)).toEqual([]);
});

it("names a table that runs off its page, with widths that fit it", async () => {
  expect(await findings(hives([250, 250, 250]), hives([150, 150, 150]))).toEqual([
    `${TABLE}: it is 750 pt wide where the page's text is 451 pt, so its last column runs off the page. Set its columns to 150, 150, 150 pt, which fits the page.`,
  ]);
});

it("says nothing where the words fit or Word sets the widths by them", async () => {
  expect(await findings(hives([150, 150, 150]))).toEqual([]);
  expect(await findings(hives([200, 200, 45], ""))).toEqual([]);
});

it("names a table whose columns are all as wide as one another while its cells ask for other widths", async () => {
  const said = `${TABLE}: its columns are all as wide as one another, as LibreOffice shows them, but the cells ask for other widths, as Word shows them. Set the columns (w:gridCol) to the cells' widths too, 200, 160, 90 pt.`;
  const now = hives([200, 160, 90], "", [150, 150, 150]);
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, hives([200, 160, 90]))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
  expect(await findings(hives([155, 150, 145], "", [150, 150, 150]))).toEqual([]);
  // A grid that is not even may be what Word worked out for these cells.
  expect(await findings(hives([200, 160, 90], "", [180, 150, 120]))).toEqual([]);
});

/** `file` with its text in two columns. */
function inColumns(file: string): string {
  editMain(file, (xml) => xml.replace(/<w:cols [^>]*\/>/u, "").replace("</w:sectPr>", '<w:cols w:num="2" w:space="720"/></w:sectPr>'));
  return file;
}

it("names a table wider than its column once the text round it runs in two", async () => {
  const now = inColumns(hives([150, 150, 150]));
  expect(await findings(now, hives([150, 150, 150]))).toEqual([
    `${TABLE}: it is 450 pt wide where the text's columns are 208 pt, so it runs 242 pt past the one it stands in. Set its columns to 69, 69, 69 pt, which fits the column, or give it a section of its own in one column.`,
  ]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
  expect(await findings(inColumns(hives([55, 90, 60])), hives([55, 90, 60]))).toEqual([]);
});
