// ao check on a Word file with a table whose columns are set wrong: a word its column breaks, a table that runs off the
// page or out of its column, each by its first row's words with widths that mend it, and a new one with no lines among
// tables that have them; and nothing where the words fit, Word sets the widths itself, or the old file's table was as
// it is.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { editMain, wordFile, withStyles } from "./testing/word.ts";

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

it("names no place that a program fills in", async () => {
  const template = (widths: readonly number[]): string => {
    const at = hives(widths);
    editMain(at, (xml) => xml.replace("September", "{d.hive.september}"));
    return at;
  };
  expect(await findings(template([200, 200, 45]), template([150, 150, 150]))).toEqual([]);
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

it("names a table whose cells ask for more than its columns and run off the page, where Word goes by the cells", async () => {
  const said = `${TABLE}: its cells ask for 600 pt side by side, its columns (w:gridCol) for 450 pt. Word goes by the cells, so it runs off the page there, and LibreOffice by the columns, which shows it whole. Set the cells' widths (w:tcW) to those of the columns, 150, 160, 140 pt.`;
  /** With no width of its own, as python-docx writes it. */
  const open = (layout: string): string => {
    const file = hives([200, 250, 150], layout, [150, 160, 140]);
    editMain(file, (xml) => xml.replace(/<w:tblW [^>]*\/>/u, '<w:tblW w:w="0" w:type="auto"/>'));
    return file;
  };
  const now = open(FIXED);
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, hives([150, 150, 150]))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
  // Word sizes the columns of a table that is not fixed itself.
  expect(await findings(open(""))).toEqual([]);
});

it("names a table whose columns are all as wide as one another while its cells ask for other widths", async () => {
  const said = `${TABLE}: its columns are all as wide as one another, as LibreOffice shows them, but the cells ask for other widths, as Word shows them. Set the columns (w:gridCol) to the cells' widths too, 200, 160, 90 pt.`;
  const now = hives([200, 160, 90], "", [150, 150, 150]);
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, hives([200, 160, 90]))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
  // The same table before its first row was filled in.
  const blank = copied(now, "was.docx");
  editMain(blank, (xml) => xml.replace("September", ""));
  expect(await findings(now, blank)).toEqual([]);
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

it("names a new table with no lines where the file's all have them, and no block to sign", async () => {
  const lines = `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("")}</w:tblBorders>`;
  const [plain, none] = ['<w:tblStyle w:val="Plain"/>', lines.replaceAll("single", "none")];
  const table = (rows: readonly (readonly string[])[], look = plain): string =>
    `<w:tbl><w:tblPr>${look === plain ? plain : ""}<w:tblW w:w="0" w:type="auto"/>${look === plain ? "" : look}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>${para("As counted by the lane.")}`;
  const had = table([["Hive", "Honey"], ["Upper", "12"], ["Lower", "9"]], lines) + table([["Tool", "Kept in"], ["Smoker", "the shed"], ["Veil", "the porch"]], lines);
  const [swarms, sign] = [[["Month", "Swarms"], ["May", "3"], ["June", "1"]], [["For the keeper", "For the farm"], ["Signed ______", "Signed ______"], ["Date:", "Date:"]]];
  const said = (more: string): Promise<string[]> => {
    const [now, was] = [wordFile("Hives.docx", had + more), wordFile("Hives, as it was.docx", had)];
    for (const f of [now, was]) withStyles(f, '<w:style w:type="table" w:styleId="Plain"><w:name w:val="Plain"/></w:style>');
    return findings(now, was);
  };
  expect(await said(table(swarms))).toEqual(['- the table "Month | Swarms": it has no lines, where the file\'s 2 other tables have them. Give it the lines that they have.']);
  for (const look of [lines, none]) expect(await said(table(swarms, look))).toEqual([]);
  expect(await said(table(sign))).toEqual([]);
});
