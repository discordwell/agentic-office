// ao check on how a workbook's new sheets print, and those a change made print otherwise: columns and headings lost to
// further pages in one line a workbook with the page set-up in Excel's words and openpyxl's, and a long text that alone
// makes a sheet wide; and nothing once that is set, of a sheet that printed so before, of a store of rows, or of a
// workbook someone saved, where no old file is known.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart, withPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

function edited(file: string, part: string, from: string, to: string): string {
  writeFileSync(file, withPart(new Uint8Array(readFileSync(file)), part, from, to));
  return file;
}
/** The workbook as a script writes it from nothing, with nobody named as the one who saved it. */
const byScript = (...sheets: readonly XSheet[]): string =>
  edited(bookFile("Punts.xlsx", sheets), "docProps/core.xml", "<cp:lastModifiedBy>ao workbook generator</cp:lastModifiedBy>", "");
/** Sheet `name`: a list of `rows` punts in columns of these widths. */
function punts(name: string, rows: number, widths: readonly number[]): XSheet {
  const s = new XSheet(name);
  widths.forEach((width, k) => s.cols.push({ min: k + 1, max: k + 1, width }));
  s.line(1, 1, widths.map((_, k) => ({ v: ["Punt", "Rowlocks", "Towline", "Poles", "Thwarts", "Fee", "Fee so far"][k] ?? `Year ${k}`, s: { font: { bold: true } } })));
  for (let r = 2; r <= rows + 1; r++) s.line(r, 1, widths.map((_, k) => ({ v: k === 0 ? `Punt ${r - 1}` : r * 3 + k })));
  return s;
}
/** Six columns that every program fits on a page, and a seventh that none does. */
const SEVEN = [16, 12, 12, 12, 12, 12, 24];
const FOUR = [16, 14, 14, 14];

it("names the new sheets whose columns or heading further pages lose, in one line with the set-up that mends them", async () => {
  expect(await findings(byScript(punts("Outings", 12, SEVEN), punts("Towpath", 200, FOUR)))).toEqual([
    '- sheets "Outings" and "Towpath": "Outings" prints several pages across, with columns on pages of their own; only the first page down of "Towpath" shows its heading. Set "Outings" to one page; "Towpath" to repeat row 1 on each page (openpyxl: sheet_properties.pageSetUpPr.fitToPage = True, print_title_rows = "1:1").',
  ]);
});

it("names columns that wider ones before them push off the first page, where the sheet printed on as many pages across before", async () => {
  const old = (): string => byScript(punts("Outings", 12, SEVEN));
  expect(await findings(byScript(punts("Outings", 12, [30, 24, 12, 12, 12, 12, 24])), old())).toEqual([
    '- sheet "Outings": it prints 2 pages across, with its last columns on a page of their own, where column G alone was. Set it to one page, landscape (openpyxl: sheet_properties.pageSetUpPr.fitToPage = True, page_setup.orientation = "landscape").',
  ]);
  // Wider ones past the first page, or a little wider before them, push none.
  expect(await findings(byScript(punts("Outings", 12, [16, 12, 12, 12, 12, 12, 30])), old())).toEqual([]);
  expect(await findings(byScript(punts("Outings", 12, [17, 12, 12, 12, 12, 12, 24])), old())).toEqual([]);
});

it("says of a new sheet that its last column at least stands on a page of its own where one program has no more there", async () => {
  expect(await findings(byScript(punts("Outings", 12, [28, 12, 12, 12, 12, 12, 12])))).toEqual([
    expect.stringMatching(/^- sheet "Outings": it prints 2 pages across, with at least its last column on a page of its own\. /u),
  ]);
});

const FIT = ["<dimension", '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension'] as const;
const FOOT = 'footer="0.3"/>';
const SHEET = "xl/worksheets/sheet1.xml";

it("says a sheet too wide for that in landscape, and nothing once it is set so", async () => {
  const wide = (): string => byScript(punts("Outings", 60, [...SEVEN, 14, 14]));
  expect(await findings(wide())).toEqual([
    expect.stringContaining('Set it to one page wide, landscape, row 1 repeated on each page (openpyxl: sheet_properties.pageSetUpPr.fitToPage = True, page_setup.fitToHeight = 0, page_setup.orientation = "landscape", print_title_rows = "1:1")'),
  ]);
  const set = edited(edited(wide(), SHEET, ...FIT), SHEET, FOOT, `${FOOT}<pageSetup orientation="landscape" fitToHeight="0"/>`);
  const said = await findings(set);
  expect(said).toEqual([expect.stringMatching(/only the first of its pages down shows its heading, row 1\. Set it to repeat row 1 on each page \(openpyxl: print_title_rows = "1:1"\)\.$/u)]);
});

/** Sheet "Outings" with a chart from A20 on, or from another cell, over the cells `to`; its frame held by that corner and a size where one is given, in EMU. */
function charted(to: readonly [number, number], size?: string, from: readonly [number, number] = [0, 19], note = ""): string {
  const s = punts("Outings", 12, FOUR);
  if (note !== "") s.put(15, 1, { v: note });
  s.chart = { title: "Rowlocks", from, to, series: [{ name: "Outings!$B$1", cat: "Outings!$A$2:$A$13", val: "Outings!$B$2:$B$13" }], cache: [{ cat: ["Punt 1"], val: [7] }] };
  const file = byScript(s);
  const byCorner = (xml: string): string => xml.replaceAll("xdr:twoCellAnchor", "xdr:oneCellAnchor").replace(/<xdr:to>.*?<\/xdr:to>/u, size ?? "");
  if (size !== undefined) writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/drawings/drawing1.xml", byCorner));
  return file;
}

it("names a chart that a page's end cuts, held by its corners or by one and a size, and none that a page holds", async () => {
  const cut = '- sheet "Outings": it prints 2 pages across, with its chart cut by a page\'s end. Set it to one page (openpyxl: sheet_properties.pageSetUpPr.fitToPage = True).';
  expect(await findings(charted([9, 35]))).toEqual([cut]);
  expect(await findings(charted([9, 35], '<xdr:ext cx="6900000" cy="2880000"/>'))).toEqual([cut]);
  expect(await findings(charted([4, 35]))).toEqual([]);
  expect(await findings(charted([9, 35], '<xdr:ext cx="3600000" cy="2880000"/>'))).toEqual([]);
  const long = edited(edited(charted([4, 60]), SHEET, ...FIT), SHEET, FOOT, `${FOOT}<pageSetup fitToHeight="0"/>`);
  expect(await findings(long)).toEqual([expect.stringMatching(/its chart cut by a page's end\. Set it to one page \(openpyxl: sheet_properties\.pageSetUpPr\.fitToPage = True, page_setup\.fitToHeight = 1\)\.$/u)]);
});

/** The workbook with its sheet fitted to one page wide where `isFitted`, and a page break of its own after row `after`. */
function broken(file: string, isFitted: boolean, after: number | null): string {
  const breaks = after === null ? "" : `<rowBreaks count="1" manualBreakCount="1"><brk id="${after}" max="16383" man="1"/></rowBreaks>`;
  if (isFitted) edited(file, SHEET, ...FIT);
  return edited(file, SHEET, FOOT, `${FOOT}${isFitted ? '<pageSetup fitToHeight="0"/>' : ""}${breaks}`);
}

it("says nothing of a list or a chart that stands whole on the page which the sheet's own page break starts", async () => {
  const list = (): string => {
    const s = new XSheet("Outings");
    FOUR.forEach((width, k) => s.cols.push({ min: k + 1, max: k + 1, width }));
    for (let r = 1; r <= 30; r++) s.put(r, 1, { v: `Bend ${r}` });
    s.line(35, 1, ["Punt", "Rowlocks", "Towline", "Poles"].map((v) => ({ v, s: { font: { bold: true } } })));
    for (let r = 36; r <= 65; r++) s.line(r, 1, [{ v: `Punt ${r}` }, { v: r * 3 }, { v: r * 3 + 1 }, { v: r * 3 + 2 }]);
    return byScript(s);
  };
  for (const isFitted of [true, false]) {
    expect(await findings(broken(list(), isFitted, null))).toEqual([expect.stringMatching(/only the first of its pages down shows its heading, row 35/u)]);
    expect(await findings(broken(list(), isFitted, 33))).toEqual([]);
    expect(await findings(broken(list(), isFitted, 50))).toEqual([expect.stringMatching(/only the first of its pages down shows its heading, row 35/u)]);
    expect(await findings(broken(charted([4, 60]), isFitted, 18))).toEqual([]);
  }
});

it("names the text that makes a sheet print more pages across where its columns pass the page's end in one program alone, and no column on a page of its own", async () => {
  const log = (last: string): string => {
    const s = new XSheet("Changes");
    [9, 14, 6, 60].forEach((width, k) => s.cols.push({ min: k + 1, max: k + 1, width }));
    const rows = [["Version", "Day", "By", "What"], ["v1", "3 May 2031", "AL", "First list of the punts"], ["v2", "9 June 2031", "TM", last]];
    rows.forEach((r, k) => s.line(k + 1, 1, r.map((v) => ({ v }))));
    return bookFile("Punts.xlsx", [s]);
  };
  const said = expect.stringMatching(/^- sheet "Changes", D3: the text runs on over the empty cells to about column [A-Z]+, so the sheet prints several pages across, more than its columns take\. Wrap D3 in its column\.$/u);
  // One page more in each program: from 2 to 3 in Excel for Mac, from 1 to 2 in LibreOffice.
  expect(await findings(log("Punts are let from the first of May until the leaves are down, and the two rafts with the ferry beside them"), log("Prices for the year"))).toEqual([said]);
  const long = "The punts are let from the first of May until the leaves are down, ".repeat(4);
  expect(await findings(log(long), log("Prices for the year"))).toEqual([said]);
  expect(await findings(edited(log(long), SHEET, '<row r="3"', '<row r="3" ht="15" customHeight="1"'), log("Prices for the year"))).toEqual([
    expect.stringMatching(/more than its columns take\. Wrap D3 in its column, and take the height off row 3\.$/u),
  ]);
});

it("asks to wrap each of the texts that run on, past three too", async () => {
  const read = (notes: readonly string[]): string => {
    const s = new XSheet("Read me");
    s.cols.push({ min: 1, max: 1, width: 70 });
    notes.forEach((v, k) => s.line(k + 1, 1, [{ v }]));
    return bookFile("Punts.xlsx", [s]);
  };
  const [short, long] = ["How the punts are let", "The punts are let from the first of May until the leaves are down, ".repeat(3)];
  expect(await findings(read([short, long, short, long, short, long, long, long]), read([short]))).toEqual([
    expect.stringMatching(/^- sheet "Read me", A2, A4 and A6 to A8: the texts run on over the empty cells.* Wrap A2, A4 and A6 to A8 in their column\.$/u),
  ]);
});

it("asks to wrap the shorter texts of a column that run over it with the long ones, and not its heading or one that fits", async () => {
  const log = (notes: readonly string[]): string => {
    const s = new XSheet("Changes");
    [9, 60].forEach((width, k) => s.cols.push({ min: k + 1, max: k + 1, width }));
    s.line(1, 1, [{ v: "Version" }, { v: "What the club changed in the rules since the first of May, in the order of the days" }]);
    notes.forEach((v, k) => s.line(k + 2, 1, [{ v: `v${k + 1}` }, { v }]));
    return bookFile("Punts.xlsx", [s]);
  };
  const [fits, over, long] = ["First list of the punts", "The two rafts with the ferry beside them are let by the hour from now on", "The punts are let from the first of May until the leaves are down, ".repeat(3)];
  expect(await findings(log([over, fits, long, over, long]), log([fits]))).toEqual([
    expect.stringMatching(/^- sheet "Changes", B4 and B6: the texts run on over the empty cells.* Wrap B2 and B4 to B6 in their column: the shorter ones run over it too\.$/u),
  ]);
});

it("says columns or the ends of texts where one program has the columns on the first page and texts past it", async () => {
  // 90 characters: past the page in Excel for Mac, and on it in LibreOffice, where the note's end alone goes over.
  const fees = (name: string, note: string): XSheet => {
    const s = punts(name, 12, [18, 16, 14, 12, 18, 12]);
    s.put(16, 1, { v: note });
    return s;
  };
  const long = "The punts are let from the first of May until the leaves are down, ".repeat(2);
  expect(await findings(byScript(fees("Fees", long)))).toEqual([
    expect.stringMatching(/^- sheet "Fees": it prints 2 pages across, with its last columns or the ends of its texts on a page of their own/u),
  ]);
  expect(await findings(byScript(fees("Fees", long), punts("Outings", 12, SEVEN)))).toEqual([
    expect.stringMatching(/^- sheets "Fees" and "Outings": each prints several pages across, with columns or the ends of texts on pages of their own/u),
  ]);
  expect(await findings(byScript(fees("Fees", "As last year")))).toEqual([]);
});

it("names the text that makes a sheet print small where it is set to one page across, and no text that a sheet of such a size had before", async () => {
  const fees = (last: string): string => {
    const s = punts("Fees", 4, [12, 40]);
    s.put(6, 2, { v: last });
    return edited(edited(bookFile("Punts.xlsx", [s]), SHEET, ...FIT), SHEET, FOOT, `${FOOT}<pageSetup fitToHeight="0"/>`);
  };
  const long = "The punts are let from the first of May until the leaves are down, ".repeat(4);
  expect(await findings(fees(long), fees("As last year"))).toEqual([
    expect.stringMatching(/^- sheet "Fees", B6: the text runs on over the empty cells to about column [A-Z]+, so the sheet, set to one page across, prints at about [2-6]\d% and not 100%\. Wrap B6 in its column/u),
  ]);
  expect(await findings(fees(`${long}as always`), fees(long))).toEqual([]);
});

it("names a long text that alone makes a sheet print more pages across, with the text wrapped over the table", async () => {
  const notes = (s: XSheet): XSheet => {
    s.put(16, 1, { v: `${"The punts are let from the first of May until the leaves are down, ".repeat(4)}and no longer.` });
    return s;
  };
  expect(await findings(bookFile("Punts.xlsx", [notes(punts("Towpath", 13, FOUR))]), bookFile("Punts.xlsx", [punts("Towpath", 13, FOUR)]))).toEqual([
    expect.stringMatching(/^- sheet "Towpath", A16: the text runs on over the empty cells to about column [A-Z]+, so the sheet prints 3 pages across and not 1\. Merge A16 to D16, wrap the text there and make row 16 \d+ points high, or set the print area to A1:D14, which leaves it off the paper\.$/u),
  ]);
});

it("tells the long texts of a list to be wrapped in their column, and not merged with the cells beside them", async () => {
  const loft = (note: string): string => {
    const s = punts("Towpath", 13, FOUR);
    for (let row = 1; row <= 8; row++) s.put(row, 6, { v: row === 1 ? "Kept in" : `${note} ${row}` });
    s.put(9, 8, { v: "Seen" });
    return bookFile("Punts.xlsx", [s]);
  };
  expect(await findings(loft("The loft over the slip, on the long rack behind the sails and the spare oars, ".repeat(3)), loft("The loft"))).toEqual([
    expect.stringMatching(/^- sheet "Towpath", F2 to F8: the texts run on over the empty cells, .*\. Set column F to width 60 and wrap its texts there\.$/u),
  ]);
});

it("says nothing of a text that runs on over the empty columns of the last page, where one program holds them on it", async () => {
  const widths = [20, 15, 12, 18, 12, 12, 12, 13, 14, 12, 14];
  const said = async (note: string): Promise<string[]> => {
    const table = punts("Towpath", 13, widths);
    const before = bookFile("Punts.xlsx", [table]);
    table.put(16, 1, { v: note });
    return findings(bookFile("Punts.xlsx", [table]), before);
  };
  // To column L: past the end of page 2 in Excel for Mac, and on it in LibreOffice, whose columns are narrower.
  expect(await said("The punts are let from May until the leaves are down, ".repeat(4))).toEqual([]);
  expect(await said("The punts are let from May until the leaves are down, ".repeat(6))).toEqual([expect.stringMatching(/A16: the text runs on over the empty cells to about column [A-Z]+, so the sheet prints several pages across and not 2\./u)]);
});

it("names each text that runs past the paper in either program, where one program parts the columns themselves", async () => {
  // Its columns fill the paper's width in LibreOffice, and take two pages in Excel for Mac, on whose second one the shorter text ends.
  const table = punts("Towpath", 13, [18, 16, 14, 12, 18, 12]);
  const before = bookFile("Punts.xlsx", [table]);
  table.put(16, 1, { v: "The punts are let from May until the leaves are down, ".repeat(5) });
  table.put(17, 1, { v: "The punts are let from May until the leaves are down, ".repeat(3) });
  expect(await findings(bookFile("Punts.xlsx", [table]), before)).toEqual([
    expect.stringMatching(/^- sheet "Towpath", A16 to A17: the texts run on over the empty cells, the longest to about column [A-Z]+, so the sheet prints .* Merge A16 to F16 and A17 to F17, wrap the text there/u),
  ]);
});

it("offers no print area that leaves out rows under the table beside the long text", async () => {
  const long = { v: `${"The punts are let from the first of May until the leaves are down, ".repeat(4)}and no longer.` };
  const filled = (s: XSheet, note: number, ...sums: readonly number[]): XSheet => {
    sums.forEach((r, k) => s.line(r, 1, [{ v: `Punts let in week ${k + 1}` }, { v: 40 + k }]));
    s.put(note, 1, long);
    return s;
  };
  const said = async (note: number, ...sums: readonly number[]): Promise<string> =>
    (await findings(bookFile("Punts.xlsx", [filled(punts("Towpath", 13, FOUR), note, ...sums)]), bookFile("Punts.xlsx", [punts("Towpath", 13, FOUR)]))).join("\n");
  expect(await said(24, 18, 20, 21)).toContain("or set the print area to A1:D21, which leaves it off the paper");
  const between = await said(17, 20, 22);
  expect(between).toContain("Merge A17 to D17");
  expect(between).not.toContain("print area");
});

it("leaves alone a sheet that printed so before, a store of rows, and a workbook someone saved", async () => {
  const old = bookFile("Punts.xlsx", [punts("Outings", 12, SEVEN)]);
  expect(await findings(bookFile("Punts.xlsx", [punts("Outings", 13, SEVEN)]), old)).toEqual([]);
  expect(await findings(byScript(punts("Outings", 1100, SEVEN)))).toEqual([]);
  expect(await findings(old)).toEqual([]);
});

it("leaves alone a new sheet that prints as an old one with the same headings does, and names one that prints wider", async () => {
  const old = (widths = SEVEN): string => bookFile("Punts.xlsx", [punts("May", 12, widths)]);
  expect(await findings(bookFile("Punts.xlsx", [punts("May", 12, SEVEN), punts("June", 14, SEVEN)]), old())).toEqual([]);
  const narrow = SEVEN.map(() => 11);
  expect(await findings(bookFile("Punts.xlsx", [punts("May", 12, narrow), punts("June", 14, SEVEN)]), old(narrow))).toEqual([expect.stringMatching(/^- sheet "June": it prints 2 pages across, with /u)]);
  const other = punts("June", 14, SEVEN);
  other.line(1, 1, ["Landing", "Moorings", "Rent", "Paid", "Owing", "Since", "Until"].map((v) => ({ v })));
  expect(await findings(bookFile("Punts.xlsx", [punts("May", 12, SEVEN), other]), old())).toEqual([expect.stringMatching(/^- sheet "June": it prints 2 pages across, with /u)]);
});

it("takes a new sheet with one more heading than an old one for the next of its kind, and says nothing of what neither shows on its later pages", async () => {
  const WIDE = [24, ...Array.from({ length: 24 }, () => 14)];
  const month = (name: string, rows: number, more: boolean): XSheet => punts(name, rows, more ? [...WIDE, 30] : WIDE);
  const old = bookFile("Punts.xlsx", [month("May", 12, false)]);
  expect(await findings(bookFile("Punts.xlsx", [month("May", 12, false), month("June", 14, true)]), old)).toEqual([]);
  const other = month("June", 14, false);
  other.line(1, 1, [{ v: "Landing" }]);
  expect(await findings(bookFile("Punts.xlsx", [month("May", 12, false), other]), old)).toEqual([expect.stringContaining("and only the first shows what its rows are, column A.")]);
});

it("turns no sheet for its names where that takes more paper", async () => {
  const lines = await findings(byScript(punts("Outings", 80, [24, ...Array.from({ length: 20 }, () => 14)])));
  expect(lines).toContainEqual(expect.stringContaining('Repeat that column at the left of each page (openpyxl: print_title_cols = "A:A").'));
});

it("names a sheet that the change made print on two pages across, whoever saved it", async () => {
  const [line] = await findings(bookFile("Punts.xlsx", [punts("Outings", 12, SEVEN)]), bookFile("Punts.xlsx", [punts("Outings", 12, SEVEN.slice(0, 6))]));
  expect(line).toContain('sheet "Outings": it prints 2 pages across, with column G on a page of its own.');
});

it("leaves alone a sheet that LibreOffice and Excel for Windows fit on a page, whose columns past the first have no width of their own", async () => {
  const s = punts("Outings", 12, [22, ...Array.from({ length: 8 }, () => 0)]);
  s.cols.splice(1);
  expect(await findings(byScript(s))).toEqual([]);
});

it("says to move a chart under a table it stands beside, or to narrow the widest columns, where one page wide alone prints too small to read", async () => {
  const s = punts("Outings", 12, [32, 17, 17, 14, 12, 22]);
  s.chart = { title: "Rowlocks", from: [7, 1], to: [15, 14], series: [{ name: "Outings!$B$1", cat: "Outings!$A$2:$A$13", val: "Outings!$B$2:$B$13" }], cache: [{ cat: ["Punt 1"], val: [7] }] };
  expect(await findings(byScript(s, punts("Towpath", 12, [12, 48, 26, 22, 16, 70])))).toEqual([
    expect.stringMatching(
      /^- sheets "Outings" and "Towpath": each prints several pages across, with columns on pages of their own; a page's end cuts the chart of "Outings"\. First move the chart of "Outings" under the cells, to A15; make columns B and F \d+ wide in "Towpath" with the text wrapped and no height set on its rows, or the print gets too small to read\. Then set "Outings" to one page; "Towpath" to one page wide, landscape \(openpyxl: sheet_properties\.pageSetUpPr\.fitToPage = True, for one page wide page_setup\.fitToHeight = 0, for landscape page_setup\.orientation = "landscape"\)\.$/u,
    ),
  ]);
});

it("says to narrow a column of notes beside a dozen others, at a somewhat smaller print", async () => {
  const dozen = Array.from({ length: 12 }, () => 12);
  expect(await findings(byScript(punts("Outings", 12, [...dozen, 80])))).toEqual([
    expect.stringMatching(/^- sheet "Outings": it prints 3 pages across, with .*\. First make column M [34]\d wide with the text wrapped and no height set on its rows, or the print gets too small to read\. Then set it to one page(?: wide)?, landscape \(openpyxl: /u),
  ]);
});

it("names a chart that shrinks a sheet set to one page across to less than half its size, and none that a page holds at a size that reads", async () => {
  const fitted = (file: string): string => edited(edited(file, SHEET, ...FIT), SHEET, FOOT, `${FOOT}<pageSetup fitToHeight="0"/>`);
  const beside = (columns: number): string => fitted(charted([5 + columns, 20], undefined, [5, 1]));
  const said = [expect.stringMatching(/^- sheet "Outings": set to one page across, it prints at about \d\d% of its size, as its chart stands beside its cells\. Move its chart under the cells, to A\d+\.$/u)];
  expect(await findings(beside(16))).toEqual(said);
  expect(await findings(beside(4))).toEqual([]);
  expect(await findings(fitted(charted([4, 35])))).toEqual([]);
  // The person's own sheet, which printed so before; and one that the change made so.
  expect(await findings(beside(16), beside(16))).toEqual([]);
  expect(await findings(beside(16), fitted(charted([4, 35])))).toEqual(said);
  // A note that runs on past the table shrinks the sheet as well, though less than the chart.
  const note = "Each punt goes out twice a day at most, and never without two poles, a paddle and somebody aboard who can swim, so that a day has fewer outings than hours, as the board by the slip says in larger letters.";
  expect(await findings(fitted(charted([21, 13], undefined, [5, 1], note)))).toEqual([expect.stringMatching(/^- sheet "Outings": set to one page across, it prints at about \d\d% of its size, as its chart stands beside its cells\. First move its chart under the cells, to A17, or the print gets too small to read\. Then set it to one page, landscape /u)]);
});

it("gives a text cut off in a column that is to be narrower for the print no other width", async () => {
  const s = punts("Towpath", 12, [12, 48, 26, 22, 16, 70]);
  s.put(5, 2, { v: "Let by the day or by the week, to members of the club and to nobody else" });
  const said = await findings(byScript(s));
  const width = /First make columns B and F (\d+) wide with the text wrapped/u.exec(said.join("\n"))?.[1];
  expect(width).toBeDefined();
  expect(said).toContain(`- sheet "Towpath", B5: shows its text cut off by the next cell. Wrap it, with column B ${width ?? ""} wide, as the line on how the sheet prints asks.`);
});

it("leaves a text on its line that runs on over empty cells in a column that is to be narrower", async () => {
  const s = punts("Towpath", 12, [12, 48, 26, 22, 16, 70]);
  s.put(15, 2, { v: "Let by the day or by the week, to members of the club and their guests" });
  s.line(16, 2, [{ v: "Let by the day or by the week, to members of the club and their guests" }, { v: 14 }]);
  const line = (await findings(byScript(s))).find((l) => l.includes("pages across"));
  expect(line).toMatch(/First make columns B and F \d+ wide with the text wrapped, but for B15, which runs on over empty cells, and with no height set on its rows, or the print gets too small to read\. Then set it to /u);
});

it("names a sheet that printed on two pages across and now takes three, and not the heading that its later pages did not show before either", async () => {
  const old = [16, 14, 40, 16, 12, 10];
  const [line, ...more] = await findings(bookFile("Punts.xlsx", [punts("Outings", 160, [...old, 18, 14, 62])]), bookFile("Punts.xlsx", [punts("Outings", 160, old)]));
  expect(more).toEqual([]);
  expect(line).toContain('sheet "Outings": it prints 3 pages across and not 2, with its last columns on pages of their own. First make columns C and I ');
  expect(line).toContain(', or the print gets too small to read. Then set it to one page wide, landscape (openpyxl: sheet_properties.pageSetUpPr.fitToPage = True, page_setup.fitToHeight = 0, page_setup.orientation = "landscape").');
});

it("says no more pages across where another text took as many before in one of the programs", async () => {
  const page = (width: number, late: string | null): string => {
    const s = punts("Towpath", 13, [16, 60, width]);
    s.put(5, 3, { v: "The punt at the lock is let again once the new thwart is in and dry, not before the end of the month, as Tom has the glue and is away until then" });
    if (late !== null) s.put(7, 3, { v: late });
    return bookFile("Punts.xlsx", [s]);
  };
  const late = "The punts are let from the first of May until the leaves are down, ".repeat(3);
  // In a column 111 wide LibreOffice, whose columns are narrower, runs the first text onto a page of its own already; in one 124 wide it fits everywhere.
  expect(await findings(page(111, late), page(111, null))).toEqual([]);
  expect(await findings(page(124, late), page(124, null))).toEqual([expect.stringMatching(/^- sheet "Towpath", C7: the text runs on over the empty cells to about column [A-Z]+, so the sheet prints 3 pages across and not 2\./u)]);
});

it("leaves alone a sheet that printed as many pages across before for a long text, though its values now take them", async () => {
  const old = [16, 14, 40, 16, 12, 10];
  const book = (widths: readonly number[]): string => {
    const s = punts("Outings", 20, widths);
    s.put(24, 1, { v: `${"The punts are let from the first of May until the leaves are down, ".repeat(4)}and no longer.` });
    return bookFile("Punts.xlsx", [s]);
  };
  expect(await findings(book([...old, 18, 14, 62]), book(old))).toEqual([]);
});

it("names a heading for later pages where the list alone goes on there, a footnote under it or not, and none where another table or notes follow", async () => {
  const list = (under: (s: XSheet) => void): string => {
    const s = punts("Towpath", 60, FOUR);
    under(s);
    return byScript(s);
  };
  const notes = (from: number, many: number) => (s: XSheet): void => {
    for (let r = from; r < from + many; r++) s.put(r, 1, { v: `Pole ${r}` });
  };
  const repeat = [expect.stringContaining("only the first of its pages down shows its heading, row 1.")];
  expect(await findings(list(() => {}))).toEqual(repeat);
  expect(await findings(list(notes(63, 1)))).toEqual(repeat);
  expect(await findings(list(notes(63, 6)))).toEqual([]);
  expect(await findings(list(notes(140, 1)))).toEqual([]);
  const second = (s: XSheet): void => {
    s.line(64, 1, ["Thwarts", "Poles", "Fee"].map((v) => ({ v, s: { font: { bold: true } } })));
    for (let r = 65; r < 70; r++) s.line(r, 1, [{ v: `Rowlocks ${r}` }, { v: r }, { v: r * 2 }]);
  };
  expect(await findings(list(second))).toEqual([]);
});

it("names the heading of a list of many pages though a few lines or a small table stand under it", async () => {
  const long = (under: (s: XSheet) => void): string => {
    const s = punts("Towpath", 500, FOUR);
    under(s);
    return byScript(s);
  };
  const sums = (from: number) => (s: XSheet): void => {
    ["Punts out", "Punts in", "Poles lost", "Fees", "Fees owed"].forEach((v, k) => s.line(from + k, 1, [{ v }, { v: 4 + k }]));
  };
  const repeat = [expect.stringContaining("only the first of its pages down shows its heading, row 1.")];
  expect(await findings(long(sums(503)))).toEqual(repeat);
  expect(await findings(long(sums(600)))).toEqual(repeat);
});

it("takes tables in the same columns, a row apart, for no one list whose heading a later page lacks", async () => {
  const bold = (v: string): { readonly v: string; readonly s: { readonly font: { readonly bold: true } } } => ({ v, s: { font: { bold: true } } });
  const s = new XSheet("Working");
  s.cols.push({ min: 1, max: 5, width: 15 });
  s.line(1, 1, ["Punts from", "Share kept", "Rule"].map(bold));
  [0, 60, 70, 80].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k / 4 }, { v: "4" }]));
  s.put(7, 1, bold("Upper stage"));
  s.line(8, 1, [{ v: "Trips to share" }, { v: 320 }]);
  s.line(9, 1, ["Step", "Share", "Held", "Left", "Next share"].map(bold));
  for (let r = 10; r < 70; r++) s.line(r, 1, [1, 2, 3, 4, 5].map((k) => ({ v: r * k })));
  expect(await findings(byScript(s))).toEqual([]);
});

it("takes no row of a long list of names and values for its heading, where one value or two in a row are in words", async () => {
  const list = (...inWords: readonly number[]): string => {
    const s = new XSheet("Rates");
    s.cols.push({ min: 1, max: 2, width: 24 });
    for (let r = 1; r <= 90; r++) s.line(r, 1, [{ v: `Punt ${r}` }, { v: inWords.includes(r) ? "by arrangement" : r * 3 }]);
    return byScript(s);
  };
  expect(await findings(list(11))).toEqual([]);
  expect(await findings(list(31, 32))).toEqual([]);
});

it("says to repeat the names of the rows of a new sheet that no page holds at a size that reads, and nothing once they are", async () => {
  const wide = (): string => byScript(punts("Outings", 12, [24, ...Array.from({ length: 24 }, () => 14)]));
  expect(await findings(wide())).toEqual([
    expect.stringMatching(/^- sheet "Outings": it prints \d pages across, and only the first shows what its rows are, column A\. Repeat that column .* and turn it to landscape \(openpyxl: print_title_cols = "A:A", page_setup\.orientation = "landscape"\)\.$/u),
  ]);
  const names = '<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">Outings!$A:$A</definedName></definedNames>';
  expect(await findings(edited(wide(), "xl/workbook.xml", "</sheets>", `</sheets>${names}`))).toEqual([]);
});

it("takes days for the names of rows as it does words, and plain numbers for none", async () => {
  const months = (look: { readonly s?: "date" }): string => {
    const s = new XSheet("Outings");
    s.line(1, 1, Array.from({ length: 24 }, (_, k) => ({ v: k === 0 ? "Month" : `Stage ${k}` })));
    s.cols.push({ min: 1, max: 24, width: 14 });
    for (let r = 2; r < 14; r++) s.line(r, 1, [{ v: 46_000 + r * 31, ...look }, ...Array.from({ length: 23 }, (_, k) => ({ v: r * k + 3 }))]);
    return byScript(s);
  };
  expect(await findings(months({ s: "date" }))).toEqual([expect.stringMatching(/^- sheet "Outings": it prints \d pages across, and only the first shows what its rows are, column A\. Repeat that column /u)]);
  expect(await findings(months({}))).toEqual([]);
});

it("holds a table that is turned for its names to one page down, where it took one before", async () => {
  const held =
    'Repeat that column at the left of each page, turn it to landscape and set it to one page tall (openpyxl: print_title_cols = "A:A", page_setup.orientation = "landscape", sheet_properties.pageSetUpPr.fitToPage = True, page_setup.fitToWidth = 0, page_setup.fitToHeight = 1).';
  const [line] = await findings(byScript(punts("Outings", 38, [44, ...Array.from({ length: 13 }, () => 14)])));
  expect(line).toContain(held);
  // Rows that just fill the turned page: one program or another gives them more height than that.
  const [full] = await findings(byScript(punts("Outings", 32, [44, ...Array.from({ length: 13 }, () => 14)])));
  expect(full).toContain(held);
});

it("names a column of notes made wider than its paper in a sheet that printed on two pages before, and none that was so", async () => {
  const line = "Counts are the trips begun in each week, by the day the punt left the stage, and trips given up for rain are left out of every figure on the other sheets.";
  const trips = (width: number, last = "wet"): XSheet => {
    const s = new XSheet("Outings");
    [16, 24, 24, 24, width].forEach((w, k) => s.cols.push({ min: k + 1, max: k + 1, width: w }));
    s.line(1, 1, ["Punt", "Left", "Back", "Fee", "Notes"].map((v) => ({ v, s: { font: { bold: true } } })));
    for (let r = 2; r <= 9; r++) s.line(r, 1, [{ v: `Punt ${r - 1}` }, { v: r }, { v: r + 3 }, { v: 12 }, { v: r === 9 ? last : line, s: { wrap: true } }]);
    return s;
  };
  expect(await findings(byScript(trips(140)), byScript(trips(50)))).toEqual([
    '- sheet "Outings": its column E is wider than its paper, whose edge cuts the ends off its lines in print. Make column E 85 wide with the text wrapped and no height set on its rows.',
  ]);
  expect(await findings(byScript(trips(85)), byScript(trips(50)))).toEqual([]);
  expect(await findings(byScript(trips(140, "dry")), byScript(trips(140)))).toEqual([]);
});

it("names a sheet of notes whose one column is wider than its paper, and none that fits it, is set to a page, or was so before", async () => {
  const line = "Counts are the trips begun in each week, by the day the punt left the stage, and trips given up for rain are left out of every figure on the other sheets.";
  const notes = (width: number, text = line, wrap = true): XSheet => {
    const s = new XSheet("Read me");
    s.cols.push({ min: 1, max: 1, width });
    [`Trips by week`, text, text].forEach((v, k) => s.line(k + 1, 1, [{ v, s: { wrap } }]));
    return s;
  };
  const said =
    '- sheet "Read me": its column A is wider than its paper, whose edge cuts the ends off its lines in print. Make column A 85 wide with the text wrapped and no height set on its rows.';
  expect(await findings(byScript(notes(140)))).toEqual([said]);
  expect(await findings(byScript(notes(85)))).toEqual([]);
  expect(await findings(byScript(notes(140, line, false)))).toEqual([said]);
  expect(await findings(byScript(notes(90)))).toEqual([]);
  expect(await findings(byScript(notes(140, "Trips are counted by week.")))).toEqual([]);
  expect(await findings(edited(byScript(notes(140)), SHEET, ...FIT))).toEqual([]);
  expect(await findings(byScript(notes(140, `${line} Tows are not trips.`)), byScript(notes(140)))).toEqual([]);
  expect(await findings(byScript(notes(140), punts("Outings", 12, SEVEN)))).toEqual([
    expect.stringMatching(/^- sheets "Read me" and "Outings": "Outings" prints several pages across, with columns on pages of their own; column A of "Read me" is wider than its paper, whose edge cuts the ends off the lines in print\. Make column A 85 wide in "Read me" with the text wrapped and no height set on its rows\. Set "Outings" to one page \(/u),
  ]);
});
