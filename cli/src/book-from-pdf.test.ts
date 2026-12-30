// A workbook made of a PDF's tables: a sheet for each, its figures and dates values that show as they are printed, read
// back from the file made. How a column's words become numbers is in the service's ao/book-from-pdf/column.test.ts.
import { existsSync, readFileSync } from "node:fs";
import { ENTROPY } from "@agentic-office/calls/file";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { bookFromPdfBytes } from "@agentic-office/service/ao/book-from-pdf";
import { shownText } from "@agentic-office/service/core/regions";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { afterEach, expect, test } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, picture, rule, words } from "./testing/drawn-pdf.ts";
import { besides, removeFolders } from "./testing/page-files.ts";
import { taggedPdf, type OfCell } from "./testing/tagged-pdf.ts";
import { text } from "./pdf/testing/made.ts";

afterEach(removeFolders);

type Rows = readonly (readonly string[])[];
const pdfium = pdfiumEngine(pdfiumHere());

interface Sheet {
  readonly name: string;
  /** Its cells as they show, and what they hold. */
  readonly rows: string[][];
  readonly held: (string | number | null)[][];
  /** The sides its cells stand at. */
  readonly sides: string[][];
  readonly merged: number;
  readonly frozen: number;
}
/** The sheets of a workbook made. */
function sheetsOf(file: Uint8Array): Sheet[] {
  const read = modelOf(file);
  if (typeof read === "string") throw new Error(read);
  return read.model.sheets.map((s) => {
    const rows = s.cells.rowNumbers().map((r) => s.cells.row(r));
    const wide = Math.max(...rows.flat().map((c) => c.at.col));
    const by = <T>(none: T, of: (c: (typeof rows)[number][number]) => T): T[][] => rows.map((r) => Array.from({ length: wide }, (_, k) => { const c = r.find((x) => x.at.col === k + 1); return c === undefined ? none : of(c); }));
    return {
      name: s.name,
      rows: by("", (c) => shownText(c, read.model).shown),
      held: by<string | number | null>(null, (c) => (c.cached?.kind === "number" ? c.cached.n : c.cached?.kind === "text" ? c.cached.s : null)),
      sides: by("", (c) => read.model.styles.classOf(c.xf)?.align.horizontal ?? ""),
      merged: s.merges.length,
      frozen: s.frozen?.rows ?? 0,
    };
  });
}
async function made(pdf: Uint8Array | readonly (readonly string[])[]): Promise<{ readonly sheets: Sheet[]; readonly said: string; readonly whole: boolean }> {
  const read = await bookFromPdfBytes(pdf instanceof Uint8Array ? pdf : drawnPdf(pdf), pdfium, ENTROPY, { file: "Yard.xlsx", source: "Yard.pdf" });
  if (!read.ok) throw new Error(read.why);
  return { sheets: sheetsOf(read.file), said: read.said.join("\n"), whole: read.whole };
}
/** Rows of words, each cell at its column's left and a cell's lines "|" apart, `step` points a row of one line, the first row bold. */
function rowsAt(xs: readonly number[], top: number, rows: Rows, step = 18, bold = 1): string[] {
  let y = top;
  return rows.flatMap((r, k) => {
    const at = y;
    y += step + 12 * (Math.max(...r.map((c) => c.split("|").length)) - 1);
    return r.flatMap((c, j) => c.split("|").flatMap((t, i) => (t === "" ? [] : [words(xs[j] ?? 0, at + 12 * i, t, k < bold ? "B 10" : "F 10")])));
  });
}
const whole = (rows: Rows): string[][] => rows.map((r) => r.map((c) => c.replaceAll("|", " ")));
const PROSE = "The two of us went round on Monday and wrote down what we found there in the book by the door.";
const YIELDS: Rows = [["Plot", "Weight (kg)", "Share", "Change", "Picked"], ["Heath Farm", "1,234.50", "12 %", "(12)", "3 Sep 2026"], ["Beck House", "980.00", "9 %", "4", "14 Sep 2026"], ["Lower Paddock", "12,040.25", "79 %", "(7)", "2 Oct 2026"]];
const COLS = [72, 180, 260, 340, 430];
const grid = (rows: number): string[] => [...Array.from({ length: rows + 1 }, (_, k) => rule(68, 104 + 18 * k, 500, 104 + 18 * k)), ...[68, 176, 256, 336, 426, 500].map((x) => rule(x, 104, x, 104 + 18 * rows))];

test("a table is a sheet named by its caption, its figures and dates values that show as printed, its headings frozen, figures flush right; pages with no table are told", async () => {
  const { sheets, said, whole: held } = await made([[...text(60, PROSE), words(72, 90, "Table 1. Yields by plot", "B 10"), ...grid(4), ...rowsAt(COLS, 116, YIELDS)], text(60, PROSE)]);
  expect(sheets).toEqual([{ name: "Table 1 Yields by plot", rows: YIELDS, held: expect.anything(), sides: [["left", "right", "right", "right", "right"], ...Array(3).fill(expect.anything())], merged: 0, frozen: 1 }]);
  expect(sheets[0]?.held.slice(1, 3)).toEqual([["Heath Farm", 1234.5, 0.12, -12, 46268], ["Beck House", 980, 0.09, 4, 46279]]);
  expect([held, said]).toEqual([true, expect.stringMatching(/"Table 1 Yields by plot": page 1, 3 rows under 1 heading row, 5 columns[\s\S]*No table on page 2\./u)]);
});

test("a table with no rules keeps its rows: cells that wrap are one each, a footnote's mark is off its figure, dotted leaders are no words, a sign set apart is its figure's", async () => {
  const repairs: Rows = [["Part", "What was done", "Cost"], ["Winch drum and|its brake", "Taken down, cleaned and|greased, then put back with|two new pins", "212.40"], ["Fender", "Sewn where it had split|along the seam", "18.00"], ["Shackles, the set|by the jetty", "Counted; three were bent", "41.75"]];
  expect((await made([rowsAt([72, 170, 320], 100, repairs)])).sheets.map((s) => s.rows)).toEqual([whole(repairs)]);
  const stores: Rows = [["Bought", "Number", "Stock no."], ["Ladders with three legs", "4", "00412"], ["Picking bags", "24", "00413"], ["Bushel boxes", "310", "20031"]];
  const noted = await made([[...rowsAt([72, 260, 330], 116, stores), words(271.5, 148, "1", "F 6"), words(72, 230, "1", "F 6"), words(77, 234, "Counted twice at the gate.", "F 8")]]);
  expect([noted.sheets[0]?.rows, noted.sheets[0]?.held[2], noted.said]).toEqual([stores, ["Picking bags", 24, "00413"], expect.stringContaining('B3: mark 1, "Counted twice at the gate."')]);
  const loads = [["November", "1,414", "+", "12"], ["December", "1,482", "-", "68"], ["January", "1,393", "-", "89"]].flatMap(([a = "", b = "", s = "", c = ""], k) => [words(72, 134 + 18 * k, `${a} . . . . . . . . . . . . . . . . .`), words(300, 134 + 18 * k, b), words(360, 134 + 18 * k, s), words(395, 134 + 18 * k, c)]);
  const led = await made([[words(72, 116, "Month", "B 10"), words(290, 116, "Loads", "B 10"), words(375, 116, "Change", "B 10"), ...loads]]);
  expect([led.sheets[0]?.rows, led.sheets[0]?.held[3]?.[2]]).toEqual([[["Month", "Loads", "Change"], ["November", "1,414", "+12"], ["December", "1,482", "-68"], ["January", "1,393", "-89"]], -89]);
});

test("a heading over several columns is one merged cell over them, and both heading rows stay as the sheet scrolls", async () => {
  const body: Rows = [["Team", "Planned", "Actual", "Planned", "Actual"], ["Pruning", "1,200", "1,185", "340", "362"], ["Picking", "80", "96", "4,100", "4,387"], ["Grading", "0", "0", "2,250", "2,198"]];
  const { sheets } = await made([[words(230, 116, "Spring", "B 10"), words(380, 116, "Autumn", "B 10"), rule(200, 121, 310, 121), rule(350, 121, 460, 121), ...rowsAt([72, 200, 270, 350, 420], 134, body)]]);
  expect([sheets[0]?.rows[0]?.filter((t) => t !== ""), sheets[0]?.rows.slice(2), sheets[0]?.frozen]).toEqual([["Team", "Spring", "Autumn"], body.slice(1), 2]);
  expect(sheets[0]?.merged).toBeGreaterThanOrEqual(2);
});

test("a table over the end of a page is one sheet, its heading row once and the row that the end cuts whole; one that the PDF's tags name has their cells", async () => {
  const xs = [72, 130, 220];
  const rows = (from: number, n: number): string[][] => Array.from({ length: n }, (_, k) => [`K-${from + k}`, `${((from + k) % 28) + 1} May 2031`, `${40 + 3 * (from + k)}`]);
  const head = ["Tag", "Tested", "Load"];
  const { sheets, said } = await made([[...rowsAt(xs, 500, [head, ...rows(1, 6), ["K-", "7 May", "61"]])], [...rowsAt(xs, 60, [["7", "2031", ""], ...rows(8, 6)], 18, 0)]]);
  expect([sheets.map((s) => s.rows), said]).toEqual([[[head, ...rows(1, 6), ["K-7", "7 May 2031", "61"], ...rows(8, 6)]], expect.stringContaining("pages 1-2")]);
  expect((await made([rowsAt(xs, 500, [head, ...rows(1, 6)]), rowsAt(xs, 60, [head, ...rows(7, 6)])])).sheets.map((s) => s.rows)).toEqual([[head, ...rows(1, 12)]]);
  const tagged: Rows = [["Item", "Spent", "Left"], ["Pond liner by the gate,|with its stones", "1,184.40", "(284.40)"], ["Notice board", "", "95.00"]];
  const cells = (rs: Rows, from: number, top: number): OfCell[] => rs.flatMap((r, k) => r.flatMap((t, col) => (t === "" ? [] : [{ row: from + k, col, ops: t.split("|").map((part, i) => words([72, 260, 340][col] ?? 0, top + 25 * k + 12 * i, part)) }])));
  expect((await made(taggedPdf({ rows: 3, cols: 3, head: 1 }, [cells(tagged.slice(0, 2), 0, 600), cells(tagged.slice(2), 2, 80)]))).sheets.map((s) => s.rows)).toEqual([whole(tagged)]);
});

test("two tables are two sheets, under each other or with columns of their own, and words beside, over or round a table are not its; a date that reads two ways is left as typed and named", async () => {
  const nights: Rows = [["Month", "Nights", "Lowest"], ["March", "11", "-4.2"], ["April", "6", "-2.5"], ["May", "2", "0.8"]];
  const lent: Rows = [["Keeper", "Boxes", "From", "Paid"], ["Heath Farm", "12", "03/04/2026", "yes"], ["Beck House", "7", "05/06/2026", "no"], ["Quarry End", "3", "07/08/2026", "no"]];
  const two = await made([[...rowsAt([72, 210, 380], 100, nights, 16), ...rowsAt([72, 170, 290, 450], 188, lent, 16)]]);
  expect([two.sheets.map((s) => s.rows), two.sheets[1]?.held[1]?.[2], two.said]).toEqual([[nights, lent], "03/04/2026", expect.stringContaining('C2: "03/04/2026" is day 3 of month 4 or day 4 of month 3')]);
  const beside = Array.from({ length: 14 }, (_, k) => words(60, 80 + 12 * k, "We walked the rows and wrote down each", "F 10"));
  expect((await made([[...beside, ...rowsAt([330, 420, 490], 100, nights, 16)]])).sheets.map((s) => s.rows)).toEqual([nights]);
  // The page's text is in two columns, over the table and under it.
  const halves = (down: number): string[] => [72, 320].flatMap((x, c) => Array.from({ length: 7 }, (_, k) => words(x, down + 5 * c + 13 * k, `${k === 0 ? "The" : "days, and the"} ${["slipway was closed for", "winch was off its bed"][c]} ${["nine", "seven", "eleven"][k % 3]}`)));
  expect((await made([[...halves(100), ...rowsAt([72, 280, 460], 240, nights, 14), ...halves(330)]])).sheets.map((s) => s.rows)).toEqual([nights]);
  expect((await made([[words(72, 100, "The prices below are those the chandler gave us at the door on the day, and hold until the end of"), words(72, 113, "June, less 5.00 on orders over 250.00."), ...rowsAt([72, 172, 232], 128, nights, 14)]])).sheets.map((s) => s.rows)).toEqual([nights]);
});

test("the command makes the workbook and opens it; from a PDF with no table that it can read, or of scans, it makes nothing and says what to do", async () => {
  const files = besides({ "Yard.pdf": drawnPdf([[...grid(4), ...rowsAt(COLS, 116, YIELDS)]]), "Prose.pdf": drawnPdf([text(60, PROSE)]), "Scan.pdf": drawnPdf([[picture(0, 0, 612, 792)]]) });
  const ao = async (name: string) => {
    const from = files[name] ?? "";
    const file = from.replace(/pdf$/u, "xlsx");
    return { ...(await runAo(["new", file, "--from", from], { PATH: "" })), file, there: existsSync(file) };
  };
  const yard = await ao("Yard.pdf");
  expect([yard.exit, yard.text.split("\n")[0], sheetsOf(new Uint8Array(readFileSync(yard.file)))[0]?.rows, existsSync(`${yard.file}.ao/README.md`)]).toEqual([0, expect.stringContaining("Made Yard.xlsx from the one table of Yard.pdf (1 page)"), YIELDS, true]);
  expect([await ao("Prose.pdf"), await ao("Scan.pdf")]).toMatchObject([{ exit: 2, there: false, text: expect.stringContaining("has no table ao can read on its one page: nothing was made") }, { exit: 2, there: false, text: expect.stringContaining("needs OCR") }]);
});
