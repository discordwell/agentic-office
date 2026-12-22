// ao new <file.xlsx> --from <file.pdf>: a workbook of a PDF's tables, a sheet each. The PDFs are drawn here with no
// tags, so that a table is what its rules and its words' places show: ruled into cells, with no rules, with merged
// headings, over a page's end, two on a page. Every cell of each sheet is held against the table as typed: figures and
// dates as values that show as printed, words as words. What cannot be read for sure is named by its cell.
import { existsSync, readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { fromPdfFixture } from "./testing/from-pdf.ts";
import { sheetsShown, type ShownSheet } from "./testing/shown-cells.ts";

const MS = 120_000;

afterEach(removeCopies);

/** A dash as the page fonts' encoding writes it. */
const DASH = "\u0096";

/** Rows of words, each cell at its column's left, the first at `top`, `step` points a row; those before `bold` in bold. */
const rowsAt = (cols: readonly number[], top: number, rows: readonly (readonly string[])[], bold = 1, step = 18): string[] =>
  rows.flatMap((r, k) => r.flatMap((t, j) => (t === "" ? [] : [words(cols[j] ?? 0, top + step * k, t.replace("\u2013", DASH), k < bold ? "B 10" : "F 10")])));

/** The rules round every cell of rows drawn by rowsAt, to `right`. */
function grid(cols: readonly number[], right: number, top: number, rows: number, step = 18): string[] {
  const [y0, y1] = [top - 12, top - 12 + step * rows];
  const xs = [...cols.map((x) => x - 4), right];
  return [...Array.from({ length: rows + 1 }, (_, k) => rule(xs[0] ?? 0, y0 + step * k, right, y0 + step * k)), ...xs.map((x) => rule(x, y0, x, y1))];
}

const PROSE = "The two of us went round on Monday and wrote down what we found there in the book by the door.";

/** ao new --from on a PDF: its answer and the workbook's sheets. */
async function made(pdf: Uint8Array): Promise<{ text: string; exit: number; sheets: ShownSheet[]; file: string }> {
  const source = written("yard.pdf", pdf);
  const file = source.replace(/pdf$/u, "xlsx");
  const out = await runAo(["new", file, "--from", source], { PATH: "" });
  return { ...out, file, sheets: existsSync(file) ? sheetsShown(file) : [] };
}

const COLS = [72, 180, 260, 340, 430];
const YIELDS = [
  ["Plot", "Weight (kg)", "Share", "Change", "Picked"],
  ["Heath Farm", "1,234.50", "12 %", "(12)", "3 Sep 2026"],
  ["Beck House", "980.00", "9 %", "4", "14 Sep 2026"],
  ["Lower Paddock", "12,040.25", "79 %", "(7)", "2 Oct 2026"],
];

describe("a table ruled into cells", () => {
  it("is a sheet named by its caption, its figures and dates values that show as printed, its heading row bold and frozen", async () => {
    const m = await made(drawnPdf([[words(72, 60, PROSE), words(72, 90, "Table 1. Yields by plot", "B 10"), ...grid(COLS, 500, 116, 4), ...rowsAt(COLS, 116, YIELDS)]]));
    expect(m.exit, m.text).toBe(0);
    const [sheet] = m.sheets;
    expect(m.sheets.map((s) => s.name)).toEqual(["Table 1 Yields by plot"]);
    expect(sheet?.rows).toEqual(YIELDS);
    expect(["B2", "C2", "D2", "D3", "E2"].map((a) => sheet?.held.get(a))).toEqual([1234.5, 0.12, -12, 4, 46268]);
    expect(sheet?.frozenRows).toBe(1);
    expect(["A1", "B1", "A2", "B2"].map((a) => sheet?.stands.get(a))).toEqual(["left bold", "right bold", "", ""]);
    expect(m.text).toContain("Made yard.xlsx from the one table of yard.pdf (1 page). yard.pdf is as it was.");
    expect(m.text).toContain('"Table 1 Yields by plot": page 1, 3 rows under 1 heading row, 5 columns; numbers in B:D, dates in E.');
    expect(m.text).toContain("The words outside the table are not in yard.xlsx.");
    expect(readFileSync(`${m.file}.ao/README.md`, "utf8")).not.toBe("");
  }, MS);

  it("leaves a page with no table named", async () => {
    const m = await made(drawnPdf([[words(72, 60, PROSE)], [...grid(COLS, 500, 116, 4), ...rowsAt(COLS, 116, YIELDS)], [words(72, 60, PROSE)]]));
    expect(m.text).toContain("No table on pages 1 and 3.");
  }, MS);
});

describe("a table with no rules", () => {
  const cols = [72, 260, 330, 420];
  const rows = [
    ["Bought", "Number", "Price", "Stock no."],
    ["Ladders with three legs", "4", "£86.00", "00412"],
    ["Picking bags", "24", "£11.75", "00413"],
    ["Bushel boxes", "310", "£3.20", "20031"],
    ["Sent back: one sprayer", "(1)", "£129.00", "00977"],
  ];
  it("keeps stock numbers as typed, and takes a footnote's mark off its figure and says so", async () => {
    const mark = words(271.5, 148, "1", "F 6");
    const note = [words(72, 230, "1", "F 6"), words(77, 234, "Counted twice at the gate.", "F 8")];
    const m = await made(drawnPdf([[words(72, 90, "Table 2. Stores", "B 10"), ...rowsAt(cols, 116, rows), mark, ...note]]));
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets[0]?.rows).toEqual(rows);
    expect(["B3", "C2", "B5", "D2", "D4"].map((a) => m.sheets[0]?.held.get(a))).toEqual([24, 86, -1, "00412", "20031"]);
    expect(m.text).toContain("Footnote marks printed after a figure are not in its cell:");
    expect(m.text).toContain('"Table 2 Stores" B3: mark 1, "Counted twice at the gate."');
  }, MS);

  it("reads dotted leaders as no words, signs set apart as their figures', and a year alone as its rows' name", async () => {
    const at = [72, 300, 380];
    const lead = " . . . . . . . . . . . . . . . . .";
    const signed = (y: number, sign: string, n: string): string[] => [words(360, y, sign), words(395, y, n)];
    const m = await made(
      drawnPdf([
        [
          words(72, 90, "Table 3. Loads by month", "B 10"),
          words(72, 116, "Month", "B 10"),
          words(290, 116, "Loads", "B 10"),
          words(375, 116, "Change", "B 10"),
          words(72, 134, "2025"),
          ...[["November", "1,414", "+", "12"], ["December", "1,482", "+", "68"]].flatMap(([a = "", b = "", s = "", c = ""], k) => [words(72, 152 + 18 * k, a + lead), words(at[1] ?? 0, 152 + 18 * k, b), ...signed(152 + 18 * k, s, c)]),
          words(72, 188, "2026"),
          ...[["January", "1,393", "-", "89"], ["February", "1,540", "+", "147"]].flatMap(([a = "", b = "", s = "", c = ""], k) => [words(72, 206 + 18 * k, a + lead), words(at[1] ?? 0, 206 + 18 * k, b), ...signed(206 + 18 * k, s, c)]),
        ],
      ]),
    );
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets[0]?.rows).toEqual([
      ["Month", "Loads", "Change"],
      ["2025", "", ""],
      ["November", "1,414", "+12"],
      ["December", "1,482", "+68"],
      ["2026", "", ""],
      ["January", "1,393", "-89"],
      ["February", "1,540", "+147"],
    ]);
    expect(["C3", "C6"].map((a) => m.sheets[0]?.held.get(a))).toEqual([12, -89]);
  }, MS);

  it("is not read with the words of the page's other column", async () => {
    const left = Array.from({ length: 14 }, (_, k) => words(60, 80 + 12 * k, "We walked the rows and wrote down each", "F 10"));
    const table = rowsAt([330, 420, 490], 100, [["Month", "Nights", "Lowest"], ["March", "11", "4.2"], ["April", "6", "2.5"], ["May", "2", "0.8"]], 1, 16);
    const m = await made(drawnPdf([[...left, ...table]]));
    expect(m.sheets[0]?.rows).toEqual([["Month", "Nights", "Lowest"], ["March", "11", "4.2"], ["April", "6", "2.5"], ["May", "2", "0.8"]]);
  }, MS);
});

describe("the sheet's columns", () => {
  it("stand as a workbook's: figures right though printed left, a dash among them with them, words beside them a step off", async () => {
    const rows = [["Kept", "Price", "Place"], ["Rakes", "4.50", "by the door"], ["Hoes", "\u2013", "at the back"], ["Ladders", "86.00", "outside"]];
    const m = await made(drawnPdf([[words(72, 90, "Table 8. Shed stock", "B 10"), ...rowsAt([72, 180, 260], 116, rows)]]));
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets[0]?.rows).toEqual(rows);
    expect(["B1", "C1", "B2", "B3", "C2"].map((a) => m.sheets[0]?.stands.get(a))).toEqual(["right bold", "left 1 bold", "", "right", "left 1"]);
  }, MS);

  it("name a cell whose last line is one letter, which may be the end of its word", async () => {
    const cols = [72, 180, 260];
    const rows = [["Spare", "Versio", "Opens"], ["Nozzle", "2.4", "10:15"], ["Gasket", "3.1", "11:45"]];
    const at = (k: number): number => [116, 146, 164][k] ?? 0;
    const cells = rows.flatMap((r, k) => r.map((t, j) => words(cols[j] ?? 0, at(k), t, k === 0 ? "B 10" : "F 10")));
    const rules = [104, 134, 152, 170].map((y) => rule(68, y, 330, y));
    const m = await made(drawnPdf([[words(72, 90, "Table 9. Sprayer spares", "B 10"), ...cells, words(180, 128, "n", "B 10"), ...rules, ...[68, 176, 256, 330].map((x) => rule(x, 104, x, 170))]]));
    expect(m.sheets[0]?.rows[0]).toEqual(["Spare", "Versio n", "Opens"]);
    expect(m.text).toContain('"Table 9 Sprayer spares" B1: "Versio n" may end in one word that its cell was too narrow for');
  }, MS);
});

describe("headings over several columns", () => {
  it("are merged cells over them, both heading rows frozen", async () => {
    const cols = [72, 200, 270, 350, 420];
    const body = [["Pruning", "1,200", "1,185", "340", "362"], ["Picking", "80", "96", "4,100", "4,387"], ["Grading", "0", "0", "2,250", "2,198"]];
    const m = await made(
      drawnPdf([
        [
          words(72, 90, "Table 4. Hours by season", "B 10"),
          words(230, 116, "Spring", "B 10"),
          words(380, 116, "Autumn", "B 10"),
          rule(200, 121, 310, 121),
          rule(350, 121, 460, 121),
          ...rowsAt(cols, 134, [["Team", "Planned", "Actual", "Planned", "Actual"], ...body]),
        ],
      ]),
    );
    expect(m.exit, m.text).toBe(0);
    const [sheet] = m.sheets;
    expect(sheet?.rows.slice(2)).toEqual(body);
    expect(sheet?.rows[1]?.slice(1)).toEqual(["Planned", "Actual", "Planned", "Actual"]);
    expect([sheet?.rows[0]?.[1], sheet?.rows[0]?.[3]]).toEqual(["Spring", "Autumn"]);
    expect(sheet?.merged).toEqual(expect.arrayContaining(["B1:C1", "D1:E1"]));
    expect(sheet?.frozenRows).toBe(2);
  }, MS);
});

describe("a table over a page's end", () => {
  it("is one sheet, its repeated heading row once", async () => {
    const cols = [72, 160, 260, 340];
    const head = ["Load", "Sent", "Bins", "Weight (t)"];
    const loads = Array.from({ length: 50 }, (_, k) => [`L-${String(k + 1).padStart(3, "0")}`, `${1 + (k % 28)} Oct 2026`, String(12 + (k % 7)), (3.1 + 0.17 * (k % 11)).toFixed(2)]);
    const m = await made(
      drawnPdf([
        [words(72, 60, "Table 5. Loads sent", "B 10"), ...rowsAt(cols, 90, [head, ...loads.slice(0, 36)])],
        rowsAt(cols, 60, [head, ...loads.slice(36)]),
      ]),
    );
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets).toHaveLength(1);
    expect(m.sheets[0]?.rows).toEqual([head, ...loads]);
    expect(m.text).toContain('"Table 5 Loads sent": pages 1-2, 50 rows under 1 heading row, 4 columns; numbers in C:D, dates in B.');
  }, MS);
});

describe("two tables on one page", () => {
  it("are a sheet each, a date whose day and month could be either left as typed and named", async () => {
    const nights = [["Month", "Nights", "Lowest"], ["March", "11", "-4.2"], ["April", "6", "-2.5"], ["May", "2", "0.8"]];
    const lent = [["Keeper", "Boxes", "From"], ["Heath Farm", "12", "03/04/2026"], ["Beck House", "7", "05/06/2026"], ["Quarry End", "3", "07/08/2026"]];
    const at = [72, 200, 300];
    const m = await made(
      drawnPdf([[words(72, 60, "Table 6. Frost nights", "B 10"), ...rowsAt(at, 84, nights), words(72, 190, PROSE), words(72, 230, "Table 7. Boxes lent", "B 10"), ...rowsAt(at, 254, lent)]]),
    );
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets.map((s) => s.name)).toEqual(["Table 6 Frost nights", "Table 7 Boxes lent"]);
    expect(m.sheets.map((s) => s.rows)).toEqual([nights, lent]);
    expect(m.sheets[1]?.held.get("C2")).toBe("03/04/2026");
    expect(m.text).toContain("Not sure of 3 cells");
    expect(m.text).toContain('"Table 7 Boxes lent" C2: "03/04/2026" is day 3 of month 4 or day 4 of month 3: no other date of the file shows which comes first');
  }, MS);
});

describe("a PDF whose tags name its table's cells", () => {
  it("gives its rows, an empty cell empty and in its place, over two pages", async () => {
    const { pdf } = fromPdfFixture("ledger-tagged.pdf");
    const file = pdf.replace(/pdf$/u, "xlsx");
    const out = await runAo(["new", file, "--from", pdf], { PATH: "" });
    expect(out.exit, out.text).toBe(0);
    const [sheet] = sheetsShown(file);
    expect(sheet?.rows).toHaveLength(38);
    expect(sheet?.rows).toContainEqual(["Pond liner by the north gate, with its edging stones and pump", "900.00", "1,184.40", "(284.40)"]);
    expect(sheet?.rows).toContainEqual(["Notice board", "95.00", "", "95.00"]);
  }, MS);
});

describe("ao new <file.xlsx> --from refuses", () => {
  it("a PDF with no table it can read, or of scans, in words that say what to do, and makes nothing", async () => {
    const none = await made(drawnPdf([[words(72, 60, PROSE)]]));
    expect(none).toMatchObject({ exit: 2, sheets: [], text: 'ao: yard.pdf has no table ao can read on its one page: nothing was made. For its words, make a Word file: ao new "yard.docx" --from "yard.pdf".' });
    const { pdf } = fromPdfFixture("scan.pdf");
    const scan = await runAo(["new", pdf.replace(/pdf$/u, "xlsx"), "--from", pdf], { PATH: "" });
    expect(scan.exit).toBe(2);
    expect(scan.text).toContain("needs OCR, which ao does not do. Nothing was made.");
    expect(existsSync(pdf.replace(/pdf$/u, "xlsx"))).toBe(false);
  }, MS);

  it("what it cannot make", async () => {
    const pdf = written("yard.pdf", drawnPdf([[words(72, 60, PROSE)]]));
    const file = pdf.replace(/pdf$/u, "xlsx");
    const asked = async (...args: string[]): Promise<string> => (await runAo(["new", file, ...args], { PATH: "" })).text;
    expect(await asked("--from", pdf, "--from", pdf)).toBe("ao: --from takes one PDF for a workbook of its tables: make one workbook a PDF");
    expect(await asked("--from", `${pdf} · pages 2`)).toBe(`ao: --from takes the PDF alone for a workbook, nothing after its name: every table of ${pdf} becomes a sheet`);
    expect(await asked("--from", pdf, "--like", pdf)).toBe("ao: --from and --like do not go together: a workbook made from a PDF has its tables' own look");
    expect(await asked("--from", `${pdf}.gone.pdf`)).toBe(`ao: no file ${pdf}.gone.pdf`);
    expect(existsSync(file)).toBe(false);
  });
});
