// ao new <file.docx> --from <file.pdf>: a table the PDF's tags name has the rows and cells they name in the Word file,
// whatever its words' places show: rows set as close as a cell's own lines, a row the page's end cuts, rows and columns
// left blank to fill in, and columns as wide as their widest words on any page. Drawn by hand.
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { taggedPdf, type OfCell, type Tagged } from "./testing/tagged-pdf.ts";
import { mainXml } from "./testing/word.ts";

const MS = 120_000;
afterAll(removeCopies);

interface Made {
  readonly text: string;
  /** Each table's rows, its cells' words, and its columns' widths in points. */
  readonly tables: { readonly rows: string[][]; readonly widths: number[] }[];
  /** The paragraphs outside its tables. */
  readonly beside: string[];
}

async function made(table: Tagged, pages: readonly (readonly (string | OfCell)[])[]): Promise<Made> {
  const source = written("fitting out.pdf", taggedPdf(table, pages));
  const docx = source.replace(/pdf$/u, "docx");
  const out = await runAo(["new", docx, "--from", source], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const xml = mainXml(docx);
  const wordsIn = (part: string): string => [...part.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1] ?? "").join("");
  const parts = (of: string, name: string): string[] => of.match(new RegExp(`<w:${name}[ >][\\s\\S]*?</w:${name}>`, "gu")) ?? [];
  return {
    text: out.text,
    tables: parts(xml, "tbl").map((t) => ({
      rows: parts(t, "tr").map((r) => parts(r, "tc").map(wordsIn)),
      widths: [...t.matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => Number(m[1]) / 20),
    })),
    beside: parts(xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/gu, ""), "p").map(wordsIn).filter((t) => t !== ""),
  };
}

/** A row's cells, each its lines "|" apart, drawn 12 pt apart from `top` down, the columns' lefts at `xs`. */
const drawnRow = (xs: readonly number[], top: number, row: number, cells: readonly string[], face = "F 10"): OfCell[] =>
  cells.flatMap((t, col) => (t === "" ? [] : [{ row, col, ops: t.split("|").map((part, i) => words(xs[col] ?? 0, top + 12 * i, part, face)) }]));
const said = (rows: readonly (readonly string[])[]): string[][] => rows.map((r) => r.map((t) => t.replaceAll("|", " ")));

const XS = [72, 190, 330];
const HEAD = ["Part", "What was done", "Kept by"];

describe("a table the PDF's tags name", () => {
  it("has a row for each of the file's, set as close as a cell's own lines, with no rules between them", async () => {
    const rows = [
      ["Winch drum|and its brake", "Taken down, cleaned|and greased", "Bosun"],
      ["Fender", "Sewn along the seam", "Deckhand"],
      ["Shackles by|the jetty", "Counted", "Bosun and|deckhand"],
      ["Rudder pin", "", "Bosun"],
      ["Tiller", "Two coats of|varnish, rubbed|down between", "Deckhand"],
    ];
    const tops = rows.map((_, k) => 120 + rows.slice(0, k).reduce((sum, r) => sum + 12 * Math.max(...r.map((t) => t.split("|").length)) + 1, 0));
    const m = await made({ rows: 6, cols: 3, head: 1 }, [[...drawnRow(XS, 106, 0, HEAD, "B 10"), ...rows.flatMap((r, k) => drawnRow(XS, tops[k] ?? 0, k + 1, r))]]);
    expect(m.tables.map((t) => t.rows)).toEqual([said([HEAD, ...rows])]);
    expect(m.beside).toEqual([]);
  }, MS);

  it("is one over its pages: a row the page's end cuts is one row, and its heading row drawn again there is left out", async () => {
    const rows = Array.from({ length: 24 }, (_, k) => [`Slipway ${k + 1}`, "Swept from the top|down to the water", k % 2 === 0 ? "Bosun" : "Deckhand"]);
    const again = HEAD.map((t, j) => words(XS[j] ?? 0, 60, t, "B 10"));
    const cut = rows[11] ?? [];
    const m = await made({ rows: 25, cols: 3, head: 1 }, [
      [...drawnRow(XS, 420, 0, HEAD, "B 10"), ...rows.slice(0, 11).flatMap((r, k) => drawnRow(XS, 440 + 26 * k, k + 1, r)), ...drawnRow(XS, 726, 12, [cut[0] ?? "", "Swept from the top", cut[2] ?? ""])],
      [...again, ...drawnRow(XS, 78, 12, ["", "down to the water", ""]), ...rows.slice(12).flatMap((r, k) => drawnRow(XS, 104 + 26 * k, k + 13, r))],
    ]);
    expect(m.tables.map((t) => t.rows)).toEqual([said([HEAD, ...rows])]);
    expect(m.beside).toEqual([]);
    expect(m.text).not.toContain("Lost:");
  }, MS);

  it("keeps the rows and the column left blank to fill in, and its caption over it", async () => {
    const rows = [["Kedge", "Rust off, two coats", ""], ["Thwart", "New screws", ""], ["", "", ""], ["", "", ""]];
    const m = await made({ rows: 5, cols: 3, head: 1, caption: [words(72, 90, "Work before the launch")] }, [
      [...drawnRow(XS, 110, 0, ["Part", "What was done", ""], "B 10"), ...rows.flatMap((r, k) => drawnRow(XS, 130 + 20 * k, k + 1, r))],
    ]);
    expect(m.tables.map((t) => t.rows)).toEqual([[["Part", "What was done", ""], ...rows]]);
    expect(m.beside).toEqual(["Work before the launch"]);
  }, MS);

  it("names a figure that may go on from the one over it in a cell too narrow for it", async () => {
    const rows = [["Tiller", "£31|0"], ["Rudder pin", "£45"], ["Paddle", "£8"]];
    const m = await made({ rows: 4, cols: 2, head: 1 }, [[["Part", "Cost"], ...rows].flatMap((r, k) => drawnRow([72, 190], 120 + 26 * k, k, r))]);
    expect(m.tables.map((t) => t.rows.length)).toEqual([4]);
    expect(m.text).toContain('Not sure of 1 cell of its tables, so look at it beside the PDF:\n  the table on page 1, row 2: "£31 0" may end in one word that its cell was too narrow for');
  }, MS);

  it("has columns wide enough for their widest words on any of its pages", async () => {
    const xs = [72, 190, 250];
    const row = (k: number): string[] => [`Rowlock ${k}`, k < 12 ? "ash" : "galvanised", k < 12 ? "yes" : "when the yard opens"];
    const page = (from: number, to: number, top: number): OfCell[] => Array.from({ length: to - from }, (_, k) => drawnRow(xs, top + 20 * k, from + k, row(from + k))).flat();
    const m = await made({ rows: 40, cols: 3, head: 0 }, [page(0, 12, 480), page(12, 40, 60)]);
    expect(m.tables.map((t) => t.rows)).toEqual([Array.from({ length: 40 }, (_, k) => row(k))]);
    // "galvanised" is 47.8 pt wide and "when the yard opens" 90.6 in Helvetica at 10 pt.
    const [, second = 0, third = 0] = m.tables[0]?.widths ?? [];
    expect(second).toBeGreaterThan(48);
    expect(third).toBeGreaterThan(91);
  }, MS);
});
