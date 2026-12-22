// ao new <file.docx> --from <file.pdf>: tables set close in a PDF with no tags and no rules, whose columns stand no
// further apart than words do, are Word tables of the cells a reader of the page sees; what may be read otherwise is
// named in the receipt, and a table's heading row printed on each page is no running head. Drawn by hand.
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

const MS = 120_000;
afterAll(removeCopies);

const PROSE = "We went round the yard on two mornings and wrote down what we found in the book that hangs by the door.";

/** Words at their columns, a line's words `size` high, the columns' lefts at `xs`; "" for none. */
const lineAt = (xs: readonly number[], down: number, cells: readonly string[], face = "F 10"): string[] =>
  cells.flatMap((t, j) => (t === "" ? [] : [words(xs[j] ?? 0, down, t, face)]));

interface Made {
  readonly text: string;
  /** Each table's rows, its cells' words. */
  readonly tables: string[][][];
  /** The paragraphs outside its tables. */
  readonly beside: string[];
}

async function made(pages: readonly (readonly string[])[]): Promise<Made> {
  const source = written("yard round.pdf", drawnPdf(pages));
  const docx = source.replace(/pdf$/u, "docx");
  const out = await runAo(["new", docx, "--from", source], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const xml = mainXml(docx);
  const wordsIn = (part: string): string => [...part.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1] ?? "").join("");
  const parts = (of: string, name: string): string[] => of.match(new RegExp(`<w:${name}[ >][\\s\\S]*?</w:${name}>`, "gu")) ?? [];
  return {
    text: out.text,
    tables: parts(xml, "tbl").map((t) => parts(t, "tr").map((r) => parts(r, "tc").map(wordsIn))),
    beside: parts(xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/gu, ""), "p").map(wordsIn).filter((t) => t !== ""),
  };
}

// Helvetica at 10 pt sets a figure 5.56 pt wide: "03/04/203" is 44.5 pt, so the next column starts 5 pt after it.
const XS = [72, 126, 176, 226];

describe("a table set as close as words stand", () => {
  it("has each date its narrow cell cuts whole, in its own column", async () => {
    const rows = [
      ["Slip", "Hauled", "Launched", "Found"],
      ["Upper Slip", "03/04/203|1", "05/06/203|1", "Two planks soft by the keel, both marked"],
      ["Jetty End", "04/04/203|1", "07/06/203|1", "Nothing to report"],
      ["Lee Slip", "11/05/203|1", "12/08/203|1", "Paint gone at the waterline"],
      ["Far Slip", "12/05/203|1", "01/09/203|1", "Rudder pin worn"],
    ];
    const drawn = rows.flatMap((r, k) => {
      const top = 130 + 28 * k;
      return r.flatMap((t, j) => t.split("|").map((part, i, all) => words(XS[j] ?? 0, top + 11.5 * i - (all.length > 1 ? 5.75 : 0), part, k === 0 ? "B 10" : "F 10")));
    });
    const m = await made([[words(72, 80, PROSE), words(72, 105, "The slips and what we found on them:"), ...drawn, words(72, 290, PROSE)]]);
    expect(m.tables).toEqual([rows.map((r) => r.map((t) => t.replace("|", "")))]);
    expect(m.beside).toEqual([PROSE, "The slips and what we found on them:", PROSE]);
    expect(m.text).not.toContain("Not sure");
  }, MS);

  it("names a cell whose last letter its column may have cut from its word", async () => {
    const xs = [72, 120, 165, 210];
    const rows = [
      ["Pump", "Versio", "Stock", "Weight"],
      ["Bilge", "1.9", "00412", "3.50"],
      ["Deck", "1.10", "00413", "12.00"],
      ["Hand", "2.0", "01977", "1.75"],
    ];
    const drawn = [...rows.flatMap((r, k) => lineAt(xs, 130 + (k === 0 ? 0 : 12) + 18 * k, r, k === 0 ? "B 10" : "F 10")), words(xs[1] ?? 0, 142, "n", "B 10")];
    const m = await made([[words(72, 80, PROSE), ...drawn]]);
    expect(m.tables.map((t) => t.slice(1))).toEqual([rows.slice(1)]);
    expect(m.text).toContain('Not sure of 1 cell of its tables, so look at it beside the PDF:\n  the table on page 1, row 1: "Versio n" may end in one word that its cell was too narrow for');
  }, MS);
});

describe("the heading row a table prints on each page", () => {
  it("is the table's and no running head, though its table stands under other words on its first page", async () => {
    const xs = [72, 100, 142, 172, 212];
    const head = ["Tag", "Day", "Trips", "Weight|(t)", "Paid"];
    const rows = Array.from({ length: 60 }, (_, k) => [`${101 + k}`, `${(k % 18) + 10} May|2031`, `${11 + (k % 9)}`, `${3 + (k % 5)}.${10 + (k % 80)}`, `${400 + 7 * k}.00`]);
    const set = (down: number, cells: readonly string[], face: string): string[] =>
      cells.flatMap((t, j) => t.split("|").map((part, i, all) => words(xs[j] ?? 0, down + 11.5 * i - (all.length > 1 ? 5.75 : 0), part, face)));
    const page = (from: number, to: number, top: number): string[] => [...set(top, head, "B 10"), ...rows.slice(from, to).flatMap((r, k) => set(top + 28 * (k + 1), r, "F 10"))];
    const m = await made([[words(72, 60, PROSE), words(72, 73, "The loads are listed by day."), ...page(0, 18, 110)], page(18, 39, 60), page(39, 60, 60)]);
    expect(m.tables).toEqual([[head, ...rows].map((r) => r.map((t) => t.replace("|", " ")))]);
    expect(m.text).not.toContain("running head");
  }, MS);
});
