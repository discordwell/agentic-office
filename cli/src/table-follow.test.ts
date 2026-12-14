// A table the file has keeps its cells' look through any edit: a column it keeps keeps its cells' alignment, borders
// and vertical alignment when the table is reshaped or moved, and a new column takes the alignment the table already
// gives the same kind of cell, figures or words. A new table like the one above takes that table's alignment of each
// kind, and right-aligns figures only where that table has no column of figures.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** A cell of `text`, aligned `jc` when given, with `tcPr` after its width. */
const cell = (text: string, jc?: string, tcPr = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tcPr}</w:tcPr><w:p>${jc === undefined ? "" : `<w:pPr><w:jc w:val="${jc}"/></w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** A table of these rows, its first a header row; `jc` aligns the cells of these columns, `tcPr` each row's cells. */
const table = (
  rows: readonly (readonly string[])[],
  jc: ReadonlyMap<number, string> = new Map(),
  tcPr: (row: number) => string = () => "",
): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(rows[0]?.length ?? 0)}</w:tblGrid>${rows
    .map(
      (r, i) =>
        `<w:tr>${i === 0 ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${r.map((t, k) => cell(t, jc.get(k), tcPr(i))).join("")}</w:tr>`,
    )
    .join("")}</w:tbl>`;

/** The file's tables: each a list of rows, each row its cells' markup. */
const tablesOf = (file: string): string[][][] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((t) =>
    [...t[0].matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) =>
      [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) => c[0]),
    ),
  );
/** Each cell's alignment, row by row: its w:jc value, "-" for none. */
const alignIn = (rows: readonly (readonly string[])[]): string[][] =>
  rows.map((r) => r.map((c) => /<w:jc w:val="([a-z]+)"\/>/u.exec(c)?.[1] ?? "-"));

async function saved(file: string, edit: (lines: string[]) => string[]): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
}

/** A row line of the body with a cell added at its end: the row with a cell that ends in `words`, after any [ ]. */
const plusCell = (words: string, added: string) => (lines: string[]) =>
  lines.map((l) => (l.includes(` ${words} |`) ? `${l.trimEnd()} ${added} |` : l));
const chain =
  (...edits: ((lines: string[]) => string[])[]) =>
  (lines: string[]): string[] =>
    edits.reduce((ls, e) => e(ls), lines);
/** The ledger's rows before its Total row get "Pegs" inserted. */
const pegs = (cells: string) => (lines: string[]) => {
  const at = lines.findIndex((l) => l.includes("| Total |"));
  return [...lines.slice(0, at), cells, ...lines.slice(at)];
};

const LEDGER = [
  ["Item", "Count", "Note"],
  ["Rope", "1,200", "Spare"],
  ["Tarp", "35", "Torn"],
  ["Total", "1,235", ""],
];
const PRICES = chain(
  plusCell("Note", "Price"),
  plusCell("Spare", "£12.00"),
  plusCell("Torn", "£30.00"),
  plusCell("1,235", "£42.00"),
);

describe("a table the file has", () => {
  it("reshaped by an edit, keeps each kept column's alignment, and a new column of figures takes the table's", async () => {
    const file = wordFile(
      "Stock.docx",
      [para("Stock."), table(LEDGER, new Map([[2, "center"]])), para("End.")].join(""),
    );
    await saved(file, chain(PRICES, pegs("| Pegs | 40 | Bag | £4.00 |")));
    const [rows = []] = tablesOf(file);
    expect(rows.length).toBe(5);
    expect(alignIn(rows)).toEqual(Array.from({ length: 5 }, () => ["-", "-", "center", "-"]));
  });

  it("reshaped by an edit, keeps each cell's borders and vertical alignment, row by row", async () => {
    const top =
      '<w:tcBorders><w:top w:val="double" w:sz="4" w:space="0" w:color="auto"/></w:tcBorders>';
    const middle = '<w:vAlign w:val="center"/>';
    const file = wordFile(
      "Stock.docx",
      [
        para("Stock."),
        table(LEDGER, new Map(), (i) => `${i === 3 ? top : ""}${middle}`),
        para("End."),
      ].join(""),
    );
    await saved(file, chain(PRICES, pegs("| Pegs | 40 | Bag | £4.00 |")));
    const [rows = []] = tablesOf(file);
    const words = (c: string): string => /<w:t[^>]*>([^<]*)<\/w:t>/u.exec(c)?.[1] ?? "";
    expect({
      ruled: rows.map((r) => r.every((c) => c.includes('<w:top w:val="double"'))),
      middle: rows.every((r) => r.every((c) => c.includes(middle))),
      firsts: rows.map((r) => words(r[0] ?? "")),
    }).toEqual({
      ruled: [false, false, false, false, true],
      middle: true,
      firsts: ["Item", "Rope", "Tarp", "Pegs", "Total"],
    });
  });

  it("moved, keeps each cell's borders and vertical alignment", async () => {
    const own =
      '<w:tcBorders><w:bottom w:val="single" w:sz="12" w:space="0" w:color="auto"/></w:tcBorders><w:vAlign w:val="bottom"/>';
    const file = wordFile(
      "Stock.docx",
      [
        para("Stock."),
        table(LEDGER, new Map(), () => own),
        ...[1, 2, 3, 4, 5, 6].map((k) => para(`Note ${k}.`)),
        para("End."),
      ].join(""),
    );
    await saved(file, (lines) => {
      const moved = lines.filter((l) => l.includes("⟦table") || /^\{[0-9a-z]{6}\} \|/u.test(l));
      const rest = lines.filter((l) => !moved.includes(l));
      const at = rest.findIndex((l) => l.includes("Note 6."));
      return [...rest.slice(0, at + 1), ...moved, ...rest.slice(at + 1)];
    });
    const xml = mainXml(file);
    expect(xml.indexOf("Note 6.")).toBeLessThan(xml.indexOf("<w:tbl>"));
    const [rows = []] = tablesOf(file);
    expect(rows.flat().filter((c) => c.includes(own)).length).toBe(12);
  });

  it("with a column added, gives it the alignment the table gives cells of its kind", async () => {
    const file = wordFile(
      "Stock.docx",
      [
        para("Stock."),
        table(
          LEDGER,
          new Map([
            [1, "right"],
            [2, "center"],
          ]),
        ),
        para("End."),
      ].join(""),
    );
    await saved(file, PRICES);
    const [rows = []] = tablesOf(file);
    expect(alignIn(rows)).toEqual(
      Array.from({ length: 4 }, () => ["-", "right", "center", "right"]),
    );
  });
});

describe("a new table like the one above", () => {
  it("right-aligns its figures where the table above has no column of figures", async () => {
    const file = wordFile(
      "Rota.docx",
      [
        para("Who is on."),
        table([
          ["Day", "Lead"],
          ["Monday", "Talia"],
        ]),
        para("Where."),
        para("End."),
      ].join(""),
    );
    await saved(file, inserted("Where.", "| Room | Seats |", "| Hall | 120 |", "| Annex | 40 |"));
    const [, rows = []] = tablesOf(file);
    expect(alignIn(rows)).toEqual(Array.from({ length: 3 }, () => ["-", "right"]));
  });
});
