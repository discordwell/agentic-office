// Word files whose table cells hold tables, as a tool other than Word writes them: a w:tbl inside a w:tc, each cell
// with its width, the cell's last element a paragraph. The made-up document is a rota of two allotment plots.
import { readFileSync } from "node:fs";
import { mainXml, wordFile } from "./word.ts";

const run = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
/** A paragraph of these words; "" an empty one. */
export const para = (s: string): string => (s === "" ? "<w:p/>" : `<w:p>${run(s)}</w:p>`);
const cell = (inner: string, w: number): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;

/** A table in Table Grid whose cells hold these blocks, each `w` wide. */
export function table(rows: readonly (readonly string[])[], w: number): string {
  const cols = `<w:gridCol w:w="${w}"/>`.repeat(rows[0]?.length ?? 0);
  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${cols}</w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map((c) => cell(c, w)).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
}

/** A small table of words, to go in a cell. */
export const small = (rows: readonly (readonly string[])[]): string =>
  table(
    rows.map((r) => r.map(para)),
    1400,
  );

export const PLOT_A: string = small([
  ["Day", "Task", "Hours"],
  ["Tuesday", "Beds", "9 to 12"],
  ["Saturday", "Paths", "2 to 4"],
]);
export const PLOT_B: string = small([
  ["Day", "Task", "Hours"],
  ["Wednesday", "Compost", "8 to 10"],
  ["Sunday", "Seeds", "1 to 3"],
]);

/** The rota: a line, a table whose cells hold these blocks row by row, and a line after it. */
export const rota = (name: string, rows: readonly (readonly string[])[]): string =>
  wordFile(
    name,
    [
      para("Each plot keeps its own days."),
      table(rows, 4500),
      para("The gate code changes in May."),
    ].join(""),
  );

/** Both plots' tables in the second row, each before its cell's paragraph. */
export const ROTA: readonly (readonly string[])[] = [
  [para("Plot A"), para("Plot B")],
  [PLOT_A + para("Gloves are in the shed."), PLOT_B + para("Ask before you water.")],
];

/** Each table of the body inside a cell (`at` 2) or inside a cell of one (3), as its XML. */
export function nestedTables(file: string, at = 2): string[] {
  const xml = mainXml(file);
  const out: string[] = [];
  let depth = 0;
  let start = 0;
  for (const m of xml.matchAll(/<(\/?)w:tbl(?=[ >])[^>]*>/gu)) {
    if (m[1] === "") {
      depth++;
      if (depth === at) start = m.index;
    } else {
      if (depth === at) out.push(xml.slice(start, m.index + m[0].length));
      depth--;
    }
  }
  return out;
}

/** The file's bytes, to compare after a save. */
export const bytesOf = (file: string): Buffer => readFileSync(file);
