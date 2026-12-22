// The found tables as the sheets of a workbook: each cell's words read with its column's (column.ts), its heading rows
// kept as words, its look as printed, and what a reader has to be told of a cell, by its place.
import type { PageModel } from "../../core/pdf/read/index.ts";
import { sheetNames } from "../../workbook/names.ts";
import type { CellAlign } from "../word-from-pdf/types.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { habitsFrom, habitsOf, readColumn, type CellValue, type Habits, type Value } from "./column.ts";
import { dayOf } from "./day.ts";
import { figureOf } from "./figure.ts";
import type { FoundTable } from "./found.ts";
import { isBold, textOf, type FaceOf } from "./look.ts";
import { headOf } from "./over.ts";
import type { PrintedWord, RawCell } from "./raw.ts";
import { standOf, wordsStand, type Stand } from "./stand.ts";

export interface BookCell {
  /** From 0. */
  readonly row: number;
  readonly col: number;
  readonly rows: number;
  readonly cols: number;
  /** Its words as printed, with no footnote mark. */
  readonly words: string;
  readonly value: Value;
  readonly bold: boolean;
  readonly align: CellAlign;
  /** Steps in from its column's left: a label's in its outline, and one off a column set right beside it. */
  readonly indent: number;
}

/** Something to be said of a cell. */
export interface AtCell {
  readonly row: number;
  readonly col: number;
  readonly words: string;
  readonly said: string;
}

export interface BookSheet {
  /** As Excel takes it. */
  readonly name: string;
  /** The caption or heading it is from; "" for none. */
  readonly title: string;
  readonly page: number;
  readonly last: number;
  readonly rows: number;
  readonly cols: number;
  /** How many of its first rows are headings. */
  readonly head: number;
  readonly cells: readonly BookCell[];
  readonly doubts: readonly AtCell[];
  /** Footnote marks taken off figures and dates; `said` is the mark. */
  readonly marks: readonly AtCell[];
}

/** Longest sheet name Excel takes. */
const LONGEST = 31;

/** A caption as a sheet's name: "Table 1. Frost nights" as "Table 1 Frost nights", cut after a whole word that ends it well. */
function shortName(title: string, longest: number): string {
  const plain = title
    .replace(/[\\/?*[\]:]/gu, " ")
    .replace(/^(\p{L}+\s+[\dA-Z]+(?:[.-]\d+)*)\s*[.\u2013\u2014-]\s+/u, "$1 ")
    .replace(/\s+/gu, " ")
    .trim();
  if (plain.length <= longest) return plain.replace(/[.,;]$/u, "");
  const cut = plain.slice(0, longest + 1).replace(/\s+\S*$/u, "");
  const whole = cut.length > longest ? plain.slice(0, longest) : cut;
  return whole.replace(/(?:\s+(?:a|an|and|at|by|for|from|in|of|on|or|per|the|to|with)|[\s.,;(\u2013\u2014-])+$/iu, "");
}

interface Read {
  readonly cell: RawCell;
  readonly text: string;
  readonly mark: string | null;
  readonly cut: boolean;
  readonly head: boolean;
}

const spanOf = (words: readonly PrintedWord[]): Span => ({ x0: Math.min(...words.map((w) => w.x0)), x1: Math.max(...words.map((w) => w.x1)) });

/** How a table's columns stand, by the words of their cells of one column. */
function columnsStand(t: FoundTable, read: readonly Read[]): Stand[] {
  return Array.from({ length: t.cols }, (_, j) => {
    const own = read.filter((r) => r.cell.col === j && r.cell.cols === 1);
    const spans = (of: readonly Read[]): Span[] => of.map((r) => spanOf(r.cell.words));
    const body = own.filter((r) => !r.head);
    const figures = body.every((r) => figureOf(r.text) !== null || dayOf(r.text) !== null);
    return standOf(spans(body), spans(own.filter((r) => r.head)), figures);
  });
}

/** How each column stands on its sheet: most of its cells figures or dates, right as a workbook's stand unless printed centred. */
function onSheet(stand: readonly Stand[], values: ReadonlyMap<Read, CellValue>): { readonly align: CellAlign; readonly figures: boolean }[] {
  return stand.map(({ align }, j) => {
    const own = [...values].filter(([r]) => r.cell.col === j && r.cell.cols === 1);
    const figures = 2 * own.filter(([, v]) => v.value.k !== "words").length > own.length;
    return { align: figures && align === "left" ? "right" : align, figures };
  });
}

/** The cells of a table with their words read, before the file's other tables say how its figures are written. */
function wordsRead(t: FoundTable, pages: readonly PageModel[], face: FaceOf): { head: number; read: Read[] } {
  const head = headOf(t, pages, face);
  const read = t.cells
    .filter((c) => c.words.length > 0)
    .map((cell): Read => ({ cell, ...textOf(cell.words, face), head: cell.row < head }))
    .sort((a, b) => a.cell.row - b.cell.row || a.cell.col - b.cell.col);
  return { head, read };
}

function sheetOf(t: FoundTable, name: string, { head, read }: ReturnType<typeof wordsRead>, file: Habits, commas: boolean, face: FaceOf): BookSheet {
  const stand = columnsStand(t, read);
  const own = habitsFrom([habitsOf(read.flatMap((r) => (r.head ? [] : [r.text]))), file]);
  const values = new Map<Read, CellValue>();
  for (let j = 0; j < t.cols; j++) {
    const column = read.filter((r) => !r.head && r.cell.col === j && r.cell.cols === 1);
    const right = stand[j]?.align === "right";
    readColumn(column.map((r) => ({ text: r.text, right })), own, commas).forEach((v, k) => values.set(column[k] as Read, v));
  }
  for (const r of read.filter((x) => !x.head && x.cell.cols > 1)) {
    const [v] = readColumn([{ text: r.text, right: false }], own, commas);
    if (v !== undefined) values.set(r, v);
  }
  const columns = onSheet(stand, values);
  const standAt = (r: Read): { readonly align: CellAlign; readonly steps: number } => {
    const [column, printed] = [columns[r.cell.col], stand[r.cell.col]];
    if (r.cell.cols > 1) return { align: r.head ? "centre" : (values.get(r)?.value.k ?? "words") === "words" ? "left" : "right", steps: 0 };
    if (column === undefined || printed === undefined) return { align: "left", steps: 0 };
    return r.head || column.figures || !Number.isFinite(printed.box.x0) ? { align: column.align, steps: 0 } : wordsStand(spanOf(r.cell.words), printed);
  };
  const at = (r: Read, said: string): AtCell => ({ row: r.cell.row, col: r.cell.col, words: r.text, said });
  const of = (row: number, col: number): Read | undefined => read.find((r) => r.cell.row === row && r.cell.col === col);
  return {
    name,
    title: t.name,
    page: t.page,
    last: t.last,
    rows: t.rows,
    cols: t.cols,
    head,
    cells: read.map((r): BookCell => {
      const { row, col, rows, cols } = r.cell;
      const value = values.get(r)?.value ?? { k: "words" as const, text: r.text };
      const { align, steps } = standAt(r);
      const off = value.k === "words" && align === "left" && columns[col - 1]?.align === "right" ? 1 : 0;
      return { row, col, rows, cols, words: r.text, value, bold: isBold(r.cell.words, face), align, indent: steps + off };
    }),
    doubts: [
      ...read.flatMap((r) => {
        const why = values.get(r)?.doubt ?? (r.cut ? `"${r.text}" may end in one word that its cell was too narrow for` : null);
        return why === null ? [] : [at(r, why)];
      }),
      ...t.doubts.flatMap((d) => {
        const r = of(d.row, d.col);
        return r === undefined ? [] : [at(r, d.why)];
      }),
    ].sort((a, b) => a.row - b.row || a.col - b.col),
    marks: read.flatMap((r) => (r.mark === null ? [] : [at(r, r.mark)])),
  };
}

/** Each table's name as its sheet's, those of one name numbered. */
function namesOf(tables: readonly FoundTable[]): string[] {
  const names = tables.map((t, k) => shortName(t.name, LONGEST) || `Table ${k + 1}`);
  return names.map((name, k) => {
    const same = names.filter((n) => n === name).length;
    const nth = names.slice(0, k + 1).filter((n) => n === name).length;
    return same === 1 ? name : `${shortName(tables[k]?.name ?? "", LONGEST - 4) || name} (${nth})`;
  });
}

/** The tables as sheets, in the pages' order; `commas`: the file's language writes a comma before a fraction. */
export function sheetsOf(tables: readonly FoundTable[], pages: readonly PageModel[], face: FaceOf, commas: boolean): BookSheet[] {
  const read = tables.map((t) => wordsRead(t, pages, face));
  const names = sheetNames(namesOf(tables));
  const file = habitsFrom([habitsOf(read.flatMap((r) => r.read.flatMap((c) => (c.head ? [] : [c.text])))), { point: null, dayFirst: null }]);
  return tables.map((t, k) => sheetOf(t, names[k] ?? "", read[k] ?? { head: 0, read: [] }, file, commas, face));
}
