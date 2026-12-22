// What Excel stops at or repairs in a workbook's cells and tables: a number cell that holds a word, a type of cell there
// is none of, a row or a column past the sheet's last, a text longer than a cell holds, a table with another number of
// columns than its range, or with no row under its heading.
import { formatA1 } from "@agentic-office/types";
import { partXml } from "../../core/index.ts";
import type { SheetModel, TableModel } from "../../core/sml/index.ts";
import type { BookRead } from "./book-things.ts";

/** The most characters a cell holds, and the last row and column of a sheet (Excel's specifications and limits). */
const LETTERS = 32_767;
const [LAST_ROW, LAST_COL] = [1_048_576, 16_384];

/** A value that does not begin as a number does. */
const WORD = /<v>(?!\s*[-+]?\.?\d)([^<]+)<\/v>/gu;
/** The types a cell may have (ECMA-376 Part 1, 18.18.11). */
const UNKNOWN = /<c\b[^>]*?\st="(?!(?:b|d|e|inlineStr|n|s|str)")([^"]*)"/gu;
const place = (tag: string): string => /\sr="([A-Z]+\d+)"/u.exec(tag)?.[1] ?? "a cell";

/** Faults a sheet gives by name; past this many the rest are counted. */
const NAMED = 3;
const some = (cells: readonly string[]): string => `${cells.slice(0, NAMED).join(", ")}${cells.length > NAMED ? ` and ${cells.length - NAMED} more` : ""}`;

function values(text: string): string[] {
  const words = [...text.matchAll(WORD)].flatMap((m) => {
    const tag = text.slice(text.lastIndexOf("<c ", m.index), m.index);
    const type = /^<c\b[^>]*?\st="([^"]*)"/u.exec(tag)?.[1] ?? "n";
    return type === "n" ? [{ at: place(tag), word: m[1] ?? "" }] : [];
  });
  const types = [...text.matchAll(UNKNOWN)].map((m) => ({ at: place(m[0]), type: m[1] ?? "" }));
  const [word, type] = [words[0], types[0]];
  return [
    ...(word === undefined ? [] : [`${some(words.map((w) => w.at))} ${words.length === 1 ? "is a number cell and holds" : "are number cells and hold words, the first"} "${word.word.slice(0, 40)}"`]),
    ...(type === undefined ? [] : [`${some(types.map((x) => x.at))} ${types.length === 1 ? "has" : "have"} the type "${type.type}", which no cell has`]),
  ];
}

function long(s: SheetModel): string[] {
  const cells = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => c.input.kind === "text" && c.input.s.length > LETTERS).map((c) => formatA1({ top: r, bottom: r, left: c.at.col, right: c.at.col }, null)));
  return cells.length === 0 ? [] : [`${some(cells)} ${cells.length === 1 ? "holds a text" : "hold texts"} of more than ${LETTERS} characters, the most a cell holds`];
}

const past = (s: SheetModel): string[] => (s.used === null || (s.used.bottom <= LAST_ROW && s.used.right <= LAST_COL) ? [] : [`it has cells past row ${LAST_ROW} or column XFD, the last a sheet has`]);

function table(s: SheetModel, t: TableModel): string[] {
  const { top, bottom, left, right } = t.range;
  const wide = right - left + 1;
  const range = formatA1(t.range, null);
  return [
    ...(t.columns.length === wide ? [] : [`the table ${t.name} on ${range} of sheet "${s.name}" is ${wide} ${wide === 1 ? "column" : "columns"} wide and names ${t.columns.length}`]),
    ...(bottom - top >= (t.header ? 1 : 0) + (t.totals ? 1 : 0) ? [] : [`the table ${t.name} on ${range} of sheet "${s.name}" has no row under its heading`]),
  ];
}

export function bookStops({ doc, model }: BookRead): string[] {
  return model.sheets.flatMap((s) => {
    const read = s.part === null || s.kind !== "worksheet" ? undefined : partXml(doc, s.part);
    const own = read?.ok === true ? [...values(read.xml.text), ...long(s), ...past(s)].map((f) => `${s.part ?? ""}: ${f}`) : [];
    return [...own, ...s.tables.flatMap((t) => table(s, t))];
  });
}
