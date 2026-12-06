// A chart's own workbook written through the workbook core: each cell a chart reads given its new text or number by
// core/sheet-write's cell writer and string table, the strings no cell reads any more blanked as a turn's end
// blanks them, and the package saved again. A cell that holds a formula is not overwritten.
import { formatA1, type XfIndex } from "@agentic-office/types";
import { replaceParts, savePackage, type PartEdit } from "../opc/index.ts";
import { readWorkbook } from "../sml/index.ts";
import {
  blankOrphanStrings,
  StringTable,
  writeCells,
  type CellChange,
} from "../sheet-write/index.ts";
import { tableEdits, type BlockMove } from "./book-tables.ts";
import type { EmbeddedBook } from "./data.ts";
import { refCells } from "./data.ts";

/** One cell of a chart's reference: its point `index` in `ref`, and what it holds now. */
export interface BookCell {
  readonly ref: string;
  readonly index: number;
  readonly value: string | number | null;
  /** The style a new cell takes; an existing cell keeps its own. */
  readonly xf?: number;
}

export type BookWritten =
  | { readonly ok: true; readonly bytes: Uint8Array }
  | { readonly ok: false; readonly why: string };

const no = (why: string): BookWritten => ({ ok: false, why });

/** The workbook's bytes with every cell written, the last write of a cell winning, and its tables following. */
export function writtenBook(
  book: EmbeddedBook,
  cells: readonly BookCell[],
  moves: readonly BlockMove[] = [],
): BookWritten {
  const changes = new Map<string, CellChange>();
  const given = new Map<string, string | number | null>();
  for (const c of cells) {
    const r = refCells(book.model, c.ref);
    const at = r?.cells[c.index];
    if (r === null || at === undefined)
      return no(`${c.ref} names no cell ${c.index + 1} of its workbook`);
    const had = r.sheet.cells.get(at.row, at.col);
    if (c.value === null && had === undefined) continue;
    if (had?.formula != null)
      return no(
        `${formatA1({ top: at.row, left: at.col, bottom: at.row, right: at.col }, r.sheet.name)} holds a formula`,
      );
    given.set(`${r.sheet.name}|${at.row}|${at.col}`, c.value);
    changes.set(`${r.sheet.key}|${at.row}|${at.col}`, {
      at: { sheet: r.sheet.key, row: at.row, col: at.col },
      ...(had === undefined && c.xf !== undefined ? { xf: c.xf as XfIndex } : {}),
      content:
        c.value === null
          ? { kind: "empty" }
          : typeof c.value === "number"
            ? { kind: "number", n: c.value }
            : { kind: "text", s: c.value },
    });
  }
  const strings = new StringTable(book.doc, book.model);
  const edits: PartEdit[] = writeCells(book.doc, book.model, [...changes.values()], strings);
  const table = strings.edit();
  if (table !== null) edits.push(table);
  const tables = tableEdits(book.doc, book.model, given, moves);
  if (typeof tables === "string") return no(tables);
  edits.push(...tables);
  const first = replaceParts(book.doc, edits);
  if (!first.ok) return no(`its workbook does not save: ${first.refusal.detail}`);
  const reread = readWorkbook(first.doc);
  if (!reread.ok) return no(`its workbook does not read back: ${reread.refusal.detail}`);
  const blank = blankOrphanStrings(book, { doc: first.doc, model: reread.model });
  const second = blank === null ? first : replaceParts(first.doc, [blank]);
  if (!second.ok) return no(`its workbook does not save: ${second.refusal.detail}`);
  return { ok: true, bytes: savePackage(second.doc) };
}
