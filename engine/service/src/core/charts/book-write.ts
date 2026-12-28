// A chart's own workbook written through the workbook core: each cell a chart reads given its new text or number by
// core/sheet-write's cell writer and string table, the strings no cell reads any more blanked as a turn's end
// blanks them, and the package saved again. A cell that holds a formula is not overwritten, or, where the caller has it
// so, takes the number in its place unless that is what it shows already. Formulas that stay are counted again when Excel
// opens the workbook.
import type { ChartKeptWhy } from "@agentic-office/contracts";
import { formatA1, type XfIndex } from "@agentic-office/types";
import { calcFlagEdit } from "../calc/splice.ts";
import { replaceParts, savePackage, withoutParts, type PartEdit } from "../opc/index.ts";
import { readWorkbook, type WorkbookModel } from "../sml/index.ts";
import {
  blankOrphanStrings,
  chainDrop,
  StringTable,
  writeCells,
  type CellChange,
} from "../sheet-write/index.ts";
import { headCells, tableEdits, type BlockMove } from "./book-tables.ts";
import type { EmbeddedBook } from "./data.ts";
import { cellPoint, refCells } from "./data.ts";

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
  | { readonly ok: false; readonly kept: ChartKeptWhy; readonly why: string };

const no = (why: string, kept: ChartKeptWhy = "workbook"): BookWritten => ({ ok: false, kept, why });

const counts = (book: WorkbookModel): boolean =>
  book.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null)));

/**
 * The workbook's bytes with every cell written, the last write of a cell winning, and its tables following. `over`: a
 * formula gives way to a number it does not show.
 */
export function writtenBook(
  book: EmbeddedBook,
  cells: readonly BookCell[],
  moves: readonly BlockMove[] = [],
  over = false,
): BookWritten {
  const changes = new Map<string, CellChange>();
  const given = new Map<string, string | number | null>();
  for (const c of cells) {
    const r = refCells(book.model, c.ref);
    const at = r?.cells[c.index];
    if (r === null || at === undefined)
      return no(`${c.ref} names no cell ${c.index + 1} of its workbook`);
    const had = r.sheet.cells.get(at.row, at.col);
    const empty = c.value === null || c.value === "";
    if (had?.formula != null && !over)
      return no(
        `${formatA1({ top: at.row, left: at.col, bottom: at.row, right: at.col }, r.sheet.name)} holds a formula`,
        "formula",
      );
    const key = `${r.sheet.key}|${at.row}|${at.col}`;
    if (had?.formula != null && cellPoint(had) === c.value) {
      changes.delete(key);
      continue;
    }
    given.set(`${r.sheet.name}|${at.row}|${at.col}`, c.value);
    if (empty && had === undefined) {
      changes.delete(key);
      continue;
    }
    changes.set(key, {
      at: { sheet: r.sheet.key, row: at.row, col: at.col },
      ...(had === undefined && c.xf !== undefined ? { xf: c.xf as XfIndex } : {}),
      content:
        c.value === null || c.value === ""
          ? { kind: "empty" }
          : typeof c.value === "number"
            ? { kind: "number", n: c.value }
            : { kind: "text", s: c.value },
    });
  }
  const heads = headCells(book.model, given, moves);
  if (typeof heads === "string") return no(heads, "names");
  for (const { sheet, row, col, name } of heads) {
    given.set(`${sheet.name}|${row}|${col}`, name);
    changes.set(`${sheet.key}|${row}|${col}`, { at: { sheet: sheet.key, row, col }, content: { kind: "text", s: name } });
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
  const chain = chainDrop(first.doc, book.model, reread.model);
  const flag = counts(reread.model) && !reread.model.calc.fullCalcOnLoad ? calcFlagEdit(first.doc, true) : null;
  const second = replaceParts(first.doc, [...(blank === null ? [] : [blank]), ...(chain?.edits ?? []), ...(flag === null ? [] : [flag])]);
  const last = second.ok && chain !== null ? withoutParts(second.doc, [chain.part]) : second;
  if (!last.ok) return no(`its workbook does not save: ${last.refusal.detail}`);
  return { ok: true, bytes: savePackage(last.doc) };
}
