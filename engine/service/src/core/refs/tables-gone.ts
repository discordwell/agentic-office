// What a delete takes of the tables on its sheet, before the lines go. A table whose every line goes is taken off the
// sheet, its part with it, where no formula beside it names it, and in a delete that may break references wherever: every
// formula that names a column, a totals row or a whole table that goes has #REF! in its place then, as Excel leaves it. A table that would keep some of its rows and lose its
// headings, or keep these alone, stands as it is, and the delete is refused for it (parts/tables.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { PartPlan } from "../deck-write/parts.ts";
import type { PartEdit } from "../opc/index.ts";
import { relationshipsOf } from "../opc/index.ts";
import { relId } from "../sml/xml.ts";
import { readWorkbook, type SheetModel, type TableModel } from "../sml/index.ts";
import { rewriteAll } from "./holders.ts";
import { tokenizeFormula } from "../formula/index.ts";
import { withHeadings } from "./parts/headings.ts";
import { deletedNames, formulaSites } from "./parts/table-columns.ts";
import { wouldBreak } from "./refusals.ts";
import { attrSplice, childNamed, childrenNamed, removal } from "./sheet-xml.ts";
import { deletedSpan, shiftCell } from "./span.ts";
import { fault, written } from "./step.ts";
import type { BrokenRef, ColumnRename, HolderBook, HolderChange, RewrittenCell } from "./types.ts";

const fold = (s: string): string => s.toLowerCase();

/** What the delete takes of a table that formulas can name; null for nothing. */
function goneOf(x: TableModel, c: HolderChange): NonNullable<ColumnRename["gone"]> | null {
  const [first, last] = deletedSpan(c);
  const { top, bottom, left, right } = x.range;
  const [a, z] = c.axis === "row" ? [top, bottom] : [left, right];
  if (first <= a && last >= z) return "all";
  if (c.axis === "row") return x.totals && first <= bottom && last >= bottom ? (r) => r.item === "totals" : null;
  const names = deletedNames(x, c);
  return names.size === 0 ? null : (r) => [r.column, r.toColumn].some((n) => n !== null && names.has(fold(n)));
}

/** What names a table, but for its own cells and columns, which go with it. */
function namedBy(book: HolderBook, x: TableModel): BrokenRef[] {
  const all = { table: x.name, names: new Map<string, string>(), gone: "all" as const };
  return formulaSites(book.model).flatMap((s) => {
    const text = s.text.replace(/^=/u, "");
    const t = s.table === x.name ? null : tokenizeFormula(text);
    return t?.ok !== true || withHeadings(t.tokens, all) === text ? [] : [{ at: s.at, formula: `=${text}`, reads: x.name, label: s.label }];
  });
}

/** The workbook without these tables of a sheet: their cells stay for the delete to take. */
function without(book: HolderBook, sheet: SheetModel & { readonly part: PartName }, tables: readonly TableModel[]): { readonly book: HolderBook; readonly parts: readonly PartName[] } | RefusalReason {
  const plan = new PartPlan(book.doc);
  const t = plan.tokens(sheet.part);
  const list = childNamed(t, t.root, "tableParts");
  if (list === undefined) return { book, parts: [] };
  const all = childrenNamed(t, list, "tablePart");
  const rels = relationshipsOf(book.doc, sheet.part).filter((r) => tables.some((x) => x.part === r.part));
  const own = all.filter((el) => rels.some((r) => r.id === relId(t, el)));
  for (const r of rels) plan.unrelate(sheet.part, r.id);
  for (const s of own.length === all.length ? [removal(t, list)] : [...own.map((el) => removal(t, el)), attrSplice(t, list, "count", String(all.length - own.length))]) plan.splice(sheet.part, s);
  const built = plan.build();
  if (!built.ok) return fault(`tables_gone: ${built.refusal.reason}: ${built.refusal.detail}`);
  const read = readWorkbook(built.doc);
  return read.ok ? { book: { doc: built.doc, model: read.model }, parts: built.parts } : fault(`tables_gone reread: ${read.refusal.reason}: ${read.refusal.detail}`);
}

export interface TablesGone {
  readonly book: HolderBook;
  readonly edits: readonly PartEdit[];
  /** Parts changed or taken out beside those of `edits`. */
  readonly parts: readonly PartName[];
  /** The formula cells that named what goes, where the delete leaves them. */
  readonly cells: readonly RewrittenCell[];
}

export function tablesGone(book: HolderBook, c: HolderChange): TablesGone | RefusalReason {
  const none = { book, edits: [], parts: [], cells: [] };
  const sheet = book.model.sheets.find((s) => s.key === c.sheet);
  const part = sheet?.part;
  if (c.delta >= 0 || c.moves !== undefined || sheet === undefined || part == null) return none;
  const lost = sheet.tables.flatMap((x) => { const gone = goneOf(x, c); return gone === null || (c.breaks !== true && gone !== "all") ? [] : [{ x, gone }]; });
  if (lost.length === 0) return none;
  const readers = c.breaks === true ? [] : lost.flatMap(({ x }) => namedBy(book, x));
  if (readers.length > 0) return wouldBreak(c, readers);
  let now = book;
  const edits: PartEdit[] = [];
  const cells = new Map<string, RewrittenCell>();
  for (const { x, gone } of lost) {
    const rw = rewriteAll(now, { kind: "rename_columns", op: c.op, index: c.index, sheet: c.sheet, table: x.name, names: new Map(), gone, keep: new Set() });
    if ("refused" in rw) return rw.refused;
    const next = written(now, rw.edits, "tables_gone");
    if ("code" in next) return next;
    now = next;
    edits.push(...rw.edits);
    for (const cell of rw.cells) {
      const at = cell.at.sheet === c.sheet ? shiftCell(cell.at, c) : cell.at;
      // Its text is no shift of the one it had, so the effect declares it.
      if (at !== null) cells.set(`${String(cell.at.sheet)}!${at.row},${at.col}`, { ...cell, at: { ...cell.at, ...at }, grown: true, seed: true });
    }
  }
  const whole = lost.flatMap(({ x, gone }) => (gone === "all" ? [x] : []));
  const off = whole.length === 0 ? { book: now, parts: [] } : without(now, { ...sheet, part }, whole);
  return "code" in off ? off : { book: off.book, edits, parts: off.parts, cells: [...cells.values()] };
}
