// The headings of tables a batch types over, on the book its line operations left: each column takes its new name in the
// table's part, and every formula that named it is spelled as it is named now (core/refs/parts/headings.ts).
import type { RefusalReason, SheetReceiptNote } from "@agentic-office/contracts";
import type { CellAt, OpId, PartName } from "@agentic-office/types";
import { rewriteAll } from "../../core/refs/holders.ts";
import { headingOf, tableReaders } from "../../core/refs/parts/headings.ts";
import { cellThrough } from "../../core/refs/plan.ts";
import { written } from "../../core/refs/step.ts";
import type { ColumnRename, HolderChange } from "../../core/refs/types.ts";
import { addressAt, sheetOf, type CellWrite } from "../../core/sheet-ops/context.ts";
import { headedBy } from "../../core/sheet-ops/guards.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";
import type { TableModel, WorkbookModel } from "../../core/sml/index.ts";
import { cellKey } from "./batch-cells.ts";

type Renamed = Extract<SheetReceiptNote, { note: "heading_renamed" }>;
export interface HeadingPhase {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  /** The formula cells spelled anew, each with the op that typed the heading. */
  readonly spelled: readonly { readonly op: OpId; readonly at: CellAt }[];
  /** The formulas that named a column before there was one of that name. */
  readonly seeds: readonly CellAt[];
}
type Failed = { readonly reason: RefusalReason; readonly index: number };

interface Reworded {
  readonly table: TableModel;
  readonly op: OpId;
  readonly names: Map<string, string>;
  readonly columns: Renamed["columns"][number][];
}

const fold = (s: string): string => s.toLowerCase();

/** The tables whose headings the batch's writes change, with each column's new name by the one it had, folded. */
function rewordedIn(draft: SheetDraft, writes: readonly CellWrite[]): Reworded[] {
  const out = new Map<TableModel, Reworded>();
  for (const w of writes) {
    const sheet = w.content?.kind === "text" ? sheetOf(draft.model, w.at.sheet) : undefined;
    const table = sheet === undefined ? undefined : headedBy(sheet, w.at);
    if (table === undefined || w.content?.kind !== "text") continue;
    const from = headingOf(table.columns[w.at.col - table.range.left]?.name ?? "");
    if (from === w.content.s) continue;
    const r = out.get(table) ?? { table, op: w.op, names: new Map<string, string>(), columns: [] };
    r.names.set(fold(from), w.content.s);
    r.columns.push({ at: addressAt(draft.model, w.at), from, to: w.content.s });
    out.set(table, r);
  }
  return [...out.values()];
}

/** The formula cells whose text the rename changed. */
function spelledAnew(before: WorkbookModel, after: WorkbookModel): CellAt[] {
  return after.sheets.flatMap((s) => {
    const was = sheetOf(before, s.key);
    return [...s.cells.rowNumbers()].flatMap((row) =>
      s.cells.row(row).flatMap((c) => {
        const same = c.formula === null || was?.cells.get(c.at.row, c.at.col)?.formula?.stored === c.formula.stored;
        return same ? [] : [c.at];
      }),
    );
  });
}

export function headingPhase(
  draft: SheetDraft,
  start: SheetDraft,
  writes: readonly CellWrite[],
  changes: readonly HolderChange[],
  first: OpId,
  notes: SheetReceiptNote[],
): HeadingPhase | Failed {
  let out: HeadingPhase = { book: start, parts: [], spelled: [], seeds: [] };
  const all = rewordedIn(draft, writes);
  if (all.length === 0) return out;
  const keep = new Set(
    writes.flatMap((w) => {
      const at = w.content?.kind === "formula" ? cellThrough(w.at, changes) : null;
      return at === null ? [] : [cellKey(at)];
    }),
  );
  for (const { table, op, names, columns } of all) {
    const index = op - first;
    const c: ColumnRename = { kind: "rename_columns", op, index, sheet: table.range.sheet, table: table.name, names, keep };
    const added = new Set([...names.values()].map(fold).filter((n) => !names.has(n)));
    const seeds = tableReaders(out.book.model, table.name, (n) => added.has(fold(n)));
    const rw = rewriteAll(out.book, c);
    if ("refused" in rw) return { reason: rw.refused, index };
    const next = written(out.book, rw.edits, "headings");
    if ("code" in next) return { reason: next, index };
    const spelled = spelledAnew(out.book.model, next.model);
    const at = spelled[0];
    const reads = at === undefined ? {} : { first: addressAt(next.model, at) };
    notes.push({ note: "heading_renamed", table: table.name, columns, formulas: spelled.length, ...reads });
    out = {
      book: next,
      parts: [...out.parts, ...rw.edits.map((e) => e.part)],
      spelled: [...out.spelled, ...spelled.map((s) => ({ op, at: s }))],
      seeds: [...out.seeds, ...seeds],
    };
  }
  return out;
}
