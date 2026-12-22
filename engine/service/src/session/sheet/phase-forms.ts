// The number formats a batch's new formulas take from the cells they read, laid on once those cells hold their
// values and before the columns are widened for what they show. A formula written over a formula keeps the look the
// cell had, and a cell whose format the batch names keeps the one named.
import type { RefusalReason, SheetReceiptNote } from "@agentic-office/contracts";
import type { CellAt, FormatTarget, PartName, XfIndex } from "@agentic-office/types";
import type { Formed } from "../../core/charts/caches.ts";
import { replaceParts } from "../../core/opc/index.ts";
import { cellBefore } from "../../core/refs/plan.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import { isFilled } from "../../core/regions/index.ts";
import { addressAt, sheetOf } from "../../core/sheet-ops/context.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";
import { takenFormats } from "../../core/sheet-ops/taken/take.ts";
import { StringTable, StyleWriter, writeCells } from "../../core/sheet-write/index.ts";
import { readWorkbook } from "../../core/sml/index.ts";
import { cellKey } from "./batch-cells.ts";
import type { FormatAt } from "./phase-layout.ts";

export interface FormsOut {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly notes: readonly SheetReceiptNote[];
  /** The xf of each cell that took a format, by cellKey. */
  readonly xfs: ReadonlyMap<string, XfIndex>;
}

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/** The target gives its cells a number format: by its code, or with the whole look of another cell or a class. */
function namesNumber(t: FormatTarget): boolean {
  if ("props" in t) return t.props.numberFormat !== undefined;
  if ("like" in t) return t.keepNumber !== true && t.only === undefined;
  return "style" in t;
}

const covers = (t: FormatTarget, at: CellAt): boolean =>
  t.range.sheet === at.sheet &&
  at.row >= t.range.top &&
  at.row <= t.range.bottom &&
  at.col >= t.range.left &&
  at.col <= t.range.right;

/**
 * Whether a cell of `after` took a number format in the batch: one `forms` gave it, or another than it had in `before`.
 * A cell of a sheet the batch added took none: it is as the sheet it was copied from, or its chart was made over it.
 */
export function formedIn(before: SheetDraft, after: SheetDraft, changes: readonly HolderChange[], forms: FormsOut | null): Formed {
  const codeOf = (book: SheetDraft, at: CellAt): string => {
    const cell = sheetOf(book.model, at.sheet)?.cells.get(at.row, at.col);
    return (cell === undefined ? undefined : book.model.styles.xf(cell.xf)?.code) ?? "General";
  };
  return (sheet, row, col) => {
    const at = { sheet, row, col };
    if (forms?.xfs.has(cellKey(at)) === true) return true;
    const was = cellBefore(at, changes);
    return was !== null && sheetOf(before.model, was.sheet) !== undefined && codeOf(before, was) !== codeOf(after, at);
  };
}

/** `formulas`: the cells the batch wrote a formula to, where it leaves them in `book`. */
export function formsPhase(
  draft: SheetDraft,
  book: SheetDraft,
  formulas: readonly CellAt[],
  formats: readonly FormatAt[],
  changes: readonly HolderChange[],
): FormsOut | RefusalReason {
  const none: FormsOut = { book, parts: [], notes: [], xfs: new Map() };
  const named = formats.flatMap(({ op }) => op.targets.filter(namesNumber));
  const beforeOf = (at: CellAt) => {
    const was = cellBefore(at, changes);
    return was === null ? undefined : sheetOf(draft.model, was.sheet)?.cells.get(was.row, was.col);
  };
  const fresh = formulas.filter((at) => {
    const c = sheetOf(book.model, at.sheet)?.cells.get(at.row, at.col);
    const was = cellBefore(at, changes);
    return (
      c?.formula != null &&
      c.role === "own" &&
      (book.model.styles.xf(c.xf)?.code ?? "General") === "General" &&
      beforeOf(at)?.formula == null &&
      (was === null || !named.some((t) => covers(t, was)))
    );
  });
  const styles = new StyleWriter(book.doc, book.model);
  const taken = fresh.length === 0 || !styles.writable ? [] : takenFormats(book.model, fresh);
  if (taken.length === 0) return none;
  const changed = taken.map(({ at, code }) => {
    const xf = sheetOf(book.model, at.sheet)?.cells.get(at.row, at.col)?.xf ?? (0 as XfIndex);
    return { at, xf: styles.withProps(xf, { numberFormat: code }) };
  });
  const edits = writeCells(book.doc, book.model, changed, new StringTable(book.doc, book.model));
  const styled = styles.edit();
  if (styled !== null) edits.push(styled);
  const r = replaceParts(book.doc, edits);
  if (!r.ok) return fault(`format_write: ${r.refusal.reason}: ${r.refusal.detail}`);
  const m = readWorkbook(r.doc);
  if (!m.ok) return fault(`format_write reread: ${m.refusal.reason}: ${m.refusal.detail}`);
  return {
    book: { doc: r.doc, model: m.model },
    parts: edits.map((e) => e.part),
    notes: taken.flatMap(({ at, code }): SheetReceiptNote[] =>
      isFilled(beforeOf(at))
        ? [{ note: "format_taken", at: addressAt(m.model, at), format: code }]
        : [],
    ),
    xfs: new Map(changed.map((c) => [cellKey(c.at), c.xf])),
  };
}
