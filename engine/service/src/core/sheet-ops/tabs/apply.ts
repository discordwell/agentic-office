// Renaming, moving and deleting sheets: each op on the draft the one before it left, in the order sent, all or none.
// tabSteps is the phase a whole save runs between the line items and recalculation. No cell moves, so the effect
// declares no cell: the guard maps every cell through the renames and skips a deleted sheet's. Recalculation is seeded
// with the formulas whose value can follow a sheet's name or place: CELL, INDIRECT, INFO, SHEET and SHEETS.
import type {
  SheetRemovedShift,
  SheetRenameShift,
  StructureFact,
  RefusalReason,
} from "@agentic-office/contracts";
import type { CellAt, OpId, PartName } from "@agentic-office/types";
import type { WorkbookModel } from "../../sml/index.ts";
import type { SheetDraft } from "../types.ts";
import { deleteStep } from "./delete.ts";
import { moveStep } from "./move.ts";
import { followsPlace } from "./placed.ts";
import { renameStep } from "./rename.ts";
import type { TabCall, TabEditOp, TabStep } from "./step.ts";

export interface TabPhase {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly renames: readonly SheetRenameShift[];
  readonly removed: readonly SheetRemovedShift[];
  readonly structure: readonly StructureFact[];
  /** Formula cells whose value can follow a sheet's name or place, where the phase leaves them. */
  readonly placed: readonly CellAt[];
  /** Formula cells that named a sheet taken out knowingly, by the op that took it. */
  readonly lost: readonly { readonly op: OpId; readonly at: CellAt }[];
}

function placedIn(model: WorkbookModel): CellAt[] {
  const out: CellAt[] = [];
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r))
        if (followsPlace(c)) out.push(c.at);
  return out;
}

function stepOf(book: SheetDraft, op: TabEditOp, call: TabCall): TabStep | RefusalReason {
  switch (op.op) {
    case "rename_sheet":
      return renameStep(book, op, call);
    case "move_sheet":
      return moveStep(book, op, call);
    case "delete_sheet":
      return deleteStep(book, op, call, op.breaks === true);
  }
}

/** The ops in order, each on the draft the one before left. `firstOp` is the id of the first, and `offset` its place
 * in the batch, which refusals name. */
export function tabSteps(
  draft: SheetDraft,
  ops: readonly TabEditOp[],
  firstOp: OpId,
  offset = 0,
): TabPhase | { readonly refused: RefusalReason; readonly index: number } {
  let book = draft;
  const parts: PartName[] = [];
  const renames: SheetRenameShift[] = [];
  const removed: SheetRemovedShift[] = [];
  const structure: StructureFact[] = [];
  const lost: { readonly op: OpId; readonly at: CellAt }[] = [];
  for (const [i, op] of ops.entries()) {
    const call = { id: (firstOp + i) as OpId, index: offset + i };
    const s = stepOf(book, op, call);
    if ("code" in s) return { refused: s, index: call.index };
    book = s.book;
    parts.push(...s.parts);
    if (s.rename !== null) renames.push(s.rename);
    if (s.removed !== null) removed.push(s.removed);
    structure.push(s.fact);
    for (const at of s.lost ?? []) lost.push({ op: call.id, at });
  }
  return { book, parts, renames, removed, structure, placed: placedIn(book.model), lost };
}

