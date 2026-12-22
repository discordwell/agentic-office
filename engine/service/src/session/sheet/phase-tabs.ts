// Phase 6 of a batch: sheet items in the order sent, each on the workbook the one before left. Rename, move and
// delete go through core/sheet-ops/tabs; add, hide and unhide through planTab (core/sheet-ops).
import type {
  RefusalReason,
  SheetEffect,
  SheetRemovedShift,
  SheetRenameShift,
  StructureFact,
} from "@agentic-office/contracts";
import type { CellAt, OpId, PartName, SheetKey, SheetOp } from "@agentic-office/types";
import { replaceParts } from "../../core/opc/index.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";
import { planTab, type SheetTabOp } from "../../core/sheet-ops/sheets.ts";
import type { CopyMade } from "../../core/sheet-ops/tabs/copy.ts";
import type { TabEditOp } from "../../core/sheet-ops/tabs/index.ts";
import { readWorkbook } from "../../core/sml/index.ts";

export interface TabPhaseOut {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly renames: readonly SheetRenameShift[];
  readonly removed: readonly SheetRemovedShift[];
  readonly added: readonly SheetKey[];
  readonly structure: readonly StructureFact[];
  /** Formula cells whose value can follow a sheet's name or place, where the phase leaves them. */
  readonly seeds: readonly CellAt[];
  /** What each sheet made as a copy of another must hold once saved, by the op that made it. */
  readonly copies: readonly { readonly op: OpId; readonly declared: CopyMade["declared"] }[];
}

export const isEditTab = (op: SheetOp): op is TabEditOp =>
  op.op === "rename_sheet" || op.op === "move_sheet" || op.op === "delete_sheet";

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

export function addHideUnhide(
  out: TabPhaseOut,
  op: SheetTabOp,
  id: OpId,
  index: number,
): TabPhaseOut | { readonly reason: RefusalReason; readonly index: number } {
  const p = planTab(out.book.doc, out.book.model, op);
  if (!p.ok)
    return { reason: p.reason.code === "no_change" ? { ...p.reason, index } : p.reason, index };
  const r = replaceParts(out.book.doc, p.edits);
  if (!r.ok)
    return { reason: fault(`sheet_write: ${r.refusal.reason}: ${r.refusal.detail}`), index };
  const m = readWorkbook(r.doc);
  if (!m.ok) return { reason: fault(`reread: ${m.refusal.reason}: ${m.refusal.detail}`), index };
  return {
    ...out,
    book: { doc: r.doc, model: m.model },
    parts: [...out.parts, ...p.edits.map((e) => e.part)],
    added: p.added === null ? out.added : [...out.added, p.added],
    ...(p.copy === undefined
      ? {}
      : {
          structure: [...out.structure, { ...p.copy.fact, op: id }],
          seeds: [...out.seeds, ...p.copy.seeds],
          copies: [...out.copies, { op: id, declared: p.copy.declared }],
        }),
  };
}

/** The batch's effect with what its copied sheets hold. */
export function withCopies(effect: SheetEffect, { copies }: TabPhaseOut): SheetEffect {
  if (copies.length === 0) return effect;
  const laid = effect.layout ?? [];
  const own = copies.map(({ declared: d }) => ({ ...d.layout, ...laid.find((l) => l.sheet === d.layout.sheet) }));
  return {
    ...effect,
    cells: [
      ...effect.cells,
      ...copies.flatMap(({ op, declared }) => declared.cells.map((c) => ({ op, ...c }))),
    ],
    layout: [...own, ...laid.filter((l) => own.every((o) => o.sheet !== l.sheet))],
    notes: [...(effect.notes ?? []), ...copies.flatMap(({ declared }) => declared.notes)],
  };
}

/** The sheets that take the default print set-up: a copy keeps the first sheet's. */
export const takesDefaultOf =
  (takes: (sheet: SheetKey) => boolean, { copies }: TabPhaseOut) =>
  (sheet: SheetKey): boolean =>
    takes(sheet) && copies.every((c) => c.declared.layout.sheet !== sheet);
