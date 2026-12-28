// Phase 6 of a batch: sheet items in the order sent, each on the workbook the one before left. Rename, move and
// delete go through core/sheet-ops/tabs; add, hide, unhide and open through planTab (core/sheet-ops). Sorts of blocks' rows
// (core/sheet-ops/sort) run here too, in a batch of sorts alone.
import type {
  RefusalReason,
  SheetEffect,
  SheetRemovedShift,
  SheetRenameShift,
  StructureFact,
} from "@agentic-office/contracts";
import type { CellAt, OpId, PartName, SheetKey, SheetOp, SortRows } from "@agentic-office/types";
import { replaceParts } from "../../core/opc/index.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";
import { planTab, type SheetTabOp } from "../../core/sheet-ops/sheets.ts";
import { sortedRows, type SortMade } from "../../core/sheet-ops/sort/index.ts";
import type { CopyMade } from "../../core/sheet-ops/tabs/copy.ts";
import { tabSteps, type TabEditOp } from "../../core/sheet-ops/tabs/index.ts";
import { readWorkbook } from "../../core/sml/index.ts";

export interface TabPhaseOut {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly renames: readonly SheetRenameShift[];
  readonly removed: readonly SheetRemovedShift[];
  readonly added: readonly SheetKey[];
  readonly structure: readonly StructureFact[];
  /** The formulas of a copy that are worked out with it, and those whose value can follow a sheet's name or place. */
  readonly seeds: readonly CellAt[];
  readonly placed: readonly CellAt[];
  /** What each sheet made as a copy of another, and each sorted block, must hold once saved, by the op that made it. */
  readonly held: readonly {
    readonly op: OpId;
    readonly declared: CopyMade["declared"] | SortMade["declared"];
    /** The cells of it that hold another value than the cells they are made of or stood on. */
    readonly changed: readonly CellAt[];
  }[];
  /** The formula cells that named a sheet taken out knowingly, by the op that took it. */
  readonly lost: readonly { readonly op: OpId; readonly at: CellAt }[];
}
type Refused = { readonly reason: RefusalReason; readonly index: number };

const isPlanned = (op: SheetOp): op is SheetTabOp =>
  op.op === "add_sheet" || op.op === "hide_sheet" || op.op === "unhide_sheet" || op.op === "open_sheet";
const isEditTab = (op: SheetOp): op is TabEditOp =>
  op.op === "rename_sheet" || op.op === "move_sheet" || op.op === "delete_sheet";

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

function planned(
  out: TabPhaseOut,
  op: SheetTabOp,
  id: OpId,
  index: number,
): TabPhaseOut | Refused {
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
          held: [...out.held, { op: id, declared: p.copy.declared, changed: p.copy.emptied }],
        }),
  };
}

const MIXED: RefusalReason = {
  code: "invalid_input",
  issues: [
    {
      path: "ops",
      problem: "a sort goes in a call with sorts alone, as its rows are the draft's before the call",
      expected: "the sorts in a call of their own",
      didYouMean: null,
    },
  ],
};

function sorted(out: TabPhaseOut, op: SortRows, id: OpId, index: number): TabPhaseOut | Refused {
  const made = sortedRows(out.book, op, index);
  if ("code" in made) return { reason: made, index };
  return {
    ...out,
    book: made.book,
    parts: [...out.parts, ...made.parts],
    structure: [...out.structure, { ...made.fact, op: id }],
    seeds: [...out.seeds, ...made.seeds],
    held: [...out.held, { op: id, declared: made.declared, changed: made.declared.cells.map((c) => c.at) }],
  };
}

const NO_TABS = (book: SheetDraft): TabPhaseOut => ({
  book,
  parts: [],
  renames: [],
  removed: [],
  added: [],
  structure: [],
  seeds: [],
  placed: [],
  held: [],
  lost: [],
});

/** The batch's sheet items, or its sorts, in the order sent. */
export function tabsPhase(book: SheetDraft, ops: readonly SheetOp[], first: OpId): TabPhaseOut | Refused {
  let out = NO_TABS(book);
  for (const [index, op] of ops.entries()) {
    const id = (first + index) as OpId;
    if (isEditTab(op)) {
      const s = tabSteps(out.book, [op], id, index);
      if ("refused" in s) return { reason: s.refused, index: s.index };
      out = {
        ...out,
        book: s.book,
        parts: [...out.parts, ...s.parts],
        renames: [...out.renames, ...s.renames],
        removed: [...out.removed, ...s.removed],
        structure: [...out.structure, ...s.structure],
        placed: s.placed,
        seeds: [...out.seeds, ...s.lost.map((x) => x.at)],
        lost: [...out.lost, ...s.lost],
      };
    } else if (isPlanned(op)) {
      const s = planned(out, op, id, index);
      if ("reason" in s) return s;
      out = s;
    } else if (op.op === "sort_rows") {
      const s = ops.some((o) => o.op !== "sort_rows") ? { reason: MIXED, index } : sorted(out, op, id, index);
      if ("reason" in s) return s;
      out = s;
    }
  }
  return out;
}

/**
 * The cells the phase emptied on a copied sheet or sorted, which a chart's stored points may read. A copy's other cells
 * hold what the first sheet's do, so a chart that reads them alone stays as the first sheet's is.
 */
export const changedCells = ({ held, lost }: TabPhaseOut): CellAt[] => [...held.flatMap((h) => h.changed), ...lost.map((x) => x.at)];

type LayoutEffect = NonNullable<SheetEffect["layout"]>[number];

/** The batch's effect with what its copied sheets and sorted rows hold, and the formulas that lost a sheet they named. */
export function withHeld(given: SheetEffect, { held, lost, book }: TabPhaseOut): SheetEffect {
  const told = new Set(given.cells.map((c) => `${String(c.at.sheet)}!${c.at.row},${c.at.col}`));
  const broken = lost.flatMap(({ op, at }) => {
    const c = book.model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
    return c === undefined || told.has(`${String(at.sheet)}!${at.row},${at.col}`) ? [] : [{ op, at, input: c.input, xf: c.xf }];
  });
  const effect = broken.length === 0 ? given : { ...given, cells: [...given.cells, ...broken] };
  if (held.length === 0) return effect;
  const laid = effect.layout ?? [];
  const by = new Map<SheetKey, LayoutEffect>();
  for (const { layout: l } of held.map((h) => h.declared)) {
    const had = by.get(l.sheet);
    const heights = [...(had?.heights ?? []), ...(l.heights ?? [])];
    by.set(l.sheet, { ...l, widths: [...(had?.widths ?? []), ...l.widths], heights });
  }
  const own = [...by.values()].map((l) => ({ ...l, ...laid.find((x) => x.sheet === l.sheet) }));
  return {
    ...effect,
    cells: [
      ...effect.cells,
      ...held.flatMap(({ op, declared }) => declared.cells.map((c) => ({ op, ...c }))),
    ],
    layout: [...own, ...laid.filter((l) => own.every((o) => o.sheet !== l.sheet))],
    notes: [...(effect.notes ?? []), ...held.flatMap(({ declared }) => declared.notes)],
  };
}

/** The sheets that take the default print set-up: a copy keeps the first sheet's. */
export const takesDefaultOf =
  (takes: (sheet: SheetKey) => boolean, { held }: TabPhaseOut) =>
  (sheet: SheetKey): boolean =>
    takes(sheet) && held.every((c) => c.declared.layout.sheet !== sheet);
