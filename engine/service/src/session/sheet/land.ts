// A workbook write that passed the guard, read back from the reopened draft: the receipt's facts, the cells the
// history records as this draft's for the older-base rule, and the draft's coordinates. A revert's draft is the base
// with the live ops replayed; its coordinates undo what the reverted ops moved.
import type {
  ApplyContext,
  AppliedEnvelope,
  ChangedBy,
  DraftCoordinates,
  FormatApply,
  Landing,
  LineShift,
  SheetApplied,
  SheetReceiptNote,
} from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { keyOf } from "../../core/calc/index.ts";
import { mapForward } from "../../core/refs/map.ts";
import { heldAt } from "../../core/refs/restored.ts";
import { addressAt, sheetOf, shownAt } from "../../core/sheet-ops/context.ts";
import { coordinatesOf } from "./names.ts";
import { receiptBody } from "./receipt.ts";
import type { SheetCall, SheetState, SheetView } from "./types.ts";

type SheetLanding = Landing<SheetState, string, "xlsx">;
type Body = Omit<SheetApplied, keyof AppliedEnvelope<SheetReceiptNote> | "format" | "mode">;

function receiptOf(body: Body): SheetLanding["receipt"] {
  // The body's facts stay as they are, to be worked out as they are read.
  return (e) => Object.defineProperties(headOf(e), Object.getOwnPropertyDescriptors(body)) as SheetApplied;
}

function headOf(e: AppliedEnvelope<SheetReceiptNote>): AppliedEnvelope<SheetReceiptNote> & Pick<SheetApplied, "format" | "mode"> {
  return {
    outcome: e.outcome,
    call: e.call,
    key: e.key,
    replayed: e.replayed,
    actor: e.actor,
    via: e.via,
    draft: e.draft,
    notes: e.notes,
    changedSinceBase: e.changedSinceBase,
    turn: e.turn,
    format: "xlsx",
    mode: "direct",
  };
}

export function landWrite(
  view: SheetView,
  after: SheetState,
  call: SheetCall,
  applied: FormatApply<SheetState, "xlsx"> & { readonly ok: true },
  ctx: ApplyContext,
): SheetLanding {
  const effect = applied.effect;
  const facts = after.facts;
  const touched = new Map<string, ChangedBy>();
  for (const c of effect.cells) touched.set(keyOf(c.at), { kind: "your_op", op: c.op });
  const body: Body =
    facts === null
      ? emptyBody()
      : receiptBody(
          call,
          ctx.firstOp,
          view.state.model,
          after.model,
          after.doc,
          facts,
          effect.parts,
        );
  return {
    state: after,
    history: {
      changed: [...touched].map(([target, by]) => ({ target, by })),
      coordinates: effect.coordinates,
    },
    notes: applied.notes,
    receipt: receiptOf(body),
  };
}

function emptyBody(): Body {
  return {
    asked: [],
    cells: [],
    structure: [],
    recalc: {
      ran: true,
      engine: "",
      ms: 0,
      changed: 0,
      bySheet: [],
      top: [],
      newErrors: [],
      fixedErrors: 0,
      notComputed: [],
    },
    departures: { added: [], fixed: [] },
    layout: [],
    charts: [],
    surfaces: [],
  };
}

/**
 * The coordinates that take the draft before a revert to its replay: each reverted op's line moves undone, last
 * first, at their places in the draft before and the undoing so far; a delete's lines go back where restored.ts
 * holds them, naming the delete; sheets the replay lacks removed, sheets it holds again added, and sheets whose name
 * differs renamed back.
 */
export function revertCoordinates(
  view: SheetView,
  after: SheetState,
  reverted: readonly OpId[],
  op: OpId,
): DraftCoordinates {
  const all = coordinatesOf(view);
  const shifts: LineShift[] = [];
  const draft = (view.draft + 1) as DraftRev;
  const sofar: DraftCoordinates = {
    draft,
    shifts,
    renames: [],
    added: [],
    removed: [],
    by: view.actor,
  };
  for (const c of [...all].reverse())
    for (const [index, s] of [...c.shifts.entries()].reverse()) {
      if (!reverted.includes(s.op)) continue;
      const undo = { sheet: s.sheet, axis: s.axis, delta: -s.delta, op };
      const held =
        s.delta < 0
          ? heldAt([...all.filter((h) => h.draft >= c.draft), sofar], { draft: c.draft, index })
          : null;
      if (held !== null) {
        shifts.push({ ...undo, at: held, restores: { draft: c.draft, index } });
        continue;
      }
      const at =
        s.axis === "row"
          ? { sheet: s.sheet, row: s.at, col: 1 }
          : { sheet: s.sheet, row: 1, col: s.at };
      const m = mapForward(at, c.draft, draft, [...all, sofar]);
      shifts.push({ ...undo, at: m.ok ? (s.axis === "row" ? m.at.row : m.at.col) : s.at });
    }
  const was = view.state.model.sheets;
  const now = after.model.sheets;
  const renames = now.flatMap((s) => {
    const p = was.find((x) => x.key === s.key);
    return p === undefined || p.name === s.name
      ? []
      : [{ sheet: s.key, from: p.name, to: s.name, op }];
  });
  return {
    draft,
    shifts,
    renames,
    added: now.filter((s) => !was.some((x) => x.key === s.key)).map((s) => s.key),
    removed: was
      .filter((s) => !now.some((x) => x.key === s.key))
      .map((s) => ({ sheet: s.key, op })),
    by: view.actor,
  };
}

/** A revert as op `op`: the replayed draft, its coordinates, and a receipt of the ops it took back. */
export function landRevert(view: SheetView, after: SheetState, op: OpId): SheetLanding {
  const fresh = after.reverting;
  const coordinates = revertCoordinates(view, after, fresh, op);
  const asked = view.entries
    .filter((e) => fresh.includes(e.op))
    .map((e) => ({
      op: e.op,
      kind: e.source.sheet.op,
      sent: `op ${e.op}`,
      landed: "reverted",
      label: null,
      header: null,
      guard: "base_only" as const,
    }));
  const cells = changedCells(view, after, coordinates, op);
  return {
    state: after,
    history: {
      changed: cells.map((c) => ({ target: c.key, by: { kind: "your_op", op } })),
      coordinates,
    },
    notes: [],
    receipt: receiptOf({ ...emptyBody(), asked, cells: cells.map((c) => c.fact) }),
  };
}

const LISTED = 50;

/**
 * Each cell whose input or xf differs between the draft before the revert and its replay, at the replay's address,
 * as written by the revert's own op.
 */
function changedCells(view: SheetView, after: SheetState, c: DraftCoordinates, op: OpId) {
  const out: { key: string; fact: SheetApplied["cells"][number] }[] = [];
  const before = view.state.model;
  for (const s of before.sheets) {
    for (const r of s.cells.rowNumbers())
      for (const cell of s.cells.row(r)) {
        if (out.length >= LISTED) return out;
        const m = mapForward(cell.at, (c.draft - 1) as DraftRev, c.draft, [c]);
        if (!m.ok) continue;
        const sheet = sheetOf(after.model, m.at.sheet);
        const now = sheet?.cells.get(m.at.row, m.at.col);
        if (
          sheet === undefined ||
          (now !== undefined &&
            JSON.stringify(now.input) === JSON.stringify(cell.input) &&
            now.xf === cell.xf)
        )
          continue;
        const shown = shownAt(after.model, sheet, m.at);
        out.push({
          key: keyOf(m.at),
          fact: {
            op,
            at: addressAt(after.model, m.at),
            before: shownAt(before, s, cell.at),
            after: shown,
            style: shown.style,
            how: "written",
          },
        });
      }
  }
  return out;
}
