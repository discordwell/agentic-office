// What a draft carries from the turn's writes: the cells the receipts declared, the formula cells recalculation wrote,
// and the formulas whose span grew, each moved to its address in the next draft by the batch's own coordinates; and the
// open check's trust of a cell at its address in this draft, read through the history back to the version the proposal
// is applied to. A cell the turn wrote has no trust from the open check: it is new.
import type {
  CellInput,
  DraftCoordinates,
  SheetEffect,
  Trust,
  WorkbookHeader,
} from "@agentic-office/contracts";
import type { CellAt, DraftRev, SheetOp } from "@agentic-office/types";
import { addressOf, cellOfKey, keyOf, trustCounts, type TrustCheck } from "../../core/calc/index.ts";
import { mapForward } from "../../core/refs/map.ts";
import { uncrossed } from "../../core/refs/restored.ts";
import { laysPages } from "../../core/printing/index.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { coordinatesOf } from "./names.ts";
import type { SheetView, TurnCells } from "./types.ts";

const UNTRUSTED_SHOWN = 8;
/** For a whole save, whose reads nobody sees. */
const NOT_LOOKED: TrustCheck = { trust: new Map(), engine: "", ran: "ran", ms: 0, counts: trustCounts(new Map()) };

/** A key of draft `from` at its place in the draft the coordinates make; null when its line or sheet went. */
function moved(key: string, c: DraftCoordinates): string | null {
  const at = cellOfKey(key);
  if (at === null) return null;
  const m = mapForward(at, (c.draft - 1) as DraftRev, c.draft, [c]);
  return m.ok ? keyOf(m.at) : null;
}

function movedSet(keys: Iterable<string>, c: DraftCoordinates): Set<string> {
  const out = new Set<string>();
  for (const k of keys) {
    const to = moved(k, c);
    if (to !== null) out.add(to);
  }
  return out;
}

/** The turn's cells after a batch: the earlier ones moved, then what this batch declared, recalculated and grew. */
export function carried(
  turn: TurnCells,
  effect: SheetEffect,
  grown: readonly CellAt[],
  ops: readonly SheetOp[],
): TurnCells {
  const c = effect.coordinates;
  const declared = new Map<string, CellInput>();
  for (const [k, input] of turn.declared) {
    const to = moved(k, c);
    if (to !== null) declared.set(to, input);
  }
  for (const cell of effect.cells) declared.set(keyOf(cell.at), cell.input);
  const affected = movedSet(turn.affected, c);
  for (const at of effect.recalculated) affected.add(keyOf(at));
  const widened = movedSet(turn.widened, c);
  for (const at of grown) widened.add(keyOf(at));
  const printAsked = new Set(turn.printAsked);
  for (const op of ops)
    if (op.op === "format" && op.print !== undefined && laysPages(op.print)) printAsked.add(op.print.sheet);
  // A copy prints as the sheet it was made of.
  const adds = ops.filter((op) => op.op === "add_sheet");
  for (const [k, key] of c.added.entries()) if (adds[k]?.like !== undefined) printAsked.add(key);
  return { declared, affected, widened, printAsked };
}

/** A cell of the current draft back where it was in the version the proposal is applied to; null on a new line. */
export function inBase(view: SheetView, at: CellAt): CellAt | null {
  let p: CellAt | null = at;
  for (const c of [...uncrossed(coordinatesOf(view))].reverse()) {
    if (p === null) return null;
    if (c.added.includes(p.sheet)) return null;
    for (const s of [...c.shifts].reverse()) {
      const q: CellAt | null = p;
      if (q === null || s.sheet !== q.sheet) continue;
      const line: number = s.axis === "row" ? q.row : q.col;
      if (line < s.at) continue;
      if (s.delta > 0 && line < s.at + s.delta) {
        p = null;
        continue;
      }
      const was: number = line - s.delta;
      p = s.axis === "row" ? { ...q, row: was } : { ...q, col: was };
    }
  }
  return p;
}

/** The open check's trust of a formula cell at its address in this draft; undefined for a cell the turn wrote. */
export function trustOf(view: SheetView, at: CellAt): Trust | undefined {
  if (view.state.turn.declared.has(keyOf(at))) return undefined;
  const was = inBase(view, at);
  return was === null ? undefined : view.state.open.at(was);
}

/** Has the open check look at these cells of this draft, for `trustOf` to tell of them. */
export async function trustLooked(view: SheetView, cells: readonly CellAt[], deadlineMs: number): Promise<void> {
  const { declared } = view.state.turn;
  await view.state.open.look(cells.flatMap((at) => (declared.has(keyOf(at)) ? [] : (inBase(view, at) ?? []))), deadlineMs);
}

/** Each formula cell the open check could not compute here, at its address in this draft: a read's "not computed here". */
export function untrustedAt(view: SheetView): CellAt[] {
  const out: CellAt[] = [];
  for (const [key, t] of view.state.open.whole?.trust ?? []) {
    const at = t === "agrees" ? null : cellOfKey(key);
    const now = at === null ? null : mapForward(at, 0 as DraftRev, view.draft, coordinatesOf(view));
    if (now?.ok === true) out.push(now.at);
  }
  return out;
}

/** The engine line of a read's header: how many formula cells agreed at open, and the first that did not. */
export function engineHeader(view: SheetView): WorkbookHeader["engine"] {
  const open = view.state.open.whole ?? NOT_LOOKED;
  const model: WorkbookModel = view.state.model;
  const untrusted: string[] = [];
  for (const [key, t] of open.trust) {
    if (t === "agrees" || untrusted.length >= UNTRUSTED_SHOWN) continue;
    const at = cellOfKey(key);
    if (at === null) continue;
    const now = mapForward(at, 0 as DraftRev, view.draft, coordinatesOf(view));
    if (now.ok) untrusted.push(addressOf(model, now.at));
  }
  return {
    agreed: open.counts.agrees,
    formulas: open.trust.size,
    untrusted,
    state: open.ran === "ran" ? "checked" : "not_computed",
  };
}
