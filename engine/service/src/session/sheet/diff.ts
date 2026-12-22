// The turn's net change to a workbook: base and draft compared through the coordinate history, never through the
// claim. Each cell the receipts declared that differs from the base, each formula cell whose value changed, each new
// error and each cell left with no value; and each line and sheet op still live. A formula whose span grew over
// inserted lines is declared but is no cell the agent set: it is listed apart, and shows as a value only when its
// value moved.
import type { ErrorValue, ShownCell } from "@agentic-office/contracts";
import type { CellAt, SheetOp } from "@agentic-office/types";
import { addressOf, cellOfKey } from "../../core/calc/index.ts";
import { mapForward } from "../../core/refs/map.ts";
import { shownAt } from "../../core/sheet-ops/context.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { layoutChanges, type LayoutChange } from "./layout-diff.ts";
import { coordinatesOf } from "./names.ts";
import { inBase } from "./turn.ts";
import type { SheetView } from "./types.ts";

export interface CellChange {
  readonly at: CellAt;
  /** "Lines!D6". */
  readonly address: string;
  readonly before: ShownCell;
  readonly after: ShownCell;
  /** A cell the receipts declared, or a formula cell whose value alone changed. */
  readonly why: "set" | "recalculated";
}
export interface SheetDiff {
  readonly cells: readonly CellChange[];
  readonly newErrors: readonly { readonly at: string; readonly error: ErrorValue }[];
  /** The formula cells left with no value: what a stated claim discloses. */
  readonly notComputed: readonly string[];
  /** Every cell left with no value, a legacy array's members with their anchor: what the card names. */
  readonly notComputedAt: readonly CellAt[];
  /** The live ops that moved lines or changed sheets, in op order; an insert with its first line in this draft. */
  readonly structure: readonly {
    readonly op: SheetOp;
    readonly opId: number;
    readonly first: number | null;
  }[];
  /** Each formula whose span grew over lines the turn added: its base formula and its formula now. */
  readonly widened: readonly { readonly at: string; readonly from: string; readonly to: string }[];
  /** Each sheet whose panes or column widths differ from the base. */
  readonly layout: readonly LayoutChange[];
}

const sheetOf = (m: WorkbookModel, at: CellAt): SheetModel | undefined =>
  m.sheets.find((s) => s.key === at.sheet);
const cellAt = (m: WorkbookModel, at: CellAt): CellModel | undefined =>
  sheetOf(m, at)?.cells.get(at.row, at.col);
const sameInput = (a: CellModel | undefined, b: CellModel | undefined): boolean =>
  JSON.stringify(a?.input ?? { kind: "empty" }) === JSON.stringify(b?.input ?? { kind: "empty" }) &&
  (a?.xf ?? 0) === (b?.xf ?? 0);
const errorOf = (c: CellModel | undefined): ErrorValue | null =>
  c?.formula !== null && c?.cached?.kind === "error" ? c.cached.e : null;

function shown(m: WorkbookModel, at: CellAt): ShownCell | null {
  const s = sheetOf(m, at);
  return s === undefined ? null : shownAt(m, s, at);
}

const STRUCTURE = new Set([
  "insert",
  "delete",
  "join_rows",
  "add_sheet",
  "rename_sheet",
  "move_sheet",
  "delete_sheet",
  "hide_sheet",
  "unhide_sheet",
  "open_sheet",
  "add_chart",
  "edit_chart",
  "delete_chart",
  "set_notes",
  "sort_rows",
]);

/** The cells of the net change, each once, with what it showed in the base and shows now. */
function collector(view: SheetView): {
  readonly cells: CellChange[];
  readonly push: (at: CellAt, why: CellChange["why"]) => void;
} {
  const draft = view.state.model;
  const cells: CellChange[] = [];
  const seen = new Set<string>();
  const push = (at: CellAt, why: CellChange["why"]): void => {
    const address = addressOf(draft, at);
    if (seen.has(address)) return;
    const was = inBase(view, at);
    const before = was === null ? shownEmpty(draft, at) : shown(view.base.model, was);
    const after = shown(draft, at);
    if (before === null || after === null) return;
    seen.add(address);
    cells.push({ at, address, before, after, why });
  };
  return { cells, push };
}

function grownOf(view: SheetView): SheetDiff["widened"][number][] {
  return [...view.state.turn.widened].flatMap((key) => {
    const at = cellOfKey(key);
    const was = at === null ? null : inBase(view, at);
    if (at === null || was === null) return [];
    const from = formulaOf(cellAt(view.base.model, was));
    return [
      { at: addressOf(view.state.model, at), from, to: formulaOf(cellAt(view.state.model, at)) },
    ];
  });
}

/** Every affected formula cell: left with no value, showing a new error, or with a value that moved. */
function affectedOf(
  view: SheetView,
  push: (at: CellAt, why: CellChange["why"]) => void,
): Pick<SheetDiff, "newErrors" | "notComputed" | "notComputedAt"> {
  const draft = view.state.model;
  const newErrors: SheetDiff["newErrors"][number][] = [];
  const notComputedAt: CellAt[] = [];
  const notComputed: string[] = [];
  for (const key of view.state.turn.affected) {
    const at = cellOfKey(key);
    const now = at === null ? undefined : cellAt(draft, at);
    if (at === null || now === undefined) continue;
    // A legacy array's members hold no formula, and recalculation blanks them with their anchor.
    if (now.cached === null) notComputedAt.push(at);
    if (now.formula === null) continue;
    if (now.cached === null) notComputed.push(addressOf(draft, at));
    const was = inBase(view, at);
    const old = was === null ? undefined : cellAt(view.base.model, was);
    const e = errorOf(now);
    if (e !== null && errorOf(old) !== e) newErrors.push({ at: addressOf(draft, at), error: e });
    if (JSON.stringify(now.cached) !== JSON.stringify(old?.cached ?? null))
      push(at, "recalculated");
  }
  return { newErrors, notComputed, notComputedAt };
}

/** An error in a cell the turn wrote, which recalculation did not list. */
function writtenErrors(
  view: SheetView,
  listed: readonly { readonly at: string }[],
): SheetDiff["newErrors"][number][] {
  const draft = view.state.model;
  return [...view.state.turn.declared.keys()].flatMap((key) => {
    const at = cellOfKey(key);
    const e = errorOf(at === null ? undefined : cellAt(draft, at));
    const address = at === null ? "" : addressOf(draft, at);
    return e === null || listed.some((x) => x.at === address) ? [] : [{ at: address, error: e }];
  });
}

export function sheetDiff(view: SheetView): SheetDiff {
  const { cells, push } = collector(view);
  const { declared, widened } = view.state.turn;
  for (const key of declared.keys()) {
    const at = cellOfKey(key);
    if (at === null || widened.has(key)) continue;
    const was = inBase(view, at);
    if (was === null || !sameInput(cellAt(view.base.model, was), cellAt(view.state.model, at)))
      push(at, "set");
  }
  const { newErrors, notComputed, notComputedAt } = affectedOf(view, push);
  const structure = view.entries
    .filter((e) => e.state === "live" && STRUCTURE.has(e.source.sheet.op))
    .map((e) => ({
      op: e.source.sheet,
      opId: e.op,
      first: insertedAt(view, e.op, e.source.sheet),
    }));
  return {
    cells,
    newErrors: [...newErrors, ...writtenErrors(view, newErrors)],
    notComputed,
    notComputedAt,
    structure,
    widened: grownOf(view),
    layout: layoutChanges(view),
  };
}

const formulaOf = (c: CellModel | undefined): string =>
  c?.input.kind === "formula" ? c.input.text : "";

/** Where an insert's lines start in this draft: its own shift, carried through the drafts after it. */
function insertedAt(view: SheetView, opId: number, op: SheetOp): number | null {
  if (op.op !== "insert") return null;
  const history = coordinatesOf(view);
  const own = history.find((c) => c.shifts.some((s) => s.op === opId && s.delta > 0));
  const shift = own?.shifts.find((s) => s.op === opId && s.delta > 0);
  if (own === undefined || shift === undefined) return op.before;
  const at =
    op.axis === "rows"
      ? { sheet: op.sheet, row: shift.at, col: 1 }
      : { sheet: op.sheet, row: 1, col: shift.at };
  const m = mapForward(at, own.draft, view.draft, history);
  return m.ok ? (op.axis === "rows" ? m.at.row : m.at.col) : op.before;
}

/** A cell on a line the turn inserted showed nothing in the base. */
function shownEmpty(m: WorkbookModel, at: CellAt): ShownCell | null {
  const s = shown(m, at);
  return s === null ? null : { ...s, shown: "", raw: "", formula: null, names: [], flags: [] };
}
