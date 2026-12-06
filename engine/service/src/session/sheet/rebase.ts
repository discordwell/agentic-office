// A person's newer version under the proposal: the cells the person changed are found by address against the
// proposal's base, each live op that targets one of them is displaced with both values, and the rest are replayed
// onto the person's version; an op the replay no longer applies is displaced as well. Cells pair by address only, so
// a version whose rows an editor moved is not paired by labels or content.
import type {
  ApplyContext,
  DisplacedOp,
  Rebased,
  SheetProposalEntry,
} from "@agentic-office/contracts";
import type {
  CellAt,
  DraftRev,
  OpId,
  SheetOp,
  SheetTarget,
  ToolActor,
} from "@agentic-office/types";
import { addressOf, keyOf } from "../../core/calc/index.ts";
import { mapForward } from "../../core/refs/map.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { numberedAs } from "./classes.ts";
import { coordinatesOf } from "./names.ts";
import { replaySheet, trace, type OpsContextOf } from "./replay.ts";
import type { SheetState, SheetView } from "./types.ts";

/** Each cell whose input or xf differs between two versions at one address, by "sheetKey!A1". */
function personCells(base: WorkbookModel, theirs: WorkbookModel): Map<string, CellAt> {
  const out = new Map<string, CellAt>();
  for (const s of theirs.sheets) {
    const was = base.sheets.find((x) => x.key === s.key);
    const rows = new Set([...s.cells.rowNumbers(), ...(was?.cells.rowNumbers() ?? [])]);
    for (const r of rows) {
      const cols = new Set([...s.cells.row(r), ...(was?.cells.row(r) ?? [])].map((c) => c.at.col));
      for (const col of cols) {
        const a = was?.cells.get(r, col);
        const b = s.cells.get(r, col);
        const same =
          JSON.stringify(a?.input ?? null) === JSON.stringify(b?.input ?? null) &&
          (a?.xf ?? 0) === (b?.xf ?? 0);
        if (!same) out.set(keyOf({ sheet: s.key, row: r, col }), { sheet: s.key, row: r, col });
      }
    }
  }
  return out;
}

/** The cells an op writes, at their places in the proposal's base; lines it inserted have none there. */
function baseCells(view: SheetView, e: SheetProposalEntry): CellAt[] {
  const history = coordinatesOf(view);
  const op: SheetOp = e.source.sheet;
  const ranges =
    op.op === "set_cells"
      ? op.items.map((i) => i.at)
      : op.op === "fill"
        ? op.fills.map((f) => f.range)
        : op.op === "format"
          ? op.targets.map((t) => t.range)
          : [];
  const out: CellAt[] = [];
  for (const r of ranges)
    for (let row = r.top; row <= Math.min(r.bottom, r.top + 999); row++)
      for (let col = r.left; col <= r.right; col++) {
        const tr = trace(row, r.sheet, "row", e.source.base, history);
        const tc = trace(col, r.sheet, "col", e.source.base, history);
        if ("base" in tr && "base" in tc) out.push({ sheet: r.sheet, row: tr.base, col: tc.base });
      }
  return out;
}

const shownOf = (model: WorkbookModel, at: CellAt): string => {
  const c = model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
  if (c === undefined) return "";
  const i = c.input;
  return i.kind === "formula"
    ? i.text
    : i.kind === "text"
      ? i.s
      : i.kind === "number"
        ? String(i.n)
        : i.kind === "empty"
          ? ""
          : String(i.kind === "bool" ? i.b : i.e);
};

/** An op displaced at a cell it wrote, given in base coordinates: what the draft holds there and what the person's
 * version holds. An op that wrote no cell is named by its number. */
function displacedAt(
  view: SheetView,
  theirs: WorkbookModel,
  e: SheetProposalEntry,
  at: CellAt | undefined,
  by: ToolActor,
): DisplacedOp {
  const now =
    at === undefined ? null : mapForward(at, 0 as DraftRev, view.draft, coordinatesOf(view));
  return {
    op: e.op,
    anchor: (at === undefined ? `op ${e.op}` : addressOf(theirs, at)) as SheetTarget,
    yours: now?.ok === true ? shownOf(view.state.model, now.at) : "",
    theirs: at === undefined ? "" : shownOf(theirs, at),
    actor: by,
  };
}

export async function rebaseSheet(
  view: SheetView,
  theirs: SheetState,
  by: ToolActor,
  ctx: ApplyContext,
  opsContext: OpsContextOf,
): Promise<Rebased<SheetState, string, "xlsx">> {
  const changed = personCells(view.base.model, theirs.model);
  const displaced: DisplacedOp[] = [];
  for (const e of view.entries) {
    if (e.state !== "live") continue;
    const hit = baseCells(view, e).find((c) => changed.has(keyOf(c)));
    if (hit !== undefined) displaced.push(displacedAt(view, theirs.model, e, hit, by));
  }
  // An op that no longer applies on the person's version (its expect read a value the person's edit moved) is
  // displaced too, with its call, and the rest are replayed again without it.
  const all = displaced.map((d) => d.op);
  let again = await replaySheet({ ...view, base: theirs }, all, ctx, opsContext);
  while (!again.ok && "failed" in again && again.failed.length > 0) {
    for (const op of again.failed) {
      const e = view.entries.find((x) => x.op === op);
      if (e !== undefined)
        displaced.push(displacedAt(view, theirs.model, e, baseCells(view, e)[0], by));
    }
    all.push(...again.failed);
    again = await replaySheet({ ...view, base: theirs }, all, ctx, opsContext);
  }
  const state = again.ok
    ? { ...again.state, reverting: [] as OpId[] }
    : { ...theirs, model: numberedAs(theirs.model, view.state.model.styles) };
  const entries = view.entries.map((e) =>
    all.includes(e.op) ? { ...e, state: "displaced" as const } : e,
  );
  return {
    state,
    entries,
    displaced,
    blocks: [...changed.values()].map((at) => ({
      anchor: addressOf(theirs.model, at) as SheetTarget,
      change: "text" as const,
      now: shownOf(theirs.model, at),
    })),
    history: {
      changed: [...changed.keys()].map((target) => ({
        target,
        by: { kind: "person" as const, actor: by },
      })),
      coordinates: {
        draft: (view.draft + 1) as DraftRev,
        shifts: [],
        renames: [],
        added: [],
        removed: [],
        by,
      },
    },
  };
}
