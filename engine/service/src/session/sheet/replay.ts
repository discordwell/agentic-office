// doc.revert for a workbook: the proposal replayed from its base without the reverted ops. Each kept op is mapped
// from its own base through the replayed history: every line it names is traced back to the base or to the op that
// inserted it, then placed forward among the ops that are replayed, and so is every line a formula it carries names.
// A kept op that wrote into lines a reverted op inserted, or whose formula reads one, or that no longer applies (its
// expect read a reverted value), blocks the revert.
import type {
  ApplyContext,
  DraftCoordinates,
  ReplayResult,
  SheetProposalEntry,
} from "@agentic-office/contracts";
import type {
  CallId,
  CellAt,
  DeleteLines,
  DraftRev,
  FillFormula,
  InsertLines,
  OpId,
  RangeAt,
  SheetKey,
  SheetOp,
} from "@agentic-office/types";
import { printWith, refText, tokenizeFormula } from "../../core/formula/index.ts";
import { moveTarget } from "../../core/formula/move.ts";
import { uncrossed } from "../../core/refs/restored.ts";
import type { SheetOpsContext } from "../../core/sheet-ops/index.ts";
import { numberedAs } from "./classes.ts";
import { chartMoved, notesMoved, sortMoved } from "./chart-move.ts";
import { formulasMoved, type FormulaMove } from "./forward.ts";
import { coordinatesOf, namesAt } from "./names.ts";
import { composeBatch } from "./phases.ts";
import { carried } from "./turn.ts";
import { NO_TURN, type SheetCall, type SheetState, type SheetView } from "./types.ts";

type Axis = "row" | "col";
type Origin = { readonly base: number } | { readonly op: OpId; readonly offset: number };

/** A line of draft `from` back to the base, or to the op that inserted it. */
export function trace(
  line: number,
  sheet: SheetKey,
  axis: Axis,
  from: DraftRev,
  history: readonly DraftCoordinates[],
): Origin {
  let n = line;
  for (const c of [...uncrossed(history.filter((h) => h.draft <= from))].reverse()) {
    for (const s of [...c.shifts].reverse()) {
      if (s.sheet !== sheet || s.axis !== axis || n < s.at) continue;
      if (s.delta > 0 && n < s.at + s.delta) return { op: s.op, offset: n - s.at };
      n -= s.delta;
    }
  }
  return { base: n };
}

/** An origin's line after the replayed drafts; null when a replayed op deleted it or never inserted it. */
function place(
  o: Origin,
  sheet: SheetKey,
  axis: Axis,
  replayed: readonly DraftCoordinates[],
): number | null {
  let n: number | null = "base" in o ? o.base : null;
  let started = "base" in o;
  for (const c of replayed)
    for (const s of c.shifts) {
      if (s.sheet !== sheet || s.axis !== axis) continue;
      if (!started && "op" in o && s.op === o.op && s.delta > 0) {
        n = s.at + o.offset;
        started = true;
        continue;
      }
      if (n === null || n < s.at) continue;
      if (s.delta < 0 && n < s.at - s.delta) return null;
      n += s.delta;
    }
  return started ? n : null;
}

interface Mover {
  line(sheet: SheetKey, axis: Axis, n: number): number | null;
}

/** A kept op's formula with each reference's lines placed as its addresses are; null when one names a line the replay
 * does not make. A reference into another book, and a 3D one, are left as written. */
function formulaMover(m: Mover, sheets: ReadonlyMap<string, SheetKey>): FormulaMove {
  return (host, body) => {
    const t = tokenizeFormula(body);
    if (!t.ok) return body;
    const state = { lost: false };
    const text = printWith(t.tokens, (ref) => {
      const p = ref.prefix;
      const named = p !== null && p.book === null && p.last === null ? p.first : null;
      const sheet =
        p === null ? host : named === null ? undefined : sheets.get(named.toLowerCase());
      if (sheet === undefined) return null;
      const moved = moveTarget(ref.target, (axis, a, b) => {
        const [x, y] = [m.line(sheet, axis, a.n), m.line(sheet, axis, b.n)];
        if (x === null || y === null) return null;
        return x === a.n && y === b.n
          ? "same"
          : [
              { ...a, n: x },
              { ...b, n: y },
            ];
      });
      if (moved === null) state.lost = true;
      return moved === null || moved === "same" ? null : refText(p, moved);
    });
    return state.lost ? null : text;
  };
}

/** The sheets by the names they had in draft `at`, folded as Excel folds them. */
function sheetsAt(view: SheetView, at: DraftRev): Map<string, SheetKey> {
  return new Map([...namesAt(view, at)].map(([key, name]) => [name.toLowerCase(), key] as const));
}

const rangeOf = (m: Mover, r: RangeAt): RangeAt | null => {
  const [top, bottom] = [m.line(r.sheet, "row", r.top), m.line(r.sheet, "row", r.bottom)];
  const [left, right] = [m.line(r.sheet, "col", r.left), m.line(r.sheet, "col", r.right)];
  return top === null || bottom === null || left === null || right === null
    ? null
    : { sheet: r.sheet, top, left, bottom, right };
};
const cellOf = (m: Mover, c: CellAt): CellAt | null => {
  const [row, col] = [m.line(c.sheet, "row", c.row), m.line(c.sheet, "col", c.col)];
  return row === null || col === null ? null : { sheet: c.sheet, row, col };
};

const all = <T>(xs: readonly (T | null)[]): T[] | null =>
  xs.some((x) => x === null) ? null : (xs as T[]);

function fillMoved(m: Mover, op: FillFormula): FillFormula | null {
  const fills = all(
    op.fills.map((f) => {
      const range = rangeOf(m, f.range);
      const like = f.like === undefined ? undefined : cellOf(m, f.like);
      const overwrites =
        f.overwrites === undefined ? undefined : all(f.overwrites.map((o) => cellOf(m, o)));
      if (range === null || like === null || overwrites === null) return null;
      return {
        ...f,
        range,
        ...(like === undefined ? {} : { like }),
        ...(overwrites === undefined ? {} : { overwrites }),
      };
    }),
  );
  return fills === null ? null : { ...op, fills };
}

function linesMoved(m: Mover, op: InsertLines | DeleteLines): SheetOp | null {
  const axis: Axis = op.axis === "rows" ? "row" : "col";
  if (op.op === "insert") {
    const before = m.line(op.sheet, axis, op.before);
    return before === null ? null : { ...op, before };
  }
  const spans = all(
    op.spans.map((s) => {
      const [first, last] = [m.line(op.sheet, axis, s.first), m.line(op.sheet, axis, s.last)];
      return first === null || last === null ? null : { ...s, first, last };
    }),
  );
  return spans === null ? null : { ...op, spans };
}

/** The op with every address moved; null when one of them cannot be placed. */
function moveOp(m: Mover, op: SheetOp): SheetOp | null {
  switch (op.op) {
    case "set_cells": {
      const items = all(
        op.items.map((i) => {
          const at = rangeOf(m, i.at);
          return at === null ? null : { ...i, at };
        }),
      );
      return items === null ? null : { ...op, items };
    }
    case "fill":
      return fillMoved(m, op);
    case "format": {
      const targets = all(
        op.targets.map((t) => {
          const range = rangeOf(m, t.range);
          if (range === null) return null;
          if (!("like" in t)) return { ...t, range };
          const like = cellOf(m, t.like);
          return like === null ? null : { ...t, range, like };
        }),
      );
      return targets === null ? null : { ...op, targets };
    }
    case "insert":
    case "delete":
      return linesMoved(m, op);
    case "sort_rows":
      return sortMoved(
        op,
        (r) => rangeOf(m, r),
        (x): x is null => x === null,
      );
    case "join_rows": {
      const list = rangeOf(m, op.list);
      const keep = op.keep?.flatMap((k) => cellOf(m, k) ?? []);
      return list === null ? null : { ...op, list, ...(keep === undefined ? {} : { keep }) };
    }
    case "add_sheet":
    case "rename_sheet":
    case "move_sheet":
    case "delete_sheet":
    case "hide_sheet":
    case "unhide_sheet":
    case "open_sheet":
      return op;
    case "add_chart":
    case "edit_chart":
    case "delete_chart":
      return chartMoved(
        op,
        (r) => rangeOf(m, r),
        (x): x is null => x === null,
      );
    case "set_notes":
      return notesMoved(
        op,
        (r) => rangeOf(m, r),
        (x): x is null => x === null,
      );
  }
}

/** The live entries but `reverting`, one group per call, in the order they were applied. */
function groups(entries: readonly SheetProposalEntry[], reverting: readonly OpId[]) {
  const out = new Map<CallId, SheetProposalEntry[]>();
  for (const e of [...entries].sort((a, b) => a.op - b.op))
    if (e.state === "live" && !reverting.includes(e.op))
      out.set(e.call, [...(out.get(e.call) ?? []), e]);
  return [...out.values()];
}

export type OpsContextOf = (
  view: SheetView,
  call: SheetCall,
  firstOp: OpId,
  draft: number,
) => SheetOpsContext;

export async function replaySheet(
  view: SheetView,
  reverting: readonly OpId[],
  _ctx: ApplyContext,
  opsContext: OpsContextOf,
): Promise<ReplayResult<SheetState, "xlsx">> {
  const history = coordinatesOf(view);
  const classes = view.state.model.styles;
  let state: SheetState = {
    ...view.base,
    model: numberedAs(view.base.model, classes),
    engine: new Map(),
    turn: NO_TURN,
    facts: null,
    reverting: [],
  };
  const replayed: DraftCoordinates[] = [];
  for (const group of groups(view.entries, reverting)) {
    const first = group[0];
    if (first === undefined) continue;
    const draft = (replayed.length + 1) as DraftRev;
    const mover: Mover = {
      line: (sheet, axis, n) =>
        place(trace(n, sheet, axis, first.source.base, history), sheet, axis, replayed),
    };
    const formula = formulaMover(mover, sheetsAt(view, first.source.base));
    const ops = group.map((e) => {
      const op = moveOp(mover, e.source.sheet);
      return op === null ? null : formulasMoved(op, formula);
    });
    const failed = group.map((e) => e.op);
    if (ops.some((o) => o === null)) return { ok: false, failed };
    const call: SheetCall = {
      tool: "sheet.set",
      batch: { base: (draft - 1) as DraftRev, ops: ops as SheetOp[] },
      sent: [],
      revert: null,
      input: {},
      landed: [],
    };
    const replayView: SheetView = {
      ...view,
      state,
      draft: (draft - 1) as DraftRev,
      history: replayed.map((c) => ({ draft: c.draft, changed: [], coordinates: c })),
    };
    const r = await composeBatch(
      state,
      call.batch.ops,
      opsContext(replayView, call, first.op, draft),
      classes,
    );
    if (!r.ok) return { ok: false, failed };
    replayed.push({ ...r.effect.coordinates, draft });
    state = {
      ...state,
      ...r.next,
      engine: r.engine,
      turn: carried(state.turn, r.effect, r.facts.grown, call.batch.ops),
      facts: null,
    };
  }
  const entries = view.entries.map((e) =>
    reverting.includes(e.op) ? { ...e, state: "reverted" as const } : e,
  );
  return { ok: true, state: { ...state, reverting: [...reverting] }, entries };
}
