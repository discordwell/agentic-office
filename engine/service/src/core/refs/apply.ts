// Insert and delete rows and columns: the batch's line items planned and checked for overlap, applied by phase4, the
// new lines filled by phase5, then core/sheet-ops' settle recalculates, with every formula a shift rewrote among its
// seeds, and drops the calculation chain. All or none: a refusal anywhere returns the refusal and no draft. A whole
// save runs these phases through session/sheet/phases.ts; the save, the reopen and verifySheetEffect are the kernel's.
// ctx.trusted takes addresses of the draft the batch applies to.
import type { CellInput, LineShift, SheetEffect } from "@agentic-office/contracts";
import type { CellAt, PartName } from "@agentic-office/types";
import type { CellFact, SheetDraft, SheetOpsContext } from "../sheet-ops/index.ts";
import { askedAt } from "../calc/index.ts";
import { addressAt, shownAt, type CellWrite } from "../sheet-ops/context.ts";
import { circularRefusal } from "../sheet-ops/circular.ts";
import { departureChanges } from "../sheet-ops/departures.ts";
import { settle } from "../sheet-ops/settle.ts";
import type { NewCell } from "./fill.ts";
import { oneFormula } from "./one-formula.ts";
import { cellBefore, cellThrough, planLines, type LineOp } from "./plan.ts";
import { blocksOf, phase4, phase5, refused, type Done, type LineOpsOutcome } from "./phases.ts";
import type { Change } from "./span.ts";
import type { HolderBook } from "./types.ts";

export type { LineOp } from "./plan.ts";
export type { LineOpsOutcome } from "./phases.ts";

const keyOf = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/** The formulas whose values a change may move, the recalculation's seeds: those a shift rewrote and resized, and
 * those reading a range a change reached through a line, a name or a table; where the batch leaves them. Apart, those
 * whose value may follow their place, and the cells the effect declares: the formulas rule 6 grew, and the data tables
 * whose input cells moved. */
export function rewrittenCells(done: readonly Done[]): { all: CellAt[]; placed: CellAt[]; grown: CellAt[] } {
  const changes: Change[] = done.map((d) => d.change);
  const all = new Map<string, CellAt>();
  const placed = new Map<string, CellAt>();
  const grown = new Map<string, CellAt>();
  done.forEach((d, k) => {
    const later = changes.slice(k + 1);
    for (const r of d.readers) {
      const at = cellThrough(r, changes.slice(k));
      if (at !== null) all.set(keyOf(at), at);
    }
    for (const c of d.rw.cells) {
      const at = cellThrough(c.at, later);
      if (at === null) continue;
      if (c.seed) all.set(keyOf(at), at);
      if (c.placed) placed.set(keyOf(at), at);
      if (c.grown) grown.set(keyOf(at), at);
    }
    for (const c of d.rw.declared) {
      const at = cellThrough(c, later);
      if (at !== null) grown.set(keyOf(at), at);
    }
  });
  return { all: [...all.values()], placed: [...placed.values()], grown: [...grown.values()] };
}

export interface Declared {
  readonly op: CellWrite["op"];
  readonly at: CellAt;
  readonly input: CellInput;
  readonly xf: CellWrite["xf"];
}

export function declared(
  book: HolderBook,
  made: readonly NewCell[],
  payload: readonly CellWrite[],
  grown: readonly CellAt[],
  done: readonly Done[],
): Declared[] {
  const out = new Map<string, Declared>();
  for (const m of made) out.set(keyOf(m.at), { op: m.op, at: m.at, input: m.input, xf: m.xf });
  for (const w of payload)
    out.set(keyOf(w.at), { op: w.op, at: w.at, input: w.input ?? { kind: "empty" }, xf: w.xf });
  const op = done[0]?.change.op;
  for (const at of grown) {
    const c = book.model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
    if (c !== undefined && op !== undefined && !out.has(keyOf(at)))
      out.set(keyOf(at), { op, at, input: c.input, xf: c.xf });
  }
  return [...out.values()];
}

export function factsOf(
  before: HolderBook,
  after: HolderBook,
  made: readonly NewCell[],
  payload: readonly CellWrite[],
): CellFact[] {
  const cells: { op: CellWrite["op"]; at: CellAt; how: "written" | "filled" }[] = [
    ...made
      .filter((m) => m.how === "filled")
      .map((m) => ({ op: m.op, at: m.at, how: "filled" as const })),
    ...payload.map((w) => ({ op: w.op, at: w.at, how: "written" as const })),
  ];
  return cells.flatMap((c) => {
    const s = after.model.sheets.find((x) => x.key === c.at.sheet);
    const was = before.model.sheets.find((x) => x.key === c.at.sheet);
    if (s === undefined || was === undefined) return [];
    const now = shownAt(after.model, s, c.at);
    return [
      {
        op: c.op,
        at: addressAt(after.model, c.at),
        before: shownAt(before.model, was, c.at),
        after: now,
        style: now.style,
        how: c.how,
      },
    ];
  });
}

export async function applyLineOps(
  draft: SheetDraft,
  ops: readonly LineOp[],
  ctx: SheetOpsContext,
): Promise<LineOpsOutcome> {
  const planned = planLines(ops, ctx.firstOp);
  if (!Array.isArray(planned)) return refused(planned, null);
  const p4 = phase4(draft, planned, ctx);
  if (!("done" in p4)) return p4;
  const p5 = phase5(p4.book, blocksOf(p4.book, p4.done), ctx, p4.notes, oneFormula(draft, p4.book, p4.done));
  if (!("made" in p5)) return p5;
  const formulas = [
    ...p5.made.filter((m) => m.change.content?.kind === "formula").map((m) => m.at),
    ...p5.payload.filter((w) => w.content?.kind === "formula").map((w) => w.at),
  ];
  const circular = circularRefusal(p5.book.model, formulas);
  if (circular !== null) return refused(circular, null);
  const changes: Change[] = p4.done.map((d) => d.change);
  const trusted = askedAt(ctx.trusted, (at) => cellBefore(at, changes));
  const re = rewrittenCells(p4.done);
  const writes: CellWrite[] = [
    ...p5.made.flatMap((m): CellWrite[] =>
      m.change.content === undefined
        ? []
        : [
            {
              op: m.op,
              at: m.at,
              content: m.change.content,
              input: m.input,
              xf: m.xf,
              how: "filled",
            },
          ],
    ),
    ...p5.payload,
  ];
  const moved = { placed: re.placed, was: (at: CellAt) => cellBefore(at, changes) };
  const settled = await settle({ ...ctx, trusted }, draft, p5.book, writes, { rewritten: re.all, moved });
  if ("code" in settled) return refused(settled, null);
  if (settled.chainDropped) p4.notes.push({ note: "calc_chain_removed" });
  const next = settled.next;
  const shifts: LineShift[] = changes.map((c, k) => ({
    sheet: c.sheet,
    axis: c.axis,
    at: c.at,
    delta: c.delta,
    op: p4.done[k]?.change.op ?? ctx.firstOp,
  }));
  const parts = new Set<PartName>([
    ...p4.done.flatMap((d) => [...d.edits.map((e) => e.part), ...d.parts]),
    ...p5.edits.map((e) => e.part),
    ...settled.edits.map((e) => e.part),
    ...settled.removed,
  ]);
  const effect: SheetEffect = {
    format: "xlsx",
    cells: declared(p5.book, p5.made, p5.payload, re.grown, p4.done),
    coordinates: { draft: ctx.draft, shifts, renames: [], added: [], removed: [], by: ctx.actor },
    recalculated: settled.recalculated,
    parts: [...parts],
  };
  const touched = [...p5.made.map((m) => m.at), ...p5.payload.map((w) => w.at)];
  return {
    ok: true,
    next,
    effect,
    engine: settled.engine,
    notes: p4.notes,
    cells: factsOf(p4.book, next, p5.made, p5.payload),
    recalc: settled.facts,
    departures: departureChanges(p4.book.model, next.model, touched),
    structure: p4.done.map((d) => d.fact),
  };
}
