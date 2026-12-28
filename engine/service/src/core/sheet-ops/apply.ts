// The phases of a batch of cell and sheet operations: cell items, then sheet items, then recalculation, the
// calculation chain and the effect. Every guard runs before anything is written, so a refusal writes nothing. A whole
// save runs these with the line items of core/refs and the tab items of tabs/ between them (session/sheet/phases.ts);
// the save, the reopen and verifySheetEffect are the kernel's.
import type {
  CellInput,
  OpenDocument,
  RecalcFacts,
  RefusalReason,
  SheetEffect,
  SheetReceiptNote,
  ShownCell,
} from "@agentic-office/contracts";
import type { CellAt, OpId, SheetKey, StyleClassId } from "@agentic-office/types";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { readWorkbook, type WorkbookModel } from "../sml/index.ts";
import { StringTable, StyleWriter, writeCells, type EngineWrites } from "../sheet-write/index.ts";
import { circularRefusal } from "./circular.ts";
import {
  addressAt,
  sheetOf,
  shownAt,
  sizeOf,
  type CellWrite,
  type PlanContext,
  type Planned,
} from "./context.ts";
import { departureChanges } from "./departures.ts";
import { planFill } from "./fill.ts";
import { secondValidation } from "./one-validation.ts";
import { grownNote, rulesEdits, withGrowths, type RuleGrowth } from "./fill-rules.ts";
import { planFormat } from "./format.ts";
import { planSet } from "./set.ts";
import { settle } from "./settle.ts";
import { planTab } from "./sheets.ts";
import type { CellOp, SheetCellOp, SheetDraft, SheetOpsContext } from "./types.ts";

export interface CellFact {
  readonly op: OpId;
  readonly at: string;
  readonly before: ShownCell;
  readonly after: ShownCell;
  readonly style: StyleClassId;
  readonly how: "written" | "filled";
}

export type SheetOpsOutcome =
  | {
      readonly ok: true;
      readonly next: SheetDraft;
      readonly effect: SheetEffect;
      /** What recalculation wrote, which verifySheetEffect compares with the reopened file. */
      readonly engine: EngineWrites;
      readonly notes: readonly SheetReceiptNote[];
      readonly cells: readonly CellFact[];
      readonly recalc: RecalcFacts;
      readonly departures: { readonly added: readonly string[]; readonly fixed: readonly string[] };
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

const MAX_CELLS = 5_000;
const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});
const refused = (reason: RefusalReason, index: number | null): SheetOpsOutcome => ({
  ok: false,
  reason,
  index,
});

function sizeOfOp(op: SheetCellOp): number {
  switch (op.op) {
    case "set_cells":
      return op.items.reduce((n, i) => n + sizeOf(i.at), 0);
    case "fill":
      return op.fills.reduce((n, f) => n + sizeOf(f.range), 0);
    case "format":
      return op.targets.reduce((n, t) => n + sizeOf(t.range), 0);
    case "add_sheet":
    case "hide_sheet":
    case "unhide_sheet":
    case "open_sheet":
      return 0;
  }
}

function plan(ctx: PlanContext, op: CellOp, id: OpId): Planned {
  switch (op.op) {
    case "set_cells":
      return planSet(ctx, op, id);
    case "fill":
      return planFill(ctx, op, id);
    case "format":
      return planFormat(ctx, op, id);
  }
}

const NO_CHANGE = {
  set_cells: "same_text",
  fill: "already_filled",
  format: "already_formatted",
} as const;

/** The op changes no cell: every write leaves the input and the xf as they are. */
function idle(model: WorkbookModel, writes: readonly CellWrite[]): boolean {
  return writes.every((w) => {
    const c = sheetOf(model, w.at.sheet)?.cells.get(w.at.row, w.at.col);
    const input: CellInput = c?.input ?? { kind: "empty" };
    const same = w.input === undefined || JSON.stringify(w.input) === JSON.stringify(input);
    return same && (c?.xf ?? 0) === w.xf;
  });
}

interface CellPhase {
  readonly writes: readonly CellWrite[];
  readonly styles: StyleWriter;
  readonly rules: readonly RuleGrowth[];
}

function planCells(
  ctx: SheetOpsContext,
  draft: SheetDraft,
  ops: readonly SheetCellOp[],
  notes: SheetReceiptNote[],
): CellPhase | SheetOpsOutcome {
  const styles = new StyleWriter(draft.doc, draft.model);
  let rules: readonly RuleGrowth[] = [];
  /** Each rule's op, and its place in it. */
  const ruled = new Map<RuleGrowth, { readonly index: number; readonly k: number }>();
  const pc: PlanContext = {
    ...(ctx.writesSpills === true ? { writesSpills: true } : {}),
    doc: draft.doc,
    model: draft.model,
    base: ctx.base,
    classes: ctx.classes,
    expectOptional: ctx.expectOptional,
    styles,
    notes,
    rulesBefore: () => rules,
  };
  const total = ops.reduce((n, op) => n + sizeOfOp(op), 0);
  if (total > MAX_CELLS)
    return refused(
      { code: "limit_exceeded", limit: "cells_per_call", max: MAX_CELLS, got: total },
      null,
    );
  const writes: CellWrite[] = [];
  const owner = new Map<string, number>();
  for (const [i, op] of ops.entries()) {
    if (op.op !== "set_cells" && op.op !== "fill" && op.op !== "format") continue;
    const p = plan(pc, op, (ctx.firstOp + i) as OpId);
    if (!p.ok) return refused(p.reason, i);
    rules = withGrowths(rules, p.rules ?? []);
    p.rules?.forEach((r, k) => ruled.set(r, { index: i, k }));
    if (idle(draft.model, p.writes))
      return refused({ code: "no_change", index: i, why: NO_CHANGE[op.op] }, i);
    for (const w of p.writes) {
      const key = `${String(w.at.sheet)}!${w.at.row},${w.at.col}`;
      const first = owner.get(key);
      if (first !== undefined) {
        const problem = `${addressAt(draft.model, w.at)} is written by ops ${first} and ${i}`;
        return refused(
          {
            code: "invalid_input",
            issues: [
              {
                path: `ops[${i}]`,
                problem,
                expected: "each cell written once in a call",
                didYouMean: null,
              },
            ],
          },
          i,
        );
      }
      owner.set(key, i);
      writes.push(w);
    }
  }
  const second = secondValidation(draft.model, rules, (r) => `rules[${ruled.get(r)?.k ?? 0}]`);
  if (second !== null) return refused(second.reason, ruled.get(second.rule)?.index ?? null);
  notes.push(...rules.map((r) => grownNote(draft.model, r)));
  return { writes, styles, rules };
}

/** The draft with every cell write placed: worksheet parts, shared strings and styles. */
function writePhase(
  draft: SheetDraft,
  phase: CellPhase,
): { doc: OpenDocument; edits: PartEdit[] } | RefusalReason {
  if (phase.writes.length === 0) return { doc: draft.doc, edits: [] };
  const strings = new StringTable(draft.doc, draft.model);
  const changes = phase.writes.map((w) => ({
    at: w.at,
    xf: w.xf,
    ...(w.content === undefined ? {} : { content: w.content }),
  }));
  const edits: PartEdit[] = writeCells(draft.doc, draft.model, changes, strings);
  for (const e of [strings.edit(), phase.styles.edit()]) if (e !== null) edits.push(e);
  const r = replaceParts(draft.doc, edits);
  if (!r.ok) return fault(`cell_write: ${r.refusal.reason}: ${r.refusal.detail}`);
  const ruled = rulesEdits(r.doc, draft.model, phase.rules);
  if (ruled.length === 0) return { doc: r.doc, edits };
  const g = replaceParts(r.doc, ruled);
  return g.ok
    ? { doc: g.doc, edits: [...edits, ...ruled] }
    : fault(`rule_write: ${g.refusal.reason}: ${g.refusal.detail}`);
}

function reread(doc: OpenDocument): WorkbookModel | RefusalReason {
  const r = readWorkbook(doc);
  return r.ok ? r.model : fault(`reread: ${r.refusal.reason}: ${r.refusal.detail}`);
}

interface TabPhase {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
  readonly edits: PartEdit[];
  readonly added: SheetKey[];
}

function tabPhase(
  doc: OpenDocument,
  model: WorkbookModel,
  ops: readonly SheetCellOp[],
): TabPhase | SheetOpsOutcome {
  let state: TabPhase = { doc, model, edits: [], added: [] };
  for (const [i, op] of ops.entries()) {
    if (op.op === "set_cells" || op.op === "fill" || op.op === "format") continue;
    const p = planTab(state.doc, state.model, op);
    if (!p.ok)
      return refused(p.reason.code === "no_change" ? { ...p.reason, index: i } : p.reason, i);
    const r = replaceParts(state.doc, p.edits);
    if (!r.ok) return refused(fault(`sheet_write: ${r.refusal.reason}: ${r.refusal.detail}`), i);
    const m = reread(r.doc);
    if ("code" in m) return refused(m, i);
    state = {
      doc: r.doc,
      model: m,
      edits: [...state.edits, ...p.edits],
      added: p.added === null ? state.added : [...state.added, p.added],
    };
  }
  return state;
}

/** Applies the cell and sheet operations to a draft: all, or none with the refusal of the first that cannot apply. */
export async function applySheetOps(
  draft: SheetDraft,
  ops: readonly SheetCellOp[],
  ctx: SheetOpsContext,
): Promise<SheetOpsOutcome> {
  const notes: SheetReceiptNote[] = [];
  const cells = planCells(ctx, draft, ops, notes);
  if ("ok" in cells) return cells;
  const written = writePhase(draft, cells);
  if ("code" in written) return refused(written, null);
  const afterCells = written.doc === draft.doc ? draft.model : reread(written.doc);
  if ("code" in afterCells) return refused(afterCells, null);
  const tabs = tabPhase(written.doc, afterCells, ops);
  if ("ok" in tabs) return tabs;
  const formulas = cells.writes.filter((w) => w.content?.kind === "formula").map((w) => w.at);
  const circular = circularRefusal(tabs.model, formulas);
  if (circular !== null) return refused(circular, null);
  const settled = await settle(ctx, draft, { doc: tabs.doc, model: tabs.model }, cells.writes);
  if ("code" in settled) return refused(settled, null);
  if (settled.chainDropped) notes.push({ note: "calc_chain_removed" });
  const next = settled.next;
  const effect: SheetEffect = {
    format: "xlsx",
    cells: cells.writes.map((w) => ({
      op: w.op,
      at: w.at,
      input: w.input ?? inputOf(draft.model, w.at),
      xf: w.xf,
    })),
    coordinates: {
      draft: ctx.draft,
      shifts: [],
      renames: [],
      added: tabs.added,
      removed: [],
      by: ctx.actor,
    },
    recalculated: settled.recalculated,
    parts: [
      ...new Set(
        [...written.edits, ...tabs.edits, ...settled.edits]
          .map((e) => e.part)
          .concat(settled.removed),
      ),
    ],
  };
  const facts = cells.writes.map((w): CellFact => {
    const after = shownAt(next.model, sheetOf(next.model, w.at.sheet) ?? never(w.at), w.at);
    const before = shownAt(draft.model, sheetOf(draft.model, w.at.sheet) ?? never(w.at), w.at);
    return {
      op: w.op,
      at: addressAt(next.model, w.at),
      before,
      after,
      style: after.style,
      how: w.how,
    };
  });
  return {
    ok: true,
    next,
    effect,
    engine: settled.engine,
    notes,
    cells: facts,
    recalc: settled.facts,
    departures: departureChanges(
      draft.model,
      next.model,
      cells.writes.map((w) => w.at),
    ),
  };
}

function inputOf(model: WorkbookModel, at: CellAt): CellInput {
  return sheetOf(model, at.sheet)?.cells.get(at.row, at.col)?.input ?? { kind: "empty" };
}

function never(at: CellAt): never {
  throw new RangeError(`sheet ${String(at.sheet)} left the workbook`);
}
