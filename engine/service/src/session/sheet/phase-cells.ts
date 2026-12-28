// Phase 3 of a batch: set_cells, fill and format at their addresses, planned with the core's cell planners against
// the draft the batch applies to, each op numbered by its place in the whole batch, then written in one pass. At most
// 5,000 cells a call; an op that changes no cell is no_change; a cell two items write is invalid input. A whole save
// (DocPolicy.wholeSave) has no cap, and its format ops lay their looks onto the batch's earlier writes.
import type { CellInput, RefusalReason, SheetReceiptNote } from "@agentic-office/contracts";
import type {
  CellAt,
  FillFormula,
  FormatCells,
  OpId,
  SetCells,
  SheetKey,
  SheetOp,
  ValueInput,
} from "@agentic-office/types";
import { replaceParts, type PartEdit } from "../../core/opc/index.ts";
import {
  addressAt,
  sheetOf,
  sizeOf,
  type CellWrite,
  type LineWrite,
  type PlanContext,
  type Planned,
} from "../../core/sheet-ops/context.ts";
import { lookAdded, type LookBeside } from "../../core/sheet-ops/added-looks.ts";
import { planFill } from "../../core/sheet-ops/fill.ts";
import { secondValidation } from "../../core/sheet-ops/one-validation.ts";
import { grownNote, rulesEdits, withGrowths, type RuleGrowth } from "../../core/sheet-ops/fill-rules.ts";
import { cellsFormatted, planFormat } from "../../core/sheet-ops/format.ts";
import type { SheetDraft, SheetOpsContext } from "../../core/sheet-ops/index.ts";
import { planSet } from "../../core/sheet-ops/set.ts";
import { tablesComing } from "../../core/sheet-ops/tables.ts";
import { StringTable, StyleWriter, writeCells } from "../../core/sheet-write/index.ts";
import { lineLooksEdits } from "../../core/sheet-write/line-looks.ts";
import { readWorkbook } from "../../core/sml/index.ts";

export type CellOp = SetCells | FillFormula | FormatCells;
export const isCellOp = (op: SheetOp): op is CellOp =>
  op.op === "set_cells" || op.op === "fill" || op.op === "format";

const MAX_CELLS = 5_000;
const NO_CHANGE = {
  set_cells: "same_text",
  fill: "already_filled",
  format: "already_formatted",
} as const;

export interface CellPlan {
  readonly writes: readonly CellWrite[];
  /** The looks the batch's formats give whole rows and columns, one a line. */
  readonly lines: readonly LineWrite[];
  readonly styles: StyleWriter;
  /** The conditional formats and validations the batch's fills carry. */
  readonly rules: readonly RuleGrowth[];
  /** The cells of columns the save adds to a table that took the look beside them, at the draft's addresses. */
  readonly beside: readonly LookBeside[];
  /** The batch places of format ops whose cells were already so: no_change unless their layout changes. */
  readonly idle: readonly number[];
}
type Failed = {
  readonly reason: RefusalReason;
  readonly index: number | null;
  readonly also?: readonly RefusalReason[] | undefined;
};

function cellCount(op: CellOp): number {
  switch (op.op) {
    case "set_cells":
      return op.items.reduce((n, i) => n + sizeOf(i.at), 0);
    case "fill":
      return op.fills.reduce((n, f) => n + sizeOf(f.range), 0);
    case "format":
      return op.targets.reduce((n, t) => n + cellsFormatted(t), 0);
  }
}

/** A format op that also sets widths, panes or printing: whether it changed anything is the layout phase's to say. */
export const setsLayout = (op: CellOp): boolean =>
  op.op === "format" &&
  (op.freeze !== undefined ||
    op.lines !== undefined ||
    op.print !== undefined ||
    op.targets.some((t) => t.width !== undefined || t.table !== undefined));

function planOne(ctx: PlanContext, op: CellOp, id: OpId): Planned {
  switch (op.op) {
    case "set_cells":
      return planSet(ctx, op, id);
    case "fill":
      return planFill(ctx, op, id);
    case "format":
      return planFormat(ctx, op, id);
  }
}

/** The op changes no cell and no line: every write leaves the input and the xf as they are. */
function idle(draft: SheetDraft, p: Extract<Planned, { ok: true }>): boolean {
  const cells = p.writes.every((w) => {
    const c = sheetOf(draft.model, w.at.sheet)?.cells.get(w.at.row, w.at.col);
    const input: CellInput = c?.input ?? { kind: "empty" };
    const same = w.input === undefined || JSON.stringify(w.input) === JSON.stringify(input);
    return same && (c?.xf ?? 0) === w.xf;
  });
  return (
    cells &&
    (p.lines ?? []).every((l) => {
      const s = sheetOf(draft.model, l.line.sheet);
      return ((l.line.axis === "rows" ? s?.rows : s?.cols)?.get(l.line.n)?.xf ?? 0) === l.xf;
    })
  );
}

const FIELD = { set_cells: "cells", fill: "fills", format: "targets" } as const;

/** The items of `op` that write `at`, as the wire names them: "cells[1]", "fills[0]", "targets[2]". */
function itemsAt(op: CellOp, at: CellAt): string[] {
  const ranges =
    op.op === "set_cells"
      ? op.items.map((i) => i.at)
      : op.op === "fill"
        ? op.fills.map((f) => f.range)
        : op.targets.map((t) => t.range);
  return ranges.flatMap((r, i) =>
    at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right
      ? [`${FIELD[op.op]}[${i}]`]
      : [],
  );
}

/** What the batch's set_cells ops write in a cell. */
function typedAt(ops: readonly { readonly op: CellOp }[], at: CellAt): ValueInput | undefined {
  const items = ops.flatMap(({ op }) => (op.op === "set_cells" ? op.items : []));
  const own = items.find(
    ({ at: r }) =>
      r.sheet === at.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right,
  );
  return own?.values === undefined ? own?.value : own.values[at.row - own.at.top]?.[at.col - own.at.left];
}

type Owner = { readonly op: CellOp; readonly index: number };

/** A cell two items write, named by both items; two ops of one batch, by their places in it. */
function twice(model: SheetDraft["model"], at: CellAt, first: Owner, o: Owner): RefusalReason {
  const [a, b] = first.index === o.index ? itemsAt(o.op, at) : [];
  const [x, y] =
    a === undefined || b === undefined ? [`ops[${first.index}]`, `ops[${o.index}]`] : [a, b];
  return {
    code: "invalid_input",
    issues: [
      {
        path: y,
        problem: `${x} and ${y} both write ${addressAt(model, at)}`,
        expected: "each cell written once in a call",
        didYouMean: null,
      },
    ],
  };
}

const keyOf = (c: CellAt): string => `${String(c.sheet)}!${c.row},${c.col}`;

/** The batch's writes so far, one a cell, with the op that wrote each and its place in `writes`. */
interface Placed {
  readonly writes: CellWrite[];
  readonly owner: Map<string, Owner & { readonly k: number }>;
}

/**
 * The op's writes put among the batch's. A cell an earlier op wrote is invalid input, but in a whole save a format
 * op's look goes onto the earlier write, which keeps its content and its op.
 */
function place(
  draft: SheetDraft,
  at: Placed,
  o: Owner,
  ws: readonly CellWrite[],
  whole: boolean,
): Failed | null {
  for (const w of ws) {
    const key = keyOf(w.at);
    const first = at.owner.get(key);
    const earlier = at.writes[first?.k ?? -1];
    if (first !== undefined && earlier !== undefined && whole && o.op.op === "format")
      at.writes[first.k] = { ...earlier, xf: w.xf };
    else if (first !== undefined)
      return { reason: twice(draft.model, w.at, first, o), index: o.index };
    else at.owner.set(key, { ...o, k: at.writes.push(w) - 1 });
  }
  return null;
}

export function cellPhase(
  draft: SheetDraft,
  ops: readonly { readonly op: CellOp; readonly id: OpId; readonly index: number }[],
  ctx: SheetOpsContext,
  notes: SheetReceiptNote[],
): CellPlan | Failed {
  const styles = new StyleWriter(draft.doc, draft.model);
  const whole = ctx.wholeSave === true;
  const at: Placed = { writes: [], owner: new Map() };
  // A later op's look on a line replaces an earlier one's, which it started from.
  const lines = new Map<string, LineWrite>();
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
    everyRefusal: whole,
    ...(whole
      ? {
          xfBefore: (c: CellAt) => at.writes[at.owner.get(keyOf(c))?.k ?? -1]?.xf,
          writtenBefore: (s: SheetKey) => at.writes.flatMap((w) => (w.at.sheet === s ? [w.at] : [])),
          holdsBefore: (c: CellAt) => {
            const content = at.writes[at.owner.get(keyOf(c))?.k ?? -1]?.content;
            return content === undefined ? undefined : content.kind !== "empty";
          },
        }
      : {}),
    linesBefore: () => [...lines.values()],
    rulesBefore: () => rules,
    tablesComing: tablesComing(
      draft.model,
      ops.flatMap(({ op }) =>
        op.op === "format"
          ? op.targets.flatMap(({ table, range }) => (table === undefined ? [] : [{ table, range }]))
          : [],
      ),
      (c) => typedAt(ops, c),
    ),
  };
  const total = ops.reduce((n, o) => n + cellCount(o.op), 0);
  if (total > MAX_CELLS && !whole)
    return {
      reason: { code: "limit_exceeded", limit: "cells_per_call", max: MAX_CELLS, got: total },
      index: null,
    };
  const quiet: number[] = [];
  // A save's cells in a column it adds to a table take the table's look before a format line of the save gives theirs.
  const beside: LookBeside[] = [];
  let dressed = 0;
  const dress = (): void => {
    if (whole && dressed < at.writes.length) for (const x of lookAdded(pc, at.writes, dressed)) beside.push(x);
    dressed = at.writes.length;
  };
  for (const o of ops) {
    if (o.op.op === "format") dress();
    const p = planOne(pc, o.op, o.id);
    if (!p.ok) return { reason: p.reason, index: o.index, also: p.also };
    rules = withGrowths(rules, p.rules ?? []);
    p.rules?.forEach((r, k) => ruled.set(r, { index: o.index, k }));
    // A format op that moves a rule changes the sheet though it writes no cell.
    const still = idle(draft, p) && (p.rules ?? []).length === 0;
    if (still && setsLayout(o.op)) quiet.push(o.index);
    else if (still)
      return {
        reason: { code: "no_change", index: o.index, why: NO_CHANGE[o.op.op] },
        index: o.index,
      };
    const clash = place(draft, at, o, p.writes, whole);
    if (clash !== null) return clash;
    for (const l of p.lines ?? [])
      lines.set(`${String(l.line.sheet)}|${l.line.axis}|${l.line.n}`, l);
  }
  dress();
  const second = secondValidation(draft.model, rules, (r) => `rules[${ruled.get(r)?.k ?? 0}]`);
  if (second !== null) return { reason: second.reason, index: ruled.get(second.rule)?.index ?? null };
  notes.push(...rules.map((r) => grownNote(draft.model, r)));
  return { writes: at.writes, lines: [...lines.values()], styles, rules, beside, idle: quiet };
}

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/** The draft with every planned cell write placed: worksheet parts, shared strings and styles. */
export function cellsWritten(
  draft: SheetDraft,
  plan: CellPlan,
): { readonly book: SheetDraft; readonly edits: readonly PartEdit[] } | RefusalReason {
  if (plan.writes.length === 0 && plan.rules.length === 0 && plan.lines.length === 0)
    return { book: draft, edits: [] };
  const strings = new StringTable(draft.doc, draft.model);
  const changes = plan.writes.map((w) => ({
    at: w.at,
    xf: w.xf,
    ...(w.content === undefined ? {} : { content: w.content }),
  }));
  const edits: PartEdit[] = writeCells(draft.doc, draft.model, changes, strings);
  for (const e of [strings.edit(), plan.styles.edit()]) if (e !== null) edits.push(e);
  const c = replaceParts(draft.doc, edits);
  if (!c.ok) return fault(`cell_write: ${c.refusal.reason}: ${c.refusal.detail}`);
  const looked = lineLooksEdits(c.doc, draft.model, plan.lines);
  const r = looked.length === 0 ? c : replaceParts(c.doc, looked);
  if (!r.ok) return fault(`line_write: ${r.refusal.reason}: ${r.refusal.detail}`);
  for (const x of looked) edits.push(x);
  const ruled = rulesEdits(r.doc, draft.model, plan.rules);
  const g = ruled.length === 0 ? r : replaceParts(r.doc, ruled);
  if (!g.ok) return fault(`rule_write: ${g.refusal.reason}: ${g.refusal.detail}`);
  const m = readWorkbook(g.doc);
  if (!m.ok) return fault(`reread: ${m.refusal.reason}: ${m.refusal.detail}`);
  return { book: { doc: g.doc, model: m.model }, edits: [...edits, ...ruled] };
}
