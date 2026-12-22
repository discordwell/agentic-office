// Every address names the draft the batch applies to, whatever the items before it do, so the draft a batch makes
// does not depend on the order its items were sent in. All or none: any refusal returns before a byte is kept.
import type {
  CellInput,
  RefusalReason,
  SheetChartFact,
  SheetEffect,
  SheetNoteFact,
  SheetReceiptNote,
} from "@agentic-office/contracts";
import type {
  CellAt,
  ChartOp,
  FormatCells,
  OpId,
  PartName,
  SetNotes,
  SheetOp,
} from "@agentic-office/types";
import { signerOf } from "../../core/comments/look.ts";
import { declared, rewrittenCells } from "../../core/refs/apply.ts";
import { oneFormula } from "../../core/refs/one-formula.ts";
import { blocksOf, phase4, phase5, type LineOpsOutcome } from "../../core/refs/phases.ts";
import { cellBefore, cellThrough, planLines, type LineOp } from "../../core/refs/plan.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import { refreshCaches } from "../../core/sheet-ops/chart-caches.ts";
import { applyCharts, type ChartsDone } from "../../core/sheet-ops/charts.ts";
import { applyNotes, type NotesDone } from "../../core/sheet-ops/notes.ts";
import { circularRefusal } from "../../core/sheet-ops/circular.ts";
import { cutTexts } from "../../core/sheet-ops/cut-text.ts";
import { addressAt, sheetOf, type CellWrite } from "../../core/sheet-ops/context.ts";
import type { SheetDraft, SheetOpsContext } from "../../core/sheet-ops/index.ts";
import { settle } from "../../core/sheet-ops/settle.ts";
import { tabSteps } from "../../core/sheet-ops/tabs/index.ts";
import type { EngineWrites } from "../../core/sheet-write/index.ts";
import type { StyleTable } from "../../core/sml/index.ts";
import { numberedAs } from "./classes.ts";
import { besideNote } from "./beside-note.ts";
import { factsOfBatch, type BatchFacts, type LinePhase } from "./batch-facts.ts";
import { cellPhase, cellsWritten, isCellOp } from "./phase-cells.ts";
import { layoutPhase, tablesFirst, type FormatAt } from "./phase-layout.ts";
import { addHideUnhide, isEditTab, takesDefaultOf, withCopies, type TabPhaseOut } from "./phase-tabs.ts";

export type { BatchFacts } from "./batch-facts.ts";

export type Composed =
  | {
      readonly ok: true;
      readonly next: SheetDraft;
      readonly effect: SheetEffect;
      readonly engine: EngineWrites;
      readonly facts: BatchFacts;
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };
type Failed = Extract<Composed, { ok: false }>;

const refused = (reason: RefusalReason, index: number | null): Failed => ({ ok: false, reason, index });
const isLine = (op: SheetOp): op is LineOp => op.op === "insert" || op.op === "delete";
const isFormat = (op: SheetOp): op is FormatCells => op.op === "format";
const isChart = (op: SheetOp): op is ChartOp =>
  op.op === "add_chart" || op.op === "edit_chart" || op.op === "delete_chart";
const isNotes = (op: SheetOp): op is SetNotes => op.op === "set_notes";
const keyOf = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

interface Numbered<T> {
  readonly op: T;
  readonly id: OpId;
  readonly index: number;
}
function pick<T extends SheetOp>(
  ops: readonly SheetOp[],
  first: OpId,
  is: (o: SheetOp) => o is T,
): Numbered<T>[] {
  const out: Numbered<T>[] = [];
  ops.forEach((op, index) => {
    if (is(op)) out.push({ op, id: (first + index) as OpId, index });
  });
  return out;
}

/** phase4 and phase5 return a refusal as the line operations' outcome type, which is never an applied one there. */
const failedOf = (o: LineOpsOutcome): Failed =>
  o.ok ? refused({ code: "core_fault", guard: "post_write_check", id: "line_phase" }, null) : o;

/** Phases 4 and 5: the core's line operations (core/refs), each numbered by its place in the whole batch. */
function linePhase(
  book: SheetDraft,
  lines: readonly Numbered<LineOp>[],
  ctx: SheetOpsContext,
  notes: SheetReceiptNote[],
): LinePhase | Failed {
  const planned = planLines(
    lines.map((l) => l.op),
    0 as OpId,
  );
  if (!Array.isArray(planned)) return refused(planned, null);
  const renumbered = planned.map((p) => {
    const l = lines[p.change.index];
    return l === undefined ? p : { ...p, change: { ...p.change, op: l.id, index: l.index } };
  });
  const p4 = phase4(book, renumbered, ctx);
  if (!("done" in p4)) return failedOf(p4);
  notes.push(...p4.notes);
  const p5 = phase5(p4.book, blocksOf(p4.book, p4.done), ctx, notes, oneFormula(book, p4.book, p4.done));
  if (!("made" in p5)) return failedOf(p5);
  return { p4, p5 };
}

/** Phase 2's rule, which the line operations do not hold: no cell item writes a line the batch deletes. */
function writesDeleted(
  draft: SheetDraft,
  cells: readonly CellWrite[],
  changes: readonly HolderChange[],
): Failed | null {
  const lost = cells.find((w) => cellThrough(w.at, changes) === null);
  if (lost === undefined) return null;
  const at = addressAt(draft.model, lost.at);
  return refused(
    {
      code: "invalid_input",
      issues: [
        {
          path: "ops",
          problem: `${at} is written and its line deleted in one call`,
          expected: "the write and the delete in two calls",
          didYouMean: null,
        },
      ],
    },
    null,
  );
}

const NO_TABS = (book: SheetDraft): TabPhaseOut => ({
  book,
  parts: [],
  renames: [],
  removed: [],
  added: [],
  structure: [],
  seeds: [],
  copies: [],
});

/** Phase 6, in the order sent: rename, move and delete, then add, hide and unhide (phase-tabs.ts). */
function tabsPhase(book: SheetDraft, ops: readonly SheetOp[], first: OpId): TabPhaseOut | Failed {
  let out = NO_TABS(book);
  for (const [index, op] of ops.entries()) {
    if (isEditTab(op)) {
      const s = tabSteps(out.book, [op], (first + index) as OpId, index);
      if ("refused" in s) return refused(s.refused, s.index);
      out = {
        ...out,
        book: s.book,
        parts: [...out.parts, ...s.parts],
        renames: [...out.renames, ...s.renames],
        removed: [...out.removed, ...s.removed],
        structure: [...out.structure, ...s.structure],
        seeds: [...out.seeds, ...s.seeds],
      };
    } else if (op.op === "add_sheet" || op.op === "hide_sheet" || op.op === "unhide_sheet") {
      const s = addHideUnhide(out, op, (first + index) as OpId, index);
      if ("reason" in s) return refused(s.reason, s.index);
      out = s;
    }
  }
  return out;
}

interface Phases {
  readonly cells: readonly CellWrite[];
  readonly charts: readonly SheetChartFact[];
  readonly chartParts: readonly PartName[];
  readonly chartsDeclared: NonNullable<SheetEffect["charts"]>;
  readonly cellNotes: readonly SheetNoteFact[];
  readonly noteParts: readonly PartName[];
  readonly notesDeclared: NonNullable<SheetEffect["notes"]>;
  /** The batch's format ops, which set widths and panes, and those of them whose cells already were so. */
  readonly formats: readonly FormatAt[];
  readonly quiet: readonly number[];
  readonly cellParts: readonly PartName[];
  readonly changes: readonly HolderChange[];
  readonly lines: LinePhase | null;
  readonly tabs: TabPhaseOut;
  readonly notes: SheetReceiptNote[];
  /** The numbering of the classes the model read: the next draft keeps its ids. */
  readonly classes: StyleTable;
}

/** The batch's chart ops, on the book its tabs left. */
function chartPhase(book: SheetDraft, ops: readonly SheetOp[], first: OpId): ChartsDone | Failed {
  const chartOps = pick(ops, first, isChart);
  if (chartOps.length === 0) return { book, parts: [], facts: [], declared: [] };
  const charts = applyCharts(book, chartOps);
  return "reason" in charts ? refused(charts.reason, charts.index) : charts;
}

/** The batch's notes ops, on the book its charts left. */
function notesPhase(
  book: SheetDraft,
  ops: readonly SheetOp[],
  ctx: SheetOpsContext,
): NotesDone | Failed {
  const notes = pick(ops, ctx.firstOp, isNotes);
  if (notes.length === 0) return { book, parts: [], facts: [], declared: [] };
  // A note is the person's: Excel shows its author atop it, so it names the person, not the agent.
  const done = applyNotes(book, notes, signerOf(ctx.actor));
  return "reason" in done ? refused(done.reason, done.index) : done;
}

/** `classes` numbers the draft the batch makes: the draft's own, or for a replay the latest draft's. */
export async function composeBatch(
  draft: SheetDraft,
  ops: readonly SheetOp[],
  ctx: SheetOpsContext,
  classes: StyleTable = draft.model.styles,
): Promise<Composed> {
  const notes: SheetReceiptNote[] = [];
  const cells = cellPhase(draft, pick(ops, ctx.firstOp, isCellOp), ctx, notes);
  if ("reason" in cells) return refused(cells.reason, cells.index);
  const afterCells = cellsWritten(draft, cells);
  if ("code" in afterCells) return refused(afterCells, null);
  let book = afterCells.book;
  const lineOps = pick(ops, ctx.firstOp, isLine);
  let lines: LinePhase | null = null;
  if (lineOps.length > 0) {
    const l = linePhase(book, lineOps, ctx, notes);
    if ("reason" in l) return l;
    lines = l;
    book = l.p5.book;
  }
  const changes = lines?.p4.done.map((d) => d.change) ?? [];
  const lost = writesDeleted(draft, cells.writes, changes);
  if (lost !== null) return lost;
  notes.push(...cells.beside.flatMap((b) => besideNote(book.model, b, changes)));
  const tabs = tabsPhase(book, ops, ctx.firstOp);
  if ("reason" in tabs) return tabs;
  const charts = chartPhase(tabs.book, ops, ctx.firstOp);
  if ("reason" in charts) return charts;
  const noted = notesPhase(charts.book, ops, ctx);
  if ("reason" in noted) return noted;
  const cellParts = afterCells.edits.map((e) => e.part);
  const formats = pick(ops, ctx.firstOp, isFormat).map(({ op, index }) => ({ op, index }));
  return settled(
    draft,
    noted.book,
    {
      cells: cells.writes,
      formats,
      quiet: cells.idle,
      cellParts,
      changes,
      lines,
      tabs,
      charts: charts.facts,
      chartParts: charts.parts,
      chartsDeclared: charts.declared,
      cellNotes: noted.facts,
      noteParts: noted.parts,
      notesDeclared: noted.declared,
      notes,
      classes,
    },
    ctx,
  );
}

/** The input a phase-3 cell must hold after the batch: what the op wrote, or, when a later phase of the same batch
 * moved or renamed what its formula reads, what the holders left there. */
function inputAfter(next: SheetDraft, w: CellWrite, at: CellAt, later: boolean): CellInput {
  const now = sheetOf(next.model, at.sheet)?.cells.get(at.row, at.col)?.input;
  if (later && w.input?.kind === "formula" && now !== undefined) return now;
  return w.input ?? now ?? { kind: "empty" };
}

/** The cell writes of every phase, where the batch leaves them: recalculation's seeds of the batch's own cells. */
function allWrites(ph: Phases, cellsNow: readonly { w: CellWrite; at: CellAt }[]): CellWrite[] {
  const made = ph.lines?.p5.made ?? [];
  return [
    ...cellsNow.map(({ w, at }) => ({ ...w, at })),
    ...made.flatMap((m): CellWrite[] =>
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
    ...(ph.lines?.p5.payload ?? []),
  ];
}

/** Phase 7: one recalculation of everything the batch reached, then the effect the guard verifies. */
async function settled(
  draft: SheetDraft,
  book: SheetDraft,
  ph: Phases,
  ctx: SheetOpsContext,
): Promise<Composed> {
  const { changes, lines, tabs } = ph;
  const later = changes.length > 0 || tabs.renames.length > 0 || tabs.removed.length > 0;
  const cellsNow = ph.cells.flatMap((w) => {
    const at = cellThrough(w.at, changes);
    return at === null ? [] : [{ w, at }];
  });
  const writes = allWrites(ph, cellsNow);
  const formulas = writes.filter((w) => w.content?.kind === "formula").map((w) => w.at);
  const circular = circularRefusal(book.model, formulas);
  if (circular !== null) return refused(circular, null);
  const re = lines === null ? { all: [], grown: [] } : rewrittenCells(lines.p4.done);
  const trustAt = (at: CellAt) => {
    const was = cellBefore(at, changes);
    return was === null ? undefined : ctx.trustAt(was);
  };
  // Tables first: a formula over a new table's column is worked out with the table there.
  const tabled = tablesFirst(book, ph.formats, changes, formulas);
  if ("reason" in tabled) return refused(tabled.reason, tabled.index);
  const s = await settle({ ...ctx, trustAt }, draft, tabled.book, writes, [
    ...re.all,
    ...tabs.seeds,
  ]);
  if ("code" in s) return refused(s, null);
  const shown = [...writes.map((w) => w.at), ...s.recalculated];
  const laid = layoutPhase({ ...tabled, book: s.next }, ph.formats, ph.quiet, changes, shown, {
    ...ctx,
    takes: takesDefaultOf(ctx.printDefault, tabs),
  });
  if ("reason" in laid) return refused(laid.reason, laid.index);
  const cached = refreshCaches(laid.book, shown);
  if (typeof cached === "string")
    return refused({ code: "core_fault", guard: "post_write_check", id: cached }, null);
  const next: SheetDraft = { ...cached.book, model: numberedAs(cached.book.model, ph.classes) };
  if (s.chainDropped) ph.notes.push({ note: "calc_chain_removed" });
  ph.notes.push(...cutTexts(next.model, shown));
  const declaredCells = new Map<string, SheetEffect["cells"][number]>();
  for (const { w, at } of cellsNow)
    declaredCells.set(keyOf(at), {
      op: w.op,
      at,
      input: inputAfter(next, w, at, later),
      xf: w.xf,
    });
  if (lines !== null)
    for (const d of declared(
      lines.p5.book,
      lines.p5.made,
      lines.p5.payload,
      re.grown,
      lines.p4.done,
    ))
      declaredCells.set(keyOf(d.at), d);
  const parts = new Set<PartName>([
    ...ph.cellParts,
    ...(lines?.p4.done.flatMap((d) => d.edits.map((e) => e.part)) ?? []),
    ...(lines?.p5.edits.map((e) => e.part) ?? []),
    ...tabs.parts,
    ...s.edits.map((e) => e.part),
    ...s.removed,
    ...laid.parts,
    ...ph.chartParts,
    ...ph.noteParts,
    ...cached.parts,
  ]);
  const own: SheetEffect = {
    format: "xlsx",
    cells: [...declaredCells.values()],
    coordinates: {
      draft: ctx.draft,
      shifts: changes.map((c) => ({
        sheet: c.sheet,
        axis: c.axis,
        at: c.at,
        delta: c.delta,
        op: c.op,
      })),
      renames: tabs.renames,
      added: tabs.added,
      removed: tabs.removed,
      by: ctx.actor,
    },
    recalculated: s.recalculated,
    parts: [...parts],
    ...(laid.effect.length === 0 ? {} : { layout: laid.effect }),
    ...(laid.tables.length === 0 ? {} : { tables: laid.tables }),
    ...(ph.chartsDeclared.length === 0 ? {} : { charts: ph.chartsDeclared }),
    ...(ph.notesDeclared.length === 0 ? {} : { notes: ph.notesDeclared }),
  };
  const facts = factsOfBatch(draft, next, ph, cellsNow, s.facts, re.grown, laid.facts);
  return { ok: true, next, effect: withCopies(own, tabs), engine: s.engine, facts };
}
