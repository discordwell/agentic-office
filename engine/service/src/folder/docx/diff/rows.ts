// A table's row lines against its base: cells by grid place, a cell's paragraphs by " ¶ " (cells.ts), a column when
// every row gains or loses one cell at one place, columns at several places (columns.ts), a new row line as a row,
// cells' fills and vertical merges (cell-looks.ts) and merges across columns (row-spans.ts). Rows of one other width that
// say no column change are a new table in its place (reshaped); any other shape is table_shape. Rows added or taken
// out beside a change of columns are rows of the table all the same, made once the columns are.
import type { LineAt } from "@agentic-office/contracts/folder";
import type { RowBlock } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { keptBy } from "../../../core/kept.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import type { CellPart, Collect } from "./collect.ts";
import { lineText, rowText, type PartHead, type RowLine } from "./line.ts";
import { problem, tableShape, type Refusal } from "./problems.ts";
import type { Entry, Seq } from "./seq.ts";
import { diffCell } from "./cells.ts";
import type { PartRef } from "./cell-form.ts";
import { cellsOf, newColumn, newPlace, type Place } from "./new-cells.ts";
import { besideOne, columnLooks, inStates } from "./column-looks.ts";
import {
  addedRuns,
  aligned,
  asAligned,
  basePlaces,
  column,
  keptOnly,
  lost,
  narrow,
  narrowBase,
  without,
  type Aligned,
  type Column,
} from "./columns.ts";
import type { NewCell } from "./cells.ts";
import { cellLooks, unmergeable } from "./cell-looks.ts";
import { notesOfCells, pairedCellNotes } from "./cell-notes.ts";
import { freshRows, rowAbove } from "./row-new.ts";
import { columnMerges } from "./new-merges.ts";
import { across, spansChange } from "./row-spans.ts";
import { widthRefusal } from "./row-width.ts";
import { dressStates } from "./states.ts";

export interface TableRun {
  /** null: rows with no table above them, a new table. */
  readonly table: AnchorId | null;
  readonly rows: readonly Entry[];
  /** The lines of a table in a cell, indented under their row (nested.ts). */
  readonly nested?: true;
}

/** A cell's words as the core reads a column's (core/ops/table-delete.ts). */
const placeWords = (p: Place): string => p.map(tokensMatchText).join(" ");

const rowsBy = keptBy<ReadonlyMap<AnchorId | null, readonly BaseEntry[]>>();
const NO_ROWS: readonly BaseEntry[] = [];

export function rowsOf(view: BaseView, group: string, table: AnchorId): readonly BaseEntry[] {
  const by = rowsBy(view.groups, group, () => Map.groupBy(view.groups.get(group) ?? [], (b) => (b.block.kind === "row" ? b.block.table : null)));
  return by.get(table) ?? NO_ROWS;
}

const rowLine = (e: Entry): RowLine => e.line as RowLine;
const baseRow = (e: Entry): RowLine => e.base?.line as RowLine;

/** Why a place the cell before it covers cannot join the cell above it. */
const mergeRefusal = (k: number): Refusal => ({
  code: "not_expressible",
  capability: "table_structure",
  said: `Cell ${k + 1} of this row is covered by the cell before it, so it cannot be merged into the cell above: part it from that cell first, | | for ⟨merged⟩.`,
});

/** A paired row's height as its line writes it, where its base line has another: a set_table of that row alone. */
function heightChange(e: Entry, out: Collect): void {
  const now = rowLine(e).height ?? null;
  const anchor = e.base?.anchor;
  if (anchor === undefined || JSON.stringify(now) === JSON.stringify(baseRow(e).height ?? null))
    return;
  const op = { op: "set_table" as const, anchor, rowHeight: now };
  out.change(out.key(e.line.at), { c: "format", anchor, at: e.line.at, ops: [op] });
}

/**
 * One paired row: each place's paragraphs, edited, inserted or deleted as cell paragraphs; a cell typed ⟨merged
 * above⟩ is emptied, as its merge shows no words of its own. Returns whether a problem holds the row.
 */
function diffRow(
  view: BaseView,
  e: Entry,
  ctx: BlockContext,
  out: Collect,
  above: (k: number) => PartRef | null = () => null,
  whole = true,
): boolean {
  const was = baseRow(e);
  const now = rowLine(e);
  // A row line as its base has it holds nothing to write, and nothing to refuse.
  const same = (r: RowLine): string =>
    JSON.stringify([r.cells, r.looks ?? [], r.fills ?? [], r.above ?? [], r.forms ?? []]);
  if (same(was) === same(now)) return false;
  const at: LineAt = now.at;
  const anchors = e.base?.cells ?? [];
  const refused: Refusal[] = [];
  const fixed: Place[] = [];
  const heads: (readonly PartHead[])[] = [];
  const kept: { fills: (string | null)[]; above: boolean[] } = { fills: [], above: [] };
  const placed: (readonly (CellPart | null)[])[] = now.cells.map(() => []);
  out.cellParts.set(`${at.file}:${at.line}`, placed);
  const spans = spansChange(was, now) ? across(e, whole ? rowsOf(view, e.base?.group ?? "", (e.base?.block as RowBlock).table) : null, ctx.copies) : [];
  if ("refused" in spans) refused.push(spans.refused);
  const merges = "refused" in spans ? [] : spans;
  now.cells.forEach((written, k) => {
    const [wasAbove, nowAbove] = [was.above?.[k] === true, now.above?.[k] === true];
    const ids = anchors[k] ?? [];
    const base: Place = wasAbove ? ids.map(() => []) : (was.cells[k] ?? []);
    const place: Place = nowAbove && ids.length > 0 ? [[]] : written;
    const keep = (): void => {
      fixed.push(wasAbove ? [] : base);
      heads.push(
        base.map((_, i) => ({
          id: ids[i] ?? null,
          look: was.looks?.[k]?.[i] ?? [],
          form: was.forms?.[k]?.[i] ?? null,
        })),
      );
      kept.fills.push(was.fills?.[k] ?? null);
      kept.above.push(wasAbove);
    };
    if (ids.length === 0 || place.length === 0) {
      if (nowAbove) refused.push(mergeRefusal(k));
      keep();
      return;
    }
    if (wasAbove && nowAbove) {
      keep();
      return;
    }
    const cell = {
      view,
      ids,
      base,
      now: place,
      nowIds: nowAbove ? [] : (now.ids?.[k] ?? []),
      looks: {
        base: wasAbove ? base.map(() => []) : (was.looks?.[k] ?? []),
        now: nowAbove ? [[]] : (now.looks?.[k] ?? []),
      },
      forms: {
        base: wasAbove ? base.map(() => null) : (was.forms?.[k] ?? []),
        now: nowAbove ? [null] : (now.forms?.[k] ?? []),
      },
      above: above(k),
      at,
      was: e.base?.line.at ?? at,
      ctx,
    };
    const made = diffCell(cell, out, refused, (part) => {
      const one = newPlace([part], ctx.copies, "A cell's new paragraph");
      return "refused" in one ? { refused: one.refused, instead: one.instead[0] ?? [] } : one;
    });
    placed[k] = made.placed;
    fixed.push(nowAbove ? [] : made.parts);
    heads.push(made.heads);
    kept.fills.push(now.fills?.[k] ?? null);
    kept.above.push(nowAbove);
  });
  if (refused.length === 0) {
    if (merges.length === 0 || e.base?.block.kind !== "row") return false;
    const op = { op: "set_table" as const, anchor: e.base.block.table, cells: merges };
    const cellsAt = merges.map(() => at);
    out.change(out.key(at), { c: "format", anchor: op.anchor, at, ops: [op], cellsAt });
    return false;
  }
  const wrote = lineText(now);
  const instead = rowText(e.base?.anchor ?? null, fixed, undefined, heads, kept);
  for (const r of refused) out.problems.push(problem(r, at, wrote, instead));
  return true;
}

/** A paired row with the column's place taken out of its longer side, so its other cells compare place by place. */
function besideColumn(e: Entry, col: Column): Entry {
  if (col.change === "added") {
    const kept = without([...rowLine(e).cells.keys()], col.at);
    return { ...e, line: narrow(rowLine(e), kept), cellNotes: notesOfCells(e, kept) };
  }
  const base = e.base;
  if (base === null) return e;
  return { ...e, base: narrowBase(base, without([...baseRow(e).cells.keys()], lost(e, col.at))) };
}

/** Whether every new row line has as many cells as the table's own rows have now. */
const freshFit = ([first]: readonly Entry[], fresh: readonly Entry[]): boolean =>
  first !== undefined &&
  fresh.every((e) => rowLine(e).cells.length === rowLine(first).cells.length);

/**
 * A table whose row lines no longer fit it: each row line has one cell count other than the table's width, and its
 * own rows do not say which columns were added or deleted. walk.ts saves it as a new table in its place.
 */
export function reshaped(view: BaseView, group: string, run: TableRun): boolean {
  if (run.table === null || run.rows.length === 0 || run.rows.some((e) => e.refused)) return false;
  const base = rowsOf(view, group, run.table);
  const width = (base[0]?.line as RowLine | undefined)?.cells.length ?? 0;
  const widths = new Set(run.rows.map((e) => rowLine(e).cells.length));
  if (widths.size !== 1 || widths.has(width)) return false;
  const paired = run.rows.filter((e) => e.base !== null);
  return (column(paired) ?? aligned(paired, true)) === null;
}

/** A new column's cell for each row of the base: empty in one the save takes out. */
function cellEach(
  base: readonly BaseEntry[],
  paired: readonly Entry[],
  made: readonly NewCell[],
): NewCell[] {
  const of = new Map(paired.map((e, k) => [e.base?.anchor, made[k]]));
  return base.map((b) => of.get(b.anchor) ?? { text: "", marks: [] });
}

/**
 * The words a deletion of the column at place `k` takes, row by row: none from a cell merged across it and others,
 * which narrows and keeps them.
 */
function wordsAt(base: readonly BaseEntry[], k: number): string[] {
  const alone = (b: BaseEntry): boolean =>
    b.cells === null || (b.cells[k]?.length !== 0 && b.cells[k + 1]?.length !== 0);
  const some = base.some(alone);
  return base.map((b) =>
    some && !alone(b) ? "" : placeWords((b.line as RowLine).cells[k] ?? []),
  );
}

/** A column added or deleted in every row, then each row's other cells as cell changes. */
function columnChange(
  view: BaseView,
  table: AnchorId,
  base: readonly BaseEntry[],
  paired: readonly Entry[],
  col: Column,
  ctx: BlockContext,
  out: Collect,
  rows: readonly RowLine[],
): void {
  // A new column's cells keep the marks their lines show and copy the fields they name.
  const made = col.change === "added" ? newColumn(paired, col.at, ctx.copies, out, rows) : null;
  if (col.change === "added" && made === null) return;
  const at = paired[0]?.line.at as LineAt;
  out.change(out.key(at), {
    c: "column",
    table,
    at,
    change: col.change,
    index: col.at,
    ...(made === null
      ? { cells: wordsAt(base, col.at) }
      : { ...cellsOf(cellEach(base, paired, made)), ...columnMerges(base, paired, rows, col.at), ...columnLooks(view, base, paired, col.at, besideOne(col.at)) }),
  });
  keptCells(view, table, paired.map((e) => besideColumn(e, col)), ctx, out);
}

/** The cells of the columns a table keeps, their words row by row and then their looks. */
function keptCells(view: BaseView, table: AnchorId, rows: readonly Entry[], ctx: BlockContext, out: Collect): void {
  const held = new Set(rows.filter((e) => diffRow(view, e, ctx, out, undefined, false)));
  for (const e of rows) if (!held.has(e)) pairedCellNotes(e, out);
  looksChange(table, rows, rows.flatMap((e) => e.base ?? []), held, out);
}

/** The cells' fills and merges the row lines change (cell-looks.ts). */
function looksChange(
  table: AnchorId,
  rows: readonly Entry[],
  base: readonly BaseEntry[],
  held: ReadonlySet<Entry>,
  out: Collect,
): void {
  for (const looks of cellLooks(table, rows, base, held)) {
    out.change(out.key(looks.at), looks);
    // A row merged into the cell above has its words emptied by a text change: it saves with the merge or not at all.
    const op = looks.ops[0];
    const cells = op?.op === "set_table" ? (op.cells ?? []) : [];
    const merged = cells.flatMap((x, i) => (x.merge === "continue" ? [looks.cellsAt?.[i] ?? looks.at] : []));
    if (merged.length > 0) out.joined.push([looks.at, ...merged]);
    // And a row taken out of a merge goes with the merge of the cells that stay, which would come apart with the row
    // still there.
    if (cells.some((x) => x.merge !== undefined))
      base.forEach((b, k) => {
        const gone = !rows.some((e) => e.base?.anchor === b.anchor);
        if (gone && [b, base[k + 1]].some((x) => (x?.line as RowLine | undefined)?.above?.includes(true)))
          out.follows.push([b.anchor, looks.at]);
      });
  }
}

/** Columns added and deleted at several places (columns.ts), each its own change, then each row's kept cells. */
function columnsChange(
  view: BaseView,
  table: AnchorId,
  base: readonly BaseEntry[],
  paired: readonly Entry[],
  a: Aligned,
  ctx: BlockContext,
  out: Collect,
  rows: readonly RowLine[],
): void {
  const made = new Map<number, NewCell[]>();
  for (const j of a.added) {
    const cells = newColumn(paired, j, ctx.copies, out, rows);
    if (cells === null) return;
    made.set(j, cellEach(base, paired, cells));
  }
  const at = paired[0]?.line.at as LineAt;
  const key = out.key(at);
  for (const run of addedRuns(a))
    for (const j of run.places)
      out.change(key, {
        c: "column",
        table,
        at,
        change: "added",
        index: j,
        beside: run.beside,
        ...cellsOf(made.get(j) ?? []),
        ...columnMerges(base, paired, rows, j),
        ...columnLooks(view, base, paired, j, run.beside),
      });
  for (const i of a.deleted)
    out.change(key, {
      c: "column",
      table,
      at,
      change: "deleted",
      index: i,
      cells: wordsAt(base, i),
    });
  keptCells(view, table, paired.map((e) => keptOnly(e, a)), ctx, out);
}

export function diffTable(
  view: BaseView,
  group: string,
  run: TableRun,
  ctx: BlockContext,
  out: Collect,
  seq?: Seq,
): void {
  if (run.table === null) return;
  const base = rowsOf(view, group, run.table);
  const width = (base[0]?.line as RowLine | undefined)?.cells.length ?? 0;
  const paired = run.rows.filter((e) => e.base !== null && !e.refused);
  const fresh = run.rows.filter((e) => e.base === null && !e.refused);
  const fits = freshFit(paired, fresh) && run.rows.every((e) => !e.refused);
  const col = fits ? column(paired) : null;
  const many = col === null ? aligned(paired, fits) : asAligned(col, width);
  if (many !== null) {
    const kept = inStates(view, run.rows, base, many, out).filter((e) => e.base !== null);
    const lines = run.rows.map(rowLine);
    if (col !== null) columnChange(view, run.table, base, kept, col, ctx, out, lines);
    else columnsChange(view, run.table, base, kept, many, ctx, out, lines);
    const places = basePlaces(many);
    freshRows(view, run.table, run, base, ctx, out, seq, places);
    // A new row is as wide as the columns make the table, and a deleted one is named without theirs: they go together.
    const first = (paired[0] as Entry).line.at;
    if (fresh.length > 0) out.joined.push([first, ...fresh.map((e) => e.line.at)]);
    const stay = new Set(paired.map((e) => e.base?.anchor));
    for (const b of base) if (!stay.has(b.anchor)) out.follows.push([b.anchor, first]);
    return;
  }
  dressStates(view, run.rows, base, out, ctx.onlyAsked);
  const held = new Set<Entry>();
  const unmerged = unmergeable(run.rows);
  for (const e of paired) {
    const no = unmerged.get(e);
    if (no !== undefined) {
      held.add(e);
      const wrote = lineText(rowLine(e));
      out.problems.push(problem(no, e.line.at, wrote, lineText(baseRow(e))));
    } else if (rowLine(e).cells.length === baseRow(e).cells.length) {
      const above = rowAbove(view, run.rows[run.rows.indexOf(e) - 1]);
      if (diffRow(view, e, ctx, out, above)) held.add(e);
      else pairedCellNotes(e, out);
    } else {
      held.add(e);
      const { refusal, instead } = widthRefusal(baseRow(e), rowLine(e));
      out.problems.push(problem(refusal, e.line.at, rowText(null, rowLine(e).cells), instead));
    }
  }
  for (const e of paired) if (!held.has(e)) heightChange(e, out);
  freshRows(view, run.table, run, base, ctx, out, seq);
  looksChange(run.table, run.rows, base, held, out);
}
