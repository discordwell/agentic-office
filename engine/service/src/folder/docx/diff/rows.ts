// A table's row lines against its base: cells by grid place, a cell's paragraphs by " ¶ " (cells.ts), a column when
// every row gains or loses one cell at one place, columns at several places (columns.ts), a new row line as a row,
// cells' fills and vertical merges (cell-looks.ts); a merge across columns never changes. Rows of one other width that
// say no column change are a new table in its place (reshaped); any other shape is table_shape.
import type { LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { BaseEntry, BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import type { CellPart, Collect } from "./collect.ts";
import { lineText, rowText, type PartHead, type RowLine } from "./line.ts";
import { problem, tableShape, type Refusal } from "./problems.ts";
import type { Entry, Seq } from "./seq.ts";
import { diffCell } from "./cells.ts";
import type { PartRef } from "./cell-form.ts";
import { cellsOf, newColumn, newPlace, type Place } from "./new-cells.ts";
import { addedRuns, aligned, keptOnly, type Aligned } from "./columns.ts";
import type { NewCell } from "./cells.ts";
import { cellLooks, unmergeable } from "./cell-looks.ts";
import { freshRow, rowAbove } from "./row-new.ts";

export interface TableRun {
  /** null: rows with no table above them, a new table. */
  readonly table: AnchorId | null;
  readonly rows: readonly Entry[];
  /** The lines of a table in a cell, indented under their row (nested.ts). */
  readonly nested?: true;
}

const placeWords = (p: Place): string => p.map(tokensMatchText).join(" ¶ ");
const placesEqual = (a: readonly Place[], b: readonly Place[]): boolean =>
  a.length === b.length && a.every((p, k) => placeWords(p) === placeWords(b[k] ?? []));
const without = <T>(xs: readonly T[], k: number): T[] => xs.filter((_, i) => i !== k);

/** The places p for which taking place p out of `longer` leaves `shorter`. */
function columnAt(longer: readonly Place[], shorter: readonly Place[]): number[] {
  return [...longer.keys()].filter((p) => placesEqual(without(longer, p), shorter));
}

export function rowsOf(view: BaseView, group: string, table: AnchorId): BaseEntry[] {
  return (view.groups.get(group) ?? []).filter(
    (b) => b.block.kind === "row" && b.block.table === table,
  );
}

const rowLine = (e: Entry): RowLine => e.line as RowLine;
const baseRow = (e: Entry): RowLine => e.base?.line as RowLine;

/** Why a place's merge cannot be written: a place covered across columns, or ⟨merged⟩ typed in a cell. */
const mergeRefusal = (k: number, covered: boolean): Refusal => ({
  code: "not_expressible",
  capability: "table_structure",
  said: covered
    ? `Cell ${k + 1} of this row is covered by the cell before it; a merge across columns stays as it is.`
    : `Cell ${k + 1} of this row is not merged across columns: write ⟨merged above⟩ to merge it into the cell above.`,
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
      if (ids.length !== place.length || nowAbove) refused.push(mergeRefusal(k, ids.length === 0));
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
  if (refused.length === 0) return false;
  const wrote = lineText(now);
  const instead = rowText(e.base?.anchor ?? null, fixed, undefined, heads, kept);
  for (const r of refused) out.problems.push(problem(r, at, wrote, instead));
  return true;
}

/** How many places of `a` hold what `b`'s do. */
const samePlaces = (a: readonly Place[], b: readonly Place[]): number =>
  a.filter((p, k) => placeWords(p) === placeWords(b[k] ?? [])).length;

interface Column {
  readonly change: "added" | "deleted";
  readonly at: number;
}

/**
 * A column added or deleted at one place in every row, or null when the rows do not say one: the place that leaves
 * every row as it was, else the one place that leaves the most cells as they were and at most one changed a row, the
 * rest written as cell changes.
 */
function column(rows: readonly Entry[]): Column | null {
  const grows = rows.every((e) => rowLine(e).cells.length === baseRow(e).cells.length + 1);
  const shrinks = rows.every((e) => rowLine(e).cells.length === baseRow(e).cells.length - 1);
  if (rows.length === 0 || (!grows && !shrinks)) return null;
  const longer = (e: Entry): Place[] => [...(grows ? rowLine(e) : baseRow(e)).cells];
  const shorter = (e: Entry): Place[] => [...(grows ? baseRow(e) : rowLine(e)).cells];
  const sets = rows.map((e) => columnAt(longer(e), shorter(e)));
  const common = (sets[0] ?? []).filter((p) => sets.every((s) => s.includes(p)));
  const score = (p: number): number =>
    rows.reduce((n, e) => n + samePlaces(without(longer(e), p), shorter(e)), 0);
  const places = [...longer(rows[0] as Entry).keys()];
  const best = Math.max(0, ...places.map(score));
  const top = places.filter((p) => score(p) === best);
  // A table rewritten more than a cell a row is a new table in its place, as before.
  const fits = (p: number): boolean =>
    rows.every((e) => shorter(e).length - samePlaces(without(longer(e), p), shorter(e)) <= 1);
  const near = top.length === 1 && top[0] !== undefined && fits(top[0]) ? top[0] : undefined;
  const p = common[0] ?? near;
  return p === undefined ? null : { change: grows ? "added" : "deleted", at: p };
}

/** A row line without grid place `p`, as a column's change leaves it. */
const narrowed = (r: RowLine, p: number): RowLine => ({
  ...r,
  cells: without(r.cells, p),
  ...(r.looks === undefined ? {} : { looks: without(r.looks, p) }),
  ...(r.ids === undefined ? {} : { ids: without(r.ids, p) }),
  ...(r.fills === undefined ? {} : { fills: without(r.fills, p) }),
  ...(r.above === undefined ? {} : { above: without(r.above, p) }),
});

/** A paired row with the column's place taken out of its longer side, so its other cells compare place by place. */
function besideColumn(e: Entry, col: Column): Entry {
  if (col.change === "added") return { ...e, line: narrowed(rowLine(e), col.at) };
  const base = e.base;
  if (base === null) return e;
  const cells = base.cells === null ? null : without(base.cells, col.at);
  return { ...e, base: { ...base, line: narrowed(baseRow(e), col.at), cells } };
}

/**
 * A table whose row lines no longer fit it: each row line has one cell count other than the table's width, and the
 * rows are not one column added or deleted at one place. walk.ts saves it as a new table in its place.
 */
export function reshaped(view: BaseView, group: string, run: TableRun): boolean {
  if (run.table === null || run.rows.length === 0 || run.rows.some((e) => e.refused)) return false;
  const base = rowsOf(view, group, run.table);
  const width = (base[0]?.line as RowLine | undefined)?.cells.length ?? 0;
  const widths = new Set(run.rows.map((e) => rowLine(e).cells.length));
  if (widths.size !== 1 || widths.has(width)) return false;
  const paired = run.rows.filter((e) => e.base !== null);
  const whole = paired.length === base.length && run.rows.length === paired.length;
  return !(whole && (column(paired) ?? aligned(paired, whole)) !== null);
}

/** A column added or deleted in every row, then each row's other cells as cell changes. */
function columnChange(
  view: BaseView,
  table: AnchorId,
  paired: readonly Entry[],
  col: Column,
  ctx: BlockContext,
  out: Collect,
): void {
  // A new column's cells keep the marks their lines show and copy the fields they name.
  const made = col.change === "added" ? newColumn(paired, col.at, ctx.copies, out) : null;
  if (col.change === "added" && made === null) return;
  const gone = paired.map((e) => placeWords(baseRow(e).cells[col.at] ?? []));
  const at = paired[0]?.line.at as LineAt;
  out.change(out.key(at), {
    c: "column",
    table,
    at,
    change: col.change,
    index: col.at,
    ...(made === null ? { cells: gone } : cellsOf(made)),
  });
  for (const e of paired) diffRow(view, besideColumn(e, col), ctx, out);
}

/** Columns added and deleted at several places (columns.ts), each its own change, then each row's kept cells. */
function columnsChange(
  view: BaseView,
  table: AnchorId,
  paired: readonly Entry[],
  a: Aligned,
  ctx: BlockContext,
  out: Collect,
): void {
  const made = new Map<number, NewCell[]>();
  for (const j of a.added) {
    const cells = newColumn(paired, j, ctx.copies, out);
    if (cells === null) return;
    made.set(j, cells);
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
      });
  for (const i of a.deleted)
    out.change(key, {
      c: "column",
      table,
      at,
      change: "deleted",
      index: i,
      cells: paired.map((e) => placeWords(baseRow(e).cells[i] ?? [])),
    });
  for (const e of paired) diffRow(view, keptOnly(e, a), ctx, out);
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
  const col = column(paired);
  const whole = paired.length === base.length && fresh.length === 0;
  if (col !== null && whole) {
    columnChange(view, run.table, paired, col, ctx, out);
    return;
  }
  const many = col === null ? aligned(paired, whole) : null;
  if (many !== null) {
    columnsChange(view, run.table, paired, many, ctx, out);
    return;
  }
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
    } else {
      held.add(e);
      const said = `This row has ${rowLine(e).cells.length} cells and had ${baseRow(e).cells.length}. A column is added or deleted at one place in every row, with no other change to the table.`;
      out.problems.push(
        problem(
          tableShape(said),
          e.line.at,
          rowText(null, rowLine(e).cells),
          rowText(e.base?.anchor ?? null, baseRow(e).cells),
        ),
      );
    }
  }
  for (const e of paired) if (!held.has(e)) heightChange(e, out);
  for (const e of fresh) {
    const above = run.rows
      .slice(0, run.rows.indexOf(e))
      .reverse()
      .find((x) => x.base !== null);
    const index =
      above?.base === null || above === undefined
        ? 0
        : base.findIndex((b) => b.anchor === above.base?.anchor) + 1;
    const prior = run.rows[run.rows.indexOf(e) - 1];
    freshRow(view, run.table, e, index, prior, width, ctx, out, seq);
  }
  const looks = cellLooks(run.table, run.rows, base, held);
  if (looks === null) return;
  out.change(out.key(looks.at), looks);
  // A row merged into the cell above has its words emptied by a text change: it saves with the merge or not at all.
  const op = looks.ops[0];
  const merged = (op?.op === "set_table" ? (op.cells ?? []) : []).flatMap((x, i) =>
    x.merge === "continue" ? [looks.cellsAt?.[i] ?? looks.at] : [],
  );
  if (merged.length > 0) out.joined.push([looks.at, ...merged]);
}
