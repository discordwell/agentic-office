// A table's cells' fills and vertical merges from its row lines: each cell's fill as its [ ] gives it, a fill taken
// off with its word; a ⟨merged above⟩ joins the cell above, and a cell no longer so leaves its merge. A merged cell
// takes the fill of the cell its merge starts in; one split off keeps its own unless its [ ] or that cell's changes.
// A new row is as the core writes it (core/ops/table-rows.ts): its cell continues a merge the row below it continued.
// One set_table of each row's cells that change, so a row the save holds keeps no other row's fills back; one of them
// all where a merge joins rows. A save sends them after the table's own look (plan/cut.ts); a cell already as asked is
// left by the core.
import type { GridCell, RowBlock } from "@agentic-office/contracts";
import type { FolderChange, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, CellSet } from "@agentic-office/types";
import type { BaseEntry } from "./base.ts";
import type { RowLine } from "./line.ts";
import type { Refusal } from "./problems.ts";
import type { Entry } from "./seq.ts";
import { starts } from "./row-spans.ts";
import { shownGrid } from "../render/lines.ts";

/** A row of the table after the save: its line as written, and for a paired row its block and base line. */
interface After {
  readonly line: RowLine;
  readonly block: RowBlock | null;
  readonly was: RowLine | null;
  /** The base row after this one's, whose ⟨merged above⟩ made this one start a merge. */
  readonly below: RowLine | null;
  /** Its line's changes are written: no problem held it. */
  readonly written: boolean;
  /** By grid place: the cell continues the merge of the cell above it once the save is written. */
  readonly self: (k: number) => boolean;
  /** By grid place: the core restarts the merge the cell continued in it, since the save deletes its first row. */
  readonly restarts: (k: number) => boolean;
}

type Merge = NonNullable<CellSet["merge"]>;
/** The fill a merge's cells take from its first cell, and whether this save changes it or starts the merge. */
interface Top {
  readonly fill: string;
  readonly changed: boolean;
  readonly refill: boolean;
}

const above = (r: RowLine | null | undefined, k: number): boolean => r?.above?.[k] === true;
const fillAt = (r: RowLine | null, k: number): string => r?.fills?.[k] ?? "none";
/** The cell whose own place is grid place `k` of its line, from 0 (render/lines.ts shownGrid). */
const cellAt = (row: RowBlock | null | undefined, k: number): GridCell | undefined =>
  (row === null || row === undefined ? [] : shownGrid(row)).find((g) => g.column === k + 1);
const mergeOf = (self: boolean, next: boolean): Merge =>
  self ? "continue" : next ? "restart" : "none";
const rowBlock = (e: Entry | undefined): RowBlock | null =>
  e?.base?.block.kind === "row" ? e.base.block : null;

/** The base row the core finds below a new row at entry `i`: the one after the paired row above it. */
function baseBelow(rows: readonly Entry[], i: number, base: readonly BaseEntry[]): RowLine | null {
  const up = rows.slice(0, i).findLast((e) => e.base !== null)?.base?.anchor;
  const k = up === undefined ? 0 : base.findIndex((b) => b.anchor === up) + 1;
  return (base[k]?.line as RowLine | undefined) ?? null;
}

/**
 * Whether base row `at`'s cell at grid place `k` continued a merge whose first cell is in a row the save deletes, as
 * is each row between: the core restarts the merge in it (core/ops/table-drops.ts restarts), so the row now above it
 * starts none. `kept`: the base rows the save keeps.
 */
function restarted(
  base: readonly BaseEntry[],
  at: number,
  k: number,
  kept: ReadonlySet<AnchorId>,
): boolean {
  if (!above(base[at]?.line as RowLine | undefined, k)) return false;
  for (let j = at - 1; j >= 0; j--) {
    const b = base[j] as BaseEntry;
    if (kept.has(b.anchor)) return false;
    if (!above(b.line as RowLine, k)) return true;
  }
  return false;
}

/** The merge's first cell after a row that is not merged into the cell above: its fill, and what changed. */
function topOf(r: After, k: number, before: Top | null): Top {
  const was = above(r.was, k);
  const typed = r.line.fills?.[k] ?? null;
  if (!was) {
    const fill = fillAt(r.line, k);
    const refill = fill !== fillAt(r.was, k);
    return { fill, changed: refill, refill };
  }
  // Split off a merge: the folder showed it no fill of its own, so no word keeps the one it has.
  if (typed !== null) return { fill: typed, changed: true, refill: true };
  if (before?.refill === true) return { ...before, changed: true };
  return { fill: before?.fill ?? "none", changed: true, refill: false };
}

/** One grid column's cells top to bottom: each changed cell's fill and merge, by its row. */
function column(rows: readonly After[], k: number, asks: Map<number, CellSet[]>): void {
  let top: Top | null = null;
  rows.forEach((r, i) => {
    const self = r.self(k);
    const cell = cellAt(r.block, k);
    const was = above(r.was, k);
    const lead = top;
    if (!self) top = r.block === null ? null : topOf(r, k, lead);
    if (cell === undefined || !r.written || !starts(r.line, k)) return;
    const next = rows[i + 1];
    const merge = mergeOf(self, next?.self(k) === true && !next.restarts(k));
    const ask: { -readonly [K in keyof CellSet]: CellSet[K] } = { anchor: cell.anchor };
    if (merge !== mergeOf(was, above(r.below, k))) ask.merge = merge;
    if (!self && top?.refill === true) ask.fill = top.fill;
    else if (self && lead !== null && (!was || lead.changed)) ask.fill = lead.fill;
    if (ask.merge !== undefined || ask.fill !== undefined)
      asks.set(i, [...(asks.get(i) ?? []), ask]);
  });
}

const refusal = (said: string): Refusal => ({
  code: "not_expressible",
  capability: "table_structure",
  said,
});

/**
 * Each paired row a ⟨merged above⟩ typed anew cannot merge, with why: in the first row, under a cell of other
 * columns, or under a new row, which a save writes before the merges and starts no merge in.
 */
export function unmergeable(rows: readonly Entry[]): Map<Entry, Refusal> {
  const out = new Map<Entry, Refusal>();
  rows.forEach((e, i) => {
    const now = e.line as RowLine;
    const was = e.base?.line as RowLine | undefined;
    if (e.base === null || e.refused) return;
    const up = rows.slice(0, i).findLast((x) => !(x.base === null && x.refused));
    const k = now.cells.findIndex((_, p) => above(now, p) && !above(was, p));
    if (k < 0) return;
    const cell = cellAt(rowBlock(e), k);
    const over = cellAt(rowBlock(up), k);
    const said =
      up === undefined
        ? `Cell ${k + 1} of this row is in the table's first row, with no cell above it to merge into.`
        : up.base === null
          ? `Cell ${k + 1} of this row is under a new row: save the new row first, then merge into it.`
          : over === undefined || over.span !== cell?.span
            ? `Cell ${k + 1} of this row is under a cell of other columns; a merge joins cells of the same columns.`
            : null;
    if (said !== null) out.set(e, refusal(said));
  });
  return out;
}

type CellsChange = Extract<FolderChange, { c: "format" }>;

const changeOf = (table: AnchorId, asked: readonly (readonly [LineAt, CellSet])[]): CellsChange[] => {
  const at = asked[0]?.[0];
  if (at === undefined) return [];
  const op = { op: "set_table" as const, anchor: table, cells: asked.map(([, cell]) => cell) };
  return [{ c: "format", anchor: table, at, ops: [op], cellsAt: asked.map(([line]) => line) }];
};

/**
 * The changes of a table's cells' fills and merges its row lines ask for. `rows`: the run's lines in order, the paired
 * and the new; `base`: the table's base rows; `held`: the rows whose problems hold their changes.
 */
export function cellLooks(
  table: AnchorId,
  rows: readonly Entry[],
  base: readonly BaseEntry[],
  held: ReadonlySet<Entry>,
): CellsChange[] {
  const baseAt = new Map(base.map((b, k) => [b.anchor, k]));
  const kept = new Set(rows.flatMap((e) => (e.base === null ? [] : [e.base.anchor])));
  const after: After[] = rows.map((e, i) => {
    const k = e.base === null ? -1 : (baseAt.get(e.base.anchor) ?? -1);
    const was = (e.base?.line as RowLine | undefined) ?? null;
    const written = e.base !== null && !e.refused && !held.has(e);
    // A row a problem holds stays as its base line has it.
    const line = written || was === null ? (e.line as RowLine) : was;
    const below = e.base === null ? baseBelow(rows, i, base) : null;
    return {
      line,
      block: rowBlock(e),
      was,
      below: k < 0 ? null : ((base[k + 1]?.line as RowLine | undefined) ?? null),
      written,
      self: (p: number) => (e.base === null ? above(below, p) : above(line, p)),
      restarts: (p: number) => k >= 0 && restarted(base, k, p, kept),
    };
  });
  const width = Math.max(0, ...after.map((r) => r.line.cells.length));
  const asks = new Map<number, CellSet[]>();
  for (let k = 0; k < width; k++) column(after, k, asks);
  const byRow = [...asks.entries()]
    .sort(([a], [b]) => a - b)
    .map(([i, cells]) => cells.map((c) => [(rows[i] as Entry).line.at, c] as const));
  const joined = after.some((r) => r.line.cells.some((_, k) => r.self(k))) || byRow.flat().some(([, c]) => c.merge !== undefined);
  return joined ? changeOf(table, byRow.flat()) : byRow.flatMap((asked) => changeOf(table, asked));
}
