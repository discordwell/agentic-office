// The looks of a new column's cells beside a column whose cells' looks go with its own words (contracts/states), which
// the core would copy: Jetty and Pontoon each in a fill of its own say nothing of the berth put in beside them. A new
// cell takes the fill of its row's nearest cell that shows no state, or, where it says a word of that column itself,
// that word's look. Rows wholly in their state's colour keep it across the new column, and a fill the line gives a
// cell stays its own.
import { besideState, wordOf } from "@agentic-office/contracts/states";
import type { AnchorId } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { addedRuns, baseInPlaces, basePlaces, inPlaces, type Aligned } from "./columns.ts";
import type { RowLine } from "./line.ts";
import type { Entry } from "./seq.ts";
import { fillAt, lineOf, textAt } from "./state-cells.ts";
import { statesOf, type StateRow } from "./state-rows.ts";
import { dressStates, inLookOf } from "./states.ts";

interface Beside {
  readonly base: number;
  readonly where: "before" | "after";
}

/** A new cell's fill, as NewBlock.fills, and the row whose cell in its neighbour's place its words look like. */
interface Look {
  readonly fill: string | null;
  readonly as: StateRow | null;
}
/** The look of a new cell of `line` in place `j`; `row`: the base row whose fill it takes where it says no state. */
type LookIn = (line: RowLine, row: BaseEntry | null) => Look;
interface Reading {
  readonly look: LookIn;
  /** The neighbour's words have looks of their own too. */
  readonly words: boolean;
}

/** What a new column's cells take in place of their neighbours' looks, or null where they take those. */
function readingOf(view: BaseView, base: readonly BaseEntry[], j: number, beside: Beside): Reading | null {
  const states = statesOf(view, base, new Map());
  const by = states === null ? null : besideState(states.columns, beside.base, beside.where === "after" ? 1 : -1);
  if (states === null || by === null) return null;
  const { own, plain } = by;
  const fill = (b: Pick<StateRow, "line"> | null, k: number | null): string | null =>
    own.fill ? ((b === null ? null : fillAt(b.line, k ?? -1)) ?? "none") : null;
  const look: LookIn = (line, row) => {
    const as = states.rows[own.rows.get(wordOf(textAt(line, j))) ?? -1] ?? null;
    return { fill: as === null ? fill(row === null ? null : { line: lineOf(row) }, plain) : fill(as, beside.base), as };
  };
  return { look, words: own.words };
}

/** Whether a row stands under the table's header. */
const inBody = (view: BaseView, base: readonly BaseEntry[]): ((b: BaseEntry | null) => boolean) => {
  const body = new Set(statesOf(view, base, new Map())?.rows.map((b) => b.anchor));
  return (b) => b !== null && body.has(b.anchor);
};

/**
 * What the new column at place `j` asks for its cells, one a base row, as NewBlock.fills and cellsLike; `rows`: the
 * lines of the base rows the save keeps.
 */
export function columnLooks(
  view: BaseView,
  base: readonly BaseEntry[],
  rows: readonly Entry[],
  j: number,
  beside: Beside,
): { readonly fills?: (string | null)[]; readonly cellsLike?: (AnchorId | null)[] } {
  const reading = readingOf(view, base, j, beside);
  const body = inBody(view, base);
  const lines = new Map(rows.map((e) => [e.base?.anchor, e.line as RowLine]));
  const looks = base.map((b): Look => {
    const line = lines.get(b.anchor);
    if (line === undefined) return { fill: null, as: null };
    const { fill, as } = reading !== null && body(b) ? reading.look(line, b) : { fill: null, as: null };
    return { fill: line.fills?.[j] ?? fill, as };
  });
  return {
    ...(looks.some((l) => l.fill !== null) ? { fills: looks.map((l) => l.fill) } : {}),
    ...(looks.some((l) => l.as !== null) ? { cellsLike: looks.map((l) => l.as?.anchor ?? null) } : {}),
  };
}

/** Puts the cells of the new rows among `rows` in the new column at place `j` in the looks the column's others take. */
export function freshLooks(
  view: BaseView,
  base: readonly BaseEntry[],
  rows: readonly Entry[],
  j: number,
  beside: Beside,
): void {
  const reading = readingOf(view, base, j, beside);
  if (reading === null) return;
  const body = inBody(view, base);
  rows.forEach((e, k) => {
    if (e.base !== null || e.refused) return;
    const line = e.line as RowLine;
    const row = rows.slice(0, k).findLast((x) => body(x.base))?.base ?? base.find(body) ?? null;
    const { fill, as } = reading.look(line, base.find((b) => b.anchor === row?.anchor) ?? null);
    const fills = line.cells.map((_, c) => line.fills?.[c] ?? (c === j ? fill : null));
    const its = as === null ? undefined : as.line.cells[beside.base]?.[0];
    const cells = line.cells.map((ps, c) => (c === j && its !== undefined ? ps.map((p) => inLookOf(p, its)) : ps));
    e.line = { ...line, cells, fills };
    if (reading.words) e.cellsLike = line.cells.map((_, c) => (c === j ? "plain" : (e.cellsLike?.[c] ?? null)));
  });
}

/** Where a column added alone at place `j` goes. */
export const besideOne = (j: number): Beside => (j === 0 ? { base: 0, where: "before" } : { base: j - 1, where: "after" });

/**
 * The row lines `rows` of a table whose columns change as `a` says, in the looks of the states the save gives them,
 * read by the columns' places now; a new row's cells in the new columns too.
 */
export function inStates(view: BaseView, rows: readonly Entry[], base: readonly BaseEntry[], a: Aligned, out: Collect): Entry[] {
  const places = basePlaces(a);
  const now = rows.map((e) => inPlaces(e, places));
  dressStates(
    view,
    now,
    base.map((b) => baseInPlaces(b, places)),
    out,
  );
  for (const run of addedRuns(a)) for (const j of run.places) freshLooks(view, base, now, j, run.beside);
  return rows.map((e, k) => (e.base === null ? e : { ...e, line: now[k]?.line ?? e.line }));
}
