// Columns added and deleted at any places in one save. Every row line keeps its row's anchor, every base row has as
// many cells as every other, and every row line as many as every other, another number. The base columns are lined up
// with the columns now, left to right, keeping the most cells whose words are unchanged, then the most that stay in part
// (`stays`); a kept column keeps most of its cells. Where no line-up does, the table is a new one in its place. Rows added or deleted in the same save say nothing of the columns: a new one is made once the columns are
// (plan/cut.ts "rows"), and reads the rows above it by the columns' places then (inPlaces). Each column left over in the
// base is deleted and each new one added beside the kept column before it, or before the first; the kept cells' words
// are changed as cell changes beside them. The core lets one column edit a table a batch (core/ops/table-clash.ts), so
// each goes in a batch of its own (plan/cut.ts "columns").
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { shownGrid } from "../render/lines.ts";
import type { BaseEntry } from "./base.ts";
import { notesOfCells } from "./cell-notes.ts";
import { likeness } from "./cells.ts";
import type { RowLine } from "./line.ts";
import type { Place } from "./new-cells.ts";
import type { Entry } from "./seq.ts";

export interface Aligned {
  /** Each kept column's base place and place now, left to right. */
  readonly kept: readonly (readonly [number, number])[];
  /** The places now of the columns added, left to right. */
  readonly added: readonly number[];
  /** The base places of the columns deleted. */
  readonly deleted: readonly number[];
}

const wordsOf = (p: Place): string => p.map(tokensMatchText).join(" ¶ ");
const now = (e: Entry): RowLine => e.line as RowLine;
const was = (e: Entry): RowLine => e.base?.line as RowLine;

export const without = <T>(xs: readonly T[], k: number): T[] => xs.filter((_, i) => i !== k);

type Pair = readonly [number, number];

/**
 * How much of a row's base cell stands in one of its cells now: 2, its words as they were; 1, a paragraph of it, by
 * its {anchor} or its words, or half its words or more; 0, less, a cell written anew.
 */
function stays(e: Entry, [i, j]: Pair): 0 | 1 | 2 {
  const [had, has] = [was(e).cells[i] ?? [], now(e).cells[j] ?? []];
  const [a, b] = [wordsOf(had), wordsOf(has)];
  if (a === b) return 2;
  const ids = new Set(e.base?.cells?.[i]);
  if (now(e).ids?.[j]?.some((x) => x !== null && ids.has(x)) === true) return 1;
  const parts = new Set(had.map(tokensMatchText).filter((x) => x.trim() !== ""));
  return has.some((x) => parts.has(tokensMatchText(x))) || likeness(a, b) >= 0.5 ? 1 : 0;
}

/** Word's most columns in a table. */
const WIDEST = 63;

/**
 * What a kept column is worth, `s` how much of each of its cells stays: its unchanged cells before any number of cells
 * that stay in part; 0 where no more than half of them stay at all.
 */
function worth(s: readonly (0 | 1 | 2)[]): number {
  const [whole, part] = [s.filter((x) => x === 2).length, s.filter((x) => x === 1).length];
  return (whole + part) * 2 > s.length ? whole * s.length * WIDEST + part : 0;
}

/**
 * The place a base row loses with the column at `p`: the next one where the cell at `p` is merged over it, which keeps
 * its words.
 */
export const lost = (e: Entry, p: number): number => {
  const ids = e.base?.cells;
  return (ids?.[p]?.length ?? 0) > 0 && ids?.[p + 1]?.length === 0 ? p + 1 : p;
};

export interface Column {
  readonly change: "added" | "deleted";
  readonly at: number;
}

/**
 * A column added or deleted at one place in every row, or null when the rows do not say one: the place that leaves
 * every row as it was, else the one place that leaves the most of the cells, and keeps every other column (`worth`) or
 * changes at most one cell a row, the rest written as cell changes.
 */
export function column(rows: readonly Entry[]): Column | null {
  const grows = rows.every((e) => now(e).cells.length === was(e).cells.length + 1);
  const shrinks = rows.every((e) => now(e).cells.length === was(e).cells.length - 1);
  const first = rows[0];
  if (first === undefined || (!grows && !shrinks)) return null;
  const width = (grows ? was(first) : now(first)).cells.length;
  /** What stays of each row's cells with the change at `p`, column by column. */
  const kept = (p: number): (0 | 1 | 2)[][] =>
    [...Array(width).keys()].map((k) =>
      rows.map((e) => stays(e, grows ? [k, k + Number(k >= p)] : [k + Number(k >= lost(e, p)), k])),
    );
  const places = [...Array(width + 1).keys()].map((p) => ({ p, kept: kept(p) }));
  const change = grows ? "added" : "deleted";
  const same = places.find((x) => x.kept.every((c) => c.every((s) => s === 2)));
  if (same !== undefined) return { change, at: same.p };
  const score = (c: readonly (readonly number[])[]): number =>
    c.flat().reduce((n, s) => n + (s === 2 ? rows.length * WIDEST : s), 0);
  const best = Math.max(...places.map((x) => score(x.kept)));
  const top = places.filter((x) => score(x.kept) === best);
  const near = top[0];
  if (near === undefined || top.length > 1) return null;
  const little = rows.every((_, r) => near.kept.filter((c) => c[r] !== 2).length <= 1);
  return little || near.kept.every((c) => worth(c) > 0) ? { change, at: near.p } : null;
}

/** The kept columns' pairs that keep the most of the cells, left to right, by the longest common run (`worth`). */
function pairs(rows: readonly Entry[], nb: number, nn: number): Pair[] {
  const of = [...Array(nb).keys()].map((i) =>
    [...Array(nn).keys()].map((j) => worth(rows.map((e) => stays(e, [i, j])))),
  );
  const same = (i: number, j: number): number => of[i]?.[j] ?? 0;
  const best: number[][] = Array.from({ length: nb + 1 }, () => Array<number>(nn + 1).fill(0));
  const at = (i: number, j: number): number => best[i]?.[j] ?? 0;
  for (let i = 1; i <= nb; i++)
    for (let j = 1; j <= nn; j++) {
      const s = same(i - 1, j - 1);
      (best[i] as number[])[j] = Math.max(
        at(i - 1, j),
        at(i, j - 1),
        s > 0 ? at(i - 1, j - 1) + s : 0,
      );
    }
  const out: Pair[] = [];
  for (let i = nb, j = nn; i > 0 && j > 0;) {
    const s = same(i - 1, j - 1);
    if (s > 0 && at(i, j) === at(i - 1, j - 1) + s) {
      out.unshift([i - 1, j - 1]);
      i--;
      j--;
    } else if (at(i, j) === at(i - 1, j)) i--;
    else j--;
  }
  return out;
}

/**
 * The columns a table's paired rows keep, add and delete, or null when the rows say no such change: a new row of
 * another width than theirs (`fits`), cells per row that differ from row to row or not at all, or no column kept.
 */
export function aligned(rows: readonly Entry[], fits: boolean): Aligned | null {
  const first = rows[0];
  if (!fits || first === undefined) return null;
  const nb = was(first).cells.length;
  const nn = now(first).cells.length;
  if (nb === nn || rows.some((e) => was(e).cells.length !== nb || now(e).cells.length !== nn))
    return null;
  const kept = pairs(rows, nb, nn);
  if (kept.length === 0) return null;
  const keptNow = new Set(kept.map(([, j]) => j));
  const keptBase = new Set(kept.map(([i]) => i));
  return {
    kept,
    added: [...Array(nn).keys()].filter((j) => !keptNow.has(j)),
    deleted: [...Array(nb).keys()].filter((i) => !keptBase.has(i)),
  };
}

/** One column's change in a table of `width` columns, as `aligned` gives several. */
export function asAligned({ change, at }: Column, width: number): Aligned {
  const added = change === "added";
  const kept = [...Array(width).keys()].filter((i) => added || i !== at);
  return {
    kept: kept.map((i) => [i, i + (added ? Number(i >= at) : -Number(i > at))] as const),
    added: added ? [at] : [],
    deleted: added ? [] : [at],
  };
}

/** The base place of each column now, left to right, null for a column added. */
export function basePlaces(a: Aligned): (number | null)[] {
  const base = new Map(a.kept.map(([i, j]) => [j, i]));
  return [...Array(a.kept.length + a.added.length).keys()].map((j) => base.get(j) ?? null);
}

/** A base row with its cells where the columns now have them, an added column's empty. */
export function baseInPlaces(b: BaseEntry, places: readonly (number | null)[]): BaseEntry {
  if (b.line.kind !== "row") return b;
  const at = <T>(xs: readonly T[] | undefined, none: T): T[] | undefined =>
    xs === undefined ? undefined : places.map((p) => (p === null ? none : (xs[p] ?? none)));
  const { line, cells } = b;
  const [forms, fills, above] = [at(line.forms, []), at(line.fills, null), at(line.above, false)];
  return {
    ...b,
    line: {
      ...line,
      cells: at(line.cells, []) ?? [],
      ...(forms === undefined ? {} : { forms }),
      ...(fills === undefined ? {} : { fills }),
      ...(above === undefined ? {} : { above }),
    },
    cells: cells === null ? null : (at(cells, []) ?? null),
  };
}

/** A row's entry with its base cells where the columns now have them (baseInPlaces). */
export const inPlaces = (e: Entry, places: readonly (number | null)[]): Entry =>
  e.base === null ? e : { ...e, base: baseInPlaces(e.base, places) };

/**
 * Where each run of added columns goes and in what order its columns are sent: after the kept column before it, the
 * last first, so each lands after that column and before the one sent before it; with none before, before the first
 * kept column, in order.
 */
export function addedRuns(a: Aligned): {
  readonly beside: { readonly base: number; readonly where: "before" | "after" };
  readonly places: readonly number[];
}[] {
  const runs: number[][] = [];
  for (const j of a.added) {
    const last = runs.at(-1);
    if (last !== undefined && last.at(-1) === j - 1) last.push(j);
    else runs.push([j]);
  }
  const head = a.kept[0]?.[0] ?? 0;
  return runs.map((r) => {
    const prior = a.kept.filter(([, j]) => j < (r[0] ?? 0)).at(-1);
    return prior === undefined
      ? { beside: { base: head, where: "before" as const }, places: r }
      : { beside: { base: prior[0], where: "after" as const }, places: [...r].reverse() };
  });
}

const pick = <T>(xs: readonly T[] | undefined, places: readonly number[]): T[] | undefined =>
  xs === undefined ? undefined : places.flatMap((p) => (p < xs.length ? [xs[p] as T] : []));

/** A row line with the cells at `places` alone, each with all its line says of it. */
export function narrow(r: RowLine, places: readonly number[]): RowLine {
  const out: { -readonly [K in keyof RowLine]: RowLine[K] } = {
    ...r,
    cells: pick(r.cells, places) ?? [],
  };
  for (const k of ["looks", "ids", "fills", "above", "forms"] as const) {
    const v = pick(r[k] as readonly unknown[] | undefined, places);
    if (v !== undefined) Object.assign(out, { [k]: v });
  }
  return out;
}

/** A base row with the grid places `places` alone, its line, its cells' paragraphs and its grid alike. */
export function narrowBase(b: BaseEntry, places: readonly number[]): BaseEntry {
  const cells = b.cells === null ? null : (pick(b.cells, places) ?? null);
  const line = narrow(b.line as RowLine, places);
  if (b.block.kind !== "row") return { ...b, line, cells };
  const grid = shownGrid(b.block).flatMap((g) => {
    const span = places.filter((p) => g.column <= p + 1 && p + 1 < g.column + g.span).length;
    return span === 0 ? [] : [{ ...g, span }];
  });
  return { ...b, line, cells, block: { ...b.block, grid } };
}

/** A paired row with only its kept columns, base and now, so the rest compare place by place (rows.ts diffRow). */
export function keptOnly(e: Entry, a: Aligned): Entry {
  const base = e.base;
  if (base === null) return e;
  const kept = a.kept.map(([, j]) => j);
  return {
    ...e,
    line: narrow(now(e), kept),
    cellNotes: notesOfCells(e, kept),
    base: narrowBase(
      base,
      a.kept.map(([i]) => i),
    ),
  };
}
