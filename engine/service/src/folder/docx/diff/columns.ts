// Columns added and deleted at any places in one save. Every row line keeps its row's anchor, every base row has as
// many cells as every other, and every row line as many as every other, another number. The base columns are lined up
// with the columns now, left to right, keeping the most cells whose words are unchanged; a kept column keeps most of
// its cells, and a row changes at most one kept cell, as rows.ts asks of one column (more is a new table in its
// place). Each column left over in the
// base is deleted and each new one added beside the kept column before it, or before the first; the kept cells' words
// are changed as cell changes beside them. The core lets one column edit a table a batch (core/ops/table-clash.ts), so
// each goes in a batch of its own (plan/cut.ts "columns").
import { tokensMatchText } from "@agentic-office/contracts/marks";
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

/**
 * The kept columns' pairs that match the most cells, by the longest common run of equal cells: a column now is a base
 * column only where more than half its cells are unchanged.
 */
function pairs(rows: readonly Entry[], nb: number, nn: number): (readonly [number, number])[] {
  const same = (i: number, j: number): number => {
    const n = rows.filter(
      (e) => wordsOf(was(e).cells[i] ?? []) === wordsOf(now(e).cells[j] ?? []),
    ).length;
    return n * 2 > rows.length ? n : 0;
  };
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
  const out: (readonly [number, number])[] = [];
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
 * The columns a table's paired rows keep, add and delete, or null when the rows say no such change: not every row
 * paired (`whole`), cells per row that differ from row to row or not at all, no column kept, or a kept column whose
 * cells change more than one a row.
 */
export function aligned(rows: readonly Entry[], whole: boolean): Aligned | null {
  const first = rows[0];
  if (!whole || first === undefined) return null;
  const nb = was(first).cells.length;
  const nn = now(first).cells.length;
  if (nb === nn || rows.some((e) => was(e).cells.length !== nb || now(e).cells.length !== nn))
    return null;
  const kept = pairs(rows, nb, nn);
  const changed = (e: Entry): number =>
    kept.filter(([i, j]) => wordsOf(was(e).cells[i] ?? []) !== wordsOf(now(e).cells[j] ?? []))
      .length;
  if (kept.length === 0 || rows.some((e) => changed(e) > 1)) return null;
  const keptNow = new Set(kept.map(([, j]) => j));
  const keptBase = new Set(kept.map(([i]) => i));
  return {
    kept,
    added: [...Array(nn).keys()].filter((j) => !keptNow.has(j)),
    deleted: [...Array(nb).keys()].filter((i) => !keptBase.has(i)),
  };
}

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

/** A paired row with only its kept columns, base and now, so the rest compare place by place (rows.ts diffRow). */
export function keptOnly(e: Entry, a: Aligned): Entry {
  const base = e.base;
  if (base === null) return e;
  const keptBase = a.kept.map(([i]) => i);
  const cells = base.cells === null ? null : (pick(base.cells, keptBase) ?? null);
  return {
    ...e,
    line: narrow(
      now(e),
      a.kept.map(([, j]) => j),
    ),
    base: { ...base, line: narrow(was(e), keptBase), cells },
  };
}
