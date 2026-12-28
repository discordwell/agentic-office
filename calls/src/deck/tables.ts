// What is different between two tables: columns and rows that came, went or stand elsewhere, and the cells of the others,
// each by its own words and look.
import { matchText } from "@agentic-office/contracts/marks";
import type { Difference } from "./differ.ts";
import { common, inOrder, likeness, paired } from "./align.ts";
import type { Laid } from "./lines.ts";

interface Side {
  /** The table's own line, and its rows. */
  readonly table: Laid;
  readonly rows: readonly Laid[];
  /** How a row looks without its cells, and each of them. */
  readonly look: (row: Laid) => string;
  readonly cellLooks: (row: Laid) => readonly string[];
}

/** Each place of `now` with its place in `was`, and whether it stands elsewhere among those that both have. */
export function movedPairs(was: readonly string[], now: readonly string[]): { readonly at: (number | null)[]; readonly moved: ReadonlySet<number> } {
  const at = paired(was, now);
  const left = new Set(was.flatMap((_, i) => (at.includes(i) ? [] : [i])));
  const moved = new Set<number>();
  const take = (j: number, i: number | undefined): void => {
    if (i === undefined) return;
    left.delete(i);
    at[j] = i;
    moved.add(j);
  };
  const free = (): number[] => now.flatMap((t, j) => (at[j] === null && t.trim() !== "" ? [j] : []));
  for (const j of free()) take(j, [...left].find((i) => was[i] === now[j]));
  for (const j of free()) {
    const [best] = [...left].map((i) => [i, likeness(was[i] ?? "", now[j] ?? "")] as const).sort((a, b) => b[1] - a[1]);
    if (best !== undefined && best[1] >= 0.6) take(j, best[0]);
  }
  return { at, moved };
}

const row = (cells: readonly string[]): string => `| ${cells.join(" | ")} |`;
const textsOf = (l: Laid): string[] => (l.cells ?? []).map((c) => c.text);

/** How many of a column's cells are as they were, of all of them. */
const share = (was: readonly string[], now: readonly string[]): number => (was.length === 0 ? 0 : was.filter((t, k) => t === now[k]).length / was.length);

/**
 * Each column with the one it was. As many as there were are the same ones, whatever their cells say now, unless one
 * has nothing of what stood there and half or more of another one.
 */
function columnPairs(was: readonly (readonly string[])[], now: readonly (readonly string[])[]): ReturnType<typeof movedPairs> {
  const isOf = (x: readonly string[], y: readonly string[]): boolean => share(x, y) >= 0.5;
  if (was.length === now.length && now.every((c, k) => share(was[k] ?? [], c) > 0 || !was.some((x) => isOf(x, c)))) return { at: now.map((_, k) => k), moved: new Set() };
  const at: (number | null)[] = now.map(() => null);
  for (const [i, j] of common(was, now, isOf)) at[j] = i;
  const moved = new Set<number>();
  now.forEach((c, j) => {
    const i = at[j] === null ? was.findIndex((x, k) => !at.includes(k) && isOf(x, c)) : -1;
    if (i < 0) return;
    at[j] = i;
    moved.add(j);
  });
  return { at, moved };
}

export function tablesDiffer(old: Side, now: Side): Difference[] {
  const out: Difference[] = [];
  const rows = movedPairs(old.rows.map((r) => r.text), now.rows.map((r) => r.text));
  const pairs = rows.at.flatMap((i, j) => (i === null ? [] : [[old.rows[i], now.rows[j]] as const])).filter((p): p is readonly [Laid, Laid] => p[0] !== undefined && p[1] !== undefined);
  const column = (side: 0 | 1, k: number): string[] => pairs.map((p) => textsOf(p[side])[k] ?? "");
  const [n, m] = [old, now].map(({ rows }) => Math.max(0, ...rows.map((r) => r.cells?.length ?? 0))) as [number, number];
  const [x, y] = [Array.from({ length: n }, (_, k) => column(0, k)), Array.from({ length: m }, (_, k) => column(1, k))];
  const cols = columnPairs(x, y);
  const [a, b] = [x.map(row), y.map(row)];
  const kept = cols.at.flatMap((i) => (i === null ? [] : [i]));
  a.forEach((t, i) => {
    if (!kept.includes(i)) out.push({ kind: "removed", was: old.table, now: null, texts: [t, null], what: `column ${i + 1}`, cell: old.rows[0]?.cells?.[i]?.cell ?? "" });
  });
  cols.at.forEach((i, j) => {
    if (i === null) out.push({ kind: "added", was: null, now: now.table, texts: [null, b[j] ?? ""], what: `column ${j + 1}`, column: j });
    else if (cols.moved.has(j)) out.push({ kind: "moved", was: old.table, now: now.table, texts: [a[i] ?? "", b[j] ?? ""], what: `column ${i + 1} → column ${j + 1}` });
  });
  const inPlace = rows.at.flatMap((i, j) => (i === null ? [] : [[i, j] as const]));
  const stays = new Set([...inOrder(inPlace.map(([i]) => i))].map((k) => inPlace[k]?.[1]));
  rows.at.forEach((i, j) => {
    const [w, l] = [i === null ? undefined : old.rows[i], now.rows[j]];
    if (l === undefined) return;
    if (w === undefined) return void out.push({ kind: "added", was: null, now: l });
    if (!stays.has(j)) out.push({ kind: "moved", was: w, now: l });
    if (old.look(w) !== now.look(l)) out.push({ kind: "format", was: w, now: l });
    const [p, q] = [old.cellLooks(w), now.cellLooks(l)];
    cols.at.forEach((from, k) => {
      const [c, d] = [from === null ? undefined : w.cells?.[from], l.cells?.[k]];
      if (from === null || c === undefined || d === undefined) return;
      const isText = matchText(c.text) !== matchText(d.text);
      if (isText || c.text !== d.text || p[from] !== q[k]) out.push({ kind: isText ? "text" : "format", was: w, now: l, texts: [c.text, d.text], cell: c.cell, cellNow: d.cell });
    });
  });
  old.rows.forEach((r, i) => {
    if (!rows.at.includes(i)) out.push({ kind: "removed", was: r, now: null });
  });
  return out;
}
