// What a chart draws otherwise than before, in words, worked out from what `read` says of it in the two files: a few of
// its figures by name, and the rest counted.
import type { Chart, ChartSeries } from "./types.ts";

/** At most this many names or figures of one kind are said, and the rest counted. */
const NAMED = 3;

const listed = (said: readonly string[], one: string, more: string): string[] =>
  said.length <= NAMED + 1 ? [...said] : [...said.slice(0, NAMED), `${said.length - NAMED} more ${said.length - NAMED === 1 ? one : more}`];
const quoted = (title: string | null): string => (title === null ? "none" : `"${title}"`);
const shown = (v: number | null | undefined): string => (v === null || v === undefined ? "none" : String(v));

/** Which of `was` each of `now` is: the one of its name, else the one at its place that no other is. */
function pairs<T>(was: readonly T[], now: readonly T[], name: (x: T) => string): (number | null)[] {
  const free = new Set(was.keys());
  const take = (i: number | undefined): number | null => (i !== undefined && free.delete(i) ? i : null);
  const named = now.map((x) => take([...free].find((i) => name(was[i] as T) === name(x))));
  return named.map((i, k) => i ?? take(k));
}

/** The names that came, went or are others, of the categories or the series. */
function names<T>(was: readonly T[], now: readonly T[], of: readonly (number | null)[], name: (x: T) => string): string[] {
  const other = now.flatMap((x, k) => {
    const i = of[k] ?? null;
    const old = i === null ? null : name(was[i] as T);
    return old === null ? [`${name(x)} added`] : old === name(x) ? [] : [`${old} → ${name(x)}`];
  });
  return [...other, ...was.flatMap((x, i) => (of.includes(i) ? [] : [`${name(x)} removed`]))];
}

function points(key: "values" | "x" | "sizes", what: string, a: ChartSeries, b: ChartSeries, cats: readonly (number | null)[], label: (k: number) => string): string[] {
  const [old, now] = [a[key] ?? [], b[key] ?? []];
  const n = cats.length;
  return Array.from({ length: n }, (_, k) => k).flatMap((k) => {
    const i = cats[k] ?? null;
    const [v, w] = [i === null ? undefined : old[i], now[k]];
    return i === null || (v ?? null) === (w ?? null) ? [] : [`${b.name} ${label(k)}${what} ${shown(v)} → ${shown(w)}`];
  });
}

/** What `now` draws otherwise than `was`; none for nothing. */
export function chartOtherwise(was: Chart, now: Chart): string[] {
  const ofSeries = pairs(was.series, now.series, (s) => s.name);
  const byX = now.series.some((s) => s.x !== undefined);
  const count = (c: Chart, s: number): number => (byX ? (c.series[s]?.values.length ?? 0) : c.categories.length);
  const ofCategory = pairs(was.categories, now.categories, (c) => c);
  const [had, has] = [was.categories.length, now.categories.length];
  const figures = now.series.flatMap((s, k) => {
    const i = ofSeries[k] ?? null;
    const old = i === null ? undefined : was.series[i];
    if (i === null || old === undefined) return [];
    const own = byX ? Array.from({ length: count(now, k) }, (_, j) => (j < count(was, i) ? j : null)) : ofCategory;
    const label = (j: number): string => (byX || (now.categories[j] ?? "") === "" ? `point ${j + 1}` : (now.categories[j] ?? ""));
    const longer = byX && count(was, i) !== count(now, k) ? [`${s.name} ${count(was, i)} → ${count(now, k)} points`] : [];
    return [...longer, ...points("values", "", old, s, own, label), ...points("x", " x", old, s, own, label), ...points("sizes", " size", old, s, own, label)];
  });
  const moved = (of: readonly (number | null)[]): boolean => {
    const at = of.filter((i) => i !== null);
    return at.some((i, k) => k > 0 && i < (at[k - 1] ?? 0));
  };
  return [
    ...(was.title === now.title ? [] : [`title ${quoted(was.title)} → ${quoted(now.title)}`]),
    ...(had === has ? [] : [`${had} → ${has} categories`]),
    ...listed(names(was.categories, now.categories, ofCategory, (c) => c), "name", "names"),
    ...(moved(ofCategory) ? ["categories in another order"] : []),
    ...listed(names(was.series, now.series, ofSeries, (s) => s.name), "series", "series"),
    ...(moved(ofSeries) ? ["series in another order"] : []),
    ...listed(figures, "figure", "figures"),
  ];
}
