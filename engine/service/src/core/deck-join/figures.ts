// The figures of a chart that two hands worked on, as a table: its categories across and its series down, each paired
// with those of the base by what they are called. What one hand added, took out, renamed or set elsewhere stands beside
// what the other wrote.
import { pairedLines, sameFigure, type ChartFigures, type FigureDiff } from "../deck-compare/chart.ts";

type Value = string | number | null;
/** A series or a category in the three charts, by its place in each. */
interface Line {
  readonly b: number | null;
  readonly t: number | null;
  readonly n: number | null;
}
export interface MergedSeries extends Line {
  readonly name: string;
  readonly values: readonly Value[];
}
export interface MergedFigures extends Pick<ChartFigures, "title" | "axes"> {
  readonly categories: readonly (Line & { readonly label: Value })[];
  readonly series: readonly MergedSeries[];
}
/** Whether theirs is to stand where both changed this; `line`: which series or axis. `wrote`: as Merge.clash has it. */
export type Settle = (of: FigureDiff["of"], line: Line, wrote?: "now" | "theirs") => boolean;

const NONE: Line = { b: null, t: null, n: null };
const inOrder = (places: readonly number[]): boolean => places.every((p, k) => k === 0 || p > (places[k - 1] ?? 0));

/** The lines of all three: those of the base, then what each hand added, one where both added the same. */
function linesOf(base: readonly string[], theirs: readonly string[], now: readonly string[], alike: (x: "t" | "n", b: number, other: number) => boolean): Line[] {
  const [t, n] = [pairedLines(base, theirs, (i, j) => alike("t", i, j)), pairedLines(base, now, (i, j) => alike("n", i, j))];
  const added = (all: readonly string[], pairs: readonly (number | null)[]): number[] => all.flatMap((_, k) => (pairs.includes(k) ? [] : [k]));
  // What one hand's list says of a new name says it of the other's: it is a line that was put in, or a line of the base
  // under that name, as in a file that this join was made in before.
  for (const [own, names, other, others] of [[n, now, t, theirs], [t, theirs, n, now]] as const) {
    const news = added(others, other).map((k) => others[k]);
    base.forEach((name, b) => {
      const k = own[b] ?? null;
      if (k !== null && names[k] !== name && news.includes(names[k])) own[b] = null;
    });
    base.forEach((name, b) => {
      const said = other[b] == null ? undefined : others[other[b] ?? 0];
      if (own[b] === null && said !== undefined && said !== name) own[b] = added(names, own).find((k) => names[k] === said) ?? null;
    });
  }
  const [newT, newN] = [added(theirs, t), added(now, n)];
  return [
    ...base.map((_, b): Line => ({ b, t: t[b] ?? null, n: n[b] ?? null })),
    ...newN.map((k): Line => {
      const same = newT.findIndex((j) => theirs[j] === now[k]);
      return { b: null, t: same < 0 ? null : (newT.splice(same, 1)[0] ?? null), n: k };
    }),
    ...newT.map((k): Line => ({ b: null, t: k, n: null })),
  ];
}

/** The lines that stand, in the order of the hand that gave them another one, else in now's; a line that only the other hand has stands behind the one before it there. */
function ordered(lines: readonly Line[], settle: () => boolean): Line[] {
  const known = lines.filter((l) => l.b !== null && l.t !== null && l.n !== null);
  const by = (side: "t" | "n", of: readonly Line[]): Line[] => of.filter((l) => l[side] !== null).sort((x, y) => (x[side] ?? 0) - (y[side] ?? 0));
  const isMoved = (side: "t" | "n"): boolean => !inOrder(by(side, known).map((l) => l.b ?? 0));
  const sameOrder = by("t", known).every((l, k) => l === by("n", known)[k]);
  const lead = isMoved("t") && !sameOrder && (!isMoved("n") || settle()) ? "t" : "n";
  const [first, second] = lead === "t" ? (["t", "n"] as const) : (["n", "t"] as const);
  const out = by(first, lines);
  const others = by(second, lines);
  for (const [k, l] of others.entries()) {
    if (out.includes(l)) continue;
    const before = others.slice(0, k).findLast((x) => out.includes(x));
    let at = before === undefined ? 0 : out.indexOf(before) + 1;
    // What now put in at that place stands first.
    while (second === "t" && out[at]?.b === null && out[at]?.t === null) at++;
    out.splice(at, 0, l);
  }
  return out;
}

export function mergedFigures(base: ChartFigures, theirs: ChartFigures, now: ChartFigures, settle: Settle): MergedFigures {
  const pick = <T>(b: T, t: T, n: T, same: (x: T, y: T) => boolean, ...at: Parameters<Settle>): T => (same(b, t) || same(t, n) ? n : same(b, n) || settle(...at) ? t : n);
  const is = <T>(x: T, y: T): boolean => x === y;
  const label = (v: Value): string => String(v ?? "");
  const sides = { b: base, t: theirs, n: now };
  const valueAt = (side: keyof typeof sides, s: Line, c: Line): Value | undefined => {
    const [i, k] = [s[side], c[side]];
    return i === null || k === null ? undefined : (sides[side].series[i]?.values[k] ?? null);
  };
  const across = linesOf(base.categories.map(label), theirs.categories.map(label), now.categories.map(label), () => false);
  const nameOf = (c: ChartFigures): string[] => c.series.map((s) => s.name);
  const down = linesOf(nameOf(base), nameOf(theirs), nameOf(now), (side, b, other) => {
    const [x, y] = [base.series[b]?.values ?? [], sides[side].series[other]?.values ?? []];
    return x.length === y.length && x.every((v, k) => sameFigure(v, y[k]));
  });
  /** Whether a hand gave a figure of a line that the other took out, or its name, another value than the base's. */
  const wrote = (side: "t" | "n", l: Line, axis: "down" | "across"): boolean => {
    const own = l[side];
    if (l.b === null || own === null) return false;
    const [was, is_] = axis === "down" ? [base.series[l.b]?.name, sides[side].series[own]?.name] : [label(base.categories[l.b] ?? null), label(sides[side].categories[own] ?? null)];
    return was !== is_ || (axis === "down" ? across : down).some((o) => {
      const [x, y] = axis === "down" ? [valueAt("b", l, o), valueAt(side, l, o)] : [valueAt("b", o, l), valueAt(side, o, l)];
      return x !== undefined && y !== undefined && !sameFigure(x, y);
    });
  };
  const stays = (axis: "down" | "across") => (l: Line): boolean => {
    if (l.b === null || (l.t !== null && l.n !== null)) return true;
    const of = axis === "down" ? "series" : "data";
    if (l.t === null && l.n === null) return false;
    if (l.t === null) return wrote("n", l, axis) && !settle(of, l, "now");
    return wrote("t", l, axis) && settle(of, l, "theirs");
  };
  const categories = ordered(across.filter(stays("across")), () => settle("data", NONE)).map((c) => {
    const at = (side: keyof typeof sides): Value => (c[side] === null ? null : (sides[side].categories[c[side]] ?? null));
    return { ...c, label: c.n === null ? at("t") : c.t === null || c.b === null ? at("n") : pick(at("b"), at("t"), at("n"), sameFigure, "data", c) };
  });
  const series = ordered(down.filter(stays("down")), () => settle("data", NONE)).map((s): MergedSeries => {
    const at = (side: keyof typeof sides): string => (s[side] === null ? "" : (sides[side].series[s[side]]?.name ?? ""));
    const values = categories.map((c): Value => {
      const [b, t, n] = [valueAt("b", s, c), valueAt("t", s, c), valueAt("n", s, c)];
      if (t === undefined || n === undefined) return t ?? n ?? null;
      return b !== undefined ? pick(b, t, n, sameFigure, "series", s) : sameFigure(t, n) || !settle("series", s) ? n : t;
    });
    return { ...s, name: s.n === null ? at("t") : s.t === null || s.b === null ? at("n") : pick(at("b"), at("t"), at("n"), is, "series", s), values };
  });
  return {
    title: pick(base.title, theirs.title, now.title, is, "title", NONE),
    axes: now.axes.map((n, k) => (base.axes.length !== now.axes.length || theirs.axes.length !== now.axes.length ? n : pick(base.axes[k] ?? null, theirs.axes[k] ?? null, n, is, "axis", { b: k, t: k, n: k }))),
    categories,
    series,
  };
}
