// A chart of theirs brought onto now's. Where now left the chart alone and theirs was not written anew, theirs comes
// over whole, its workbook with it. Else only the figures that theirs changed do, each at its series and category, and
// are written by the engine's own chart writer once the rest of the join stands.
import type { Act, Place } from "../deck-compare/acts.ts";
import { chartPart, sameFigure, sameFigures, type ChartDiff, type ChartFigures } from "../deck-compare/chart.ts";
import type { PieceAt } from "../deck-compare/pair-pieces.ts";
import { relationshipsOf } from "../opc/index.ts";
import type { PartName, SlideKey } from "@agentic-office/types";
import type { Merge } from "./merge.ts";

/** A chart of now with the figures it is to draw. */
export interface ChartAsk {
  readonly slide: SlideKey;
  readonly shape: number;
  readonly was: ChartFigures;
  readonly figures: ChartFigures;
}

const key = (v: string | number | null): string => String(v ?? "");

/** The figures of now with what theirs changed of the base's; `clash` is asked where both changed one of them. */
export function mergedFigures(base: ChartFigures, theirs: ChartFigures, now: ChartFigures, clash: () => boolean): ChartFigures {
  const pick = <T>(b: T, t: T, n: T, same: (x: T, y: T) => boolean): T => (same(b, t) || same(t, n) ? n : same(b, n) || clash() ? t : n);
  const list = (x: readonly (string | number | null)[], y: readonly (string | number | null)[]): boolean => x.length === y.length && x.every((v, k) => sameFigure(v, y[k]));
  const categories = pick(base.categories, theirs.categories, now.categories, list);
  const at = (c: ChartFigures, name: string, category: string | number | null, nth: number): string | number | null | undefined => {
    const k = c.categories[nth] !== undefined && key(c.categories[nth]) === key(category) ? nth : c.categories.findIndex((v) => key(v) === key(category));
    const s = c.series.find((x) => x.name === name);
    return s === undefined || k < 0 ? undefined : (s.values[k] ?? null);
  };
  // A series of another name at its place is that series, renamed.
  const renamed = (from: ChartFigures): ReadonlyMap<string, string> =>
    from.series.length === base.series.length ? new Map(base.series.flatMap((s, k) => (from.series[k]?.name === s.name ? [] : [[s.name, from.series[k]?.name ?? s.name] as const]))) : new Map();
  const [byTheirs, byNow] = [renamed(theirs), renamed(now)];
  const names = [...now.series.map((s) => s.name)];
  const own = (n: string): string => [...byNow].find(([, to]) => to === n)?.[0] ?? n;
  const out = names.flatMap((n) => {
    const b = own(n);
    const t = byTheirs.get(b) ?? b;
    const isGone = base.series.some((s) => s.name === b) && !theirs.series.some((s) => s.name === t);
    if (isGone) return [];
    const values = categories.map((c, k) => {
      const [vb, vt, vn] = [at(base, b, c, k), at(theirs, t, c, k), at(now, n, c, k)];
      if (vt === undefined) return vn ?? null;
      if (vn === undefined) return vt;
      return pick<string | number | null>(vb ?? null, vt, vn, sameFigure);
    });
    return [{ name: pick(b, t, n, (x, y) => x === y), values }];
  });
  const added = theirs.series.filter((s) => !base.series.some((b) => (byTheirs.get(b.name) ?? b.name) === s.name) && !out.some((o) => o.name === s.name));
  return {
    title: pick(base.title, theirs.title, now.title, (x, y) => x === y),
    axes: pick(base.axes, theirs.axes, now.axes, list),
    categories,
    series: [...out, ...added.map((s) => ({ name: s.name, values: categories.map((c, k) => at(theirs, s.name, c, k) ?? null) }))],
  };
}

/** The relationship by which a slide leads to a chart. */
const relOf = (m: Merge, part: PartName, chart: PartName) => relationshipsOf(m.now.s.doc, part).find((r) => r.part === chart);

export function mergeChart(m: Merge, d: ChartDiff, n: ChartDiff | null, acts: { readonly figures: Act | null; readonly look: Act | null }, now: PieceAt, slide: SlideKey | null, at: Place): ChartAsk | null {
  const own = chartPart(now.piece);
  if (own === null || (acts.figures === null && acts.look === null)) return null;
  const wantsAll = (!d.figures || acts.figures !== null) && (d.looks.length === 0 || acts.look !== null);
  const nowIs = n?.b ?? d.a;
  if (wantsAll && n === null && !m.rule.rewritten) {
    const rel = relOf(m, now.piece.src.part, own);
    const part = m.carrier.part(d.partB, "chart");
    if (rel !== undefined && part !== null) m.plan.retarget(now.piece.src.part, rel, part);
    return null;
  }
  // Both gave the chart another look: one of them stands, whole.
  if (acts.look !== null && d.looks.length > 0 && (n === null || n.looks.length === 0 || m.clash(acts.look, at))) {
    const rel = relOf(m, now.piece.src.part, own);
    const part = m.rule.rewritten ? null : m.carrier.part(d.partB, "chart");
    if (rel !== undefined && part !== null) {
      m.plan.retarget(now.piece.src.part, rel, part);
      // Theirs' chart came with theirs' figures: those that now has go into it.
      const act = acts.figures;
      const figures = act === null ? nowIs : mergedFigures(d.a, d.b, nowIs, () => m.clash(act, at));
      return slide === null || sameFigures(figures, d.b) ? null : { slide, shape: now.piece.fileId, was: d.b, figures };
    }
  }
  if (acts.figures === null || !d.figures || slide === null) return null;
  const act = acts.figures;
  const figures = mergedFigures(d.a, m.rule.rewritten ? asSaid(d.a, d.b) : d.b, nowIs, () => m.clash(act, at));
  return sameFigures(figures, nowIs) ? null : { slide, shape: now.piece.fileId, was: nowIs, figures };
}

/** The titles that a program which wrote the chart anew only spelled out, left as they were. */
const asSaid = (a: ChartFigures, b: ChartFigures): ChartFigures => ({ ...b, title: a.title === null || b.title === null ? a.title : b.title, axes: a.axes });
