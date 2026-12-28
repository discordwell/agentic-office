// A chart of theirs brought onto now's. Where now left the chart alone and theirs was not written anew, theirs comes
// over whole, its workbook with it. Else only the figures that theirs changed do, each at its series and category, and
// are written by the engine's own chart writer once the rest of the join stands.
import type { Act, Place, Unit } from "../deck-compare/acts.ts";
import { chartPart, sameFigure, sameFigures, type ChartDiff, type ChartFigures, type FigureDiff } from "../deck-compare/chart.ts";
import type { PieceAt } from "../deck-compare/pair-pieces.ts";
import { readChart } from "../charts/index.ts";
import { relationshipsOf } from "../opc/index.ts";
import { CHART, kid } from "../pml/xml.ts";
import { childElements, elementRange } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { spliceXml } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { PartEdit } from "./edit.ts";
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

/**
 * The figures of now with what theirs changed of the base's; `clash` is asked where both changed one of them, a
 * series by its name in the base.
 */
export function mergedFigures(base: ChartFigures, theirs: ChartFigures, now: ChartFigures, clash: (of: FigureDiff["of"], series?: string) => boolean): ChartFigures {
  const pick = <T>(b: T, t: T, n: T, same: (x: T, y: T) => boolean, ...at: Parameters<typeof clash>): T => (same(b, t) || same(t, n) ? n : same(b, n) || clash(...at) ? t : n);
  const list = (x: readonly (string | number | null)[], y: readonly (string | number | null)[]): boolean => x.length === y.length && x.every((v, k) => sameFigure(v, y[k]));
  const categories = pick(base.categories, theirs.categories, now.categories, list, "data");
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
      return pick<string | number | null>(vb ?? null, vt, vn, sameFigure, "series", b);
    });
    return [{ name: pick(b, t, n, (x, y) => x === y, "series", b), values }];
  });
  const added = theirs.series.filter((s) => !base.series.some((b) => (byTheirs.get(b.name) ?? b.name) === s.name) && !out.some((o) => o.name === s.name));
  return {
    title: pick(base.title, theirs.title, now.title, (x, y) => x === y, "title"),
    axes: pick(base.axes, theirs.axes, now.axes, list, "axes"),
    categories,
    series: [...out, ...added.map((s) => ({ name: s.name, values: categories.map((c, k) => at(theirs, s.name, c, k) ?? null) }))],
  };
}

/** The relationship by which a slide leads to a chart. */
const relOf = (m: Merge, part: PartName, chart: PartName) => relationshipsOf(m.now.s.doc, part).find((r) => r.part === chart);

/** Theirs' figures, with those that are not wanted as the base has them. */
function wantedFigures({ a, b, figures }: ChartDiff, isWanted: (f: FigureDiff) => boolean): ChartFigures {
  const wanted = figures.filter(isWanted);
  const has = (of: FigureDiff["of"]): boolean => wanted.some((f) => f.of === of);
  const series = a.series.flatMap((s, k) => {
    const f = wanted.find((x) => x.of === "series" && x.a === k);
    return f === undefined ? [s] : f.b === null ? [] : (b.series[f.b] ?? []);
  });
  for (const f of wanted) {
    const own = f.of !== "series" || f.a !== null || f.b === null ? undefined : b.series[f.b];
    if (own !== undefined) series.splice(f.b ?? 0, 0, own);
  }
  return { title: has("title") ? b.title : a.title, axes: has("axes") ? b.axes : a.axes, ...(has("data") ? { categories: b.categories, series: b.series } : { categories: a.categories, series }) };
}

/** A chart's titles, its own and its axes', as `from` has them, where `figures` has other ones than the chart. */
interface Titled {
  readonly from: XmlTokens;
  readonly figures: ChartFigures;
  /** The words alone, in the look that the chart gives them: a program that wrote `from` anew spelled out its own. */
  readonly wordsOnly: boolean;
  readonly carried: (xml: string) => string;
}
/** What stands before an axis's title, the last first. */
const BEFORE_TITLE = ["minorGridlines", "majorGridlines", "axPos", "delete", "scaling", "axId"];

export function withTitles(xml: string, { from, figures, wordsOnly, carried }: Titled): string {
  const read = tokenizeXml(xml);
  if (!read.ok) throw new Error("the chart does not read");
  const t = read.tokens;
  const e = new PartEdit("" as PartName, t);
  const [own, other] = [readChart(t), readChart(from)];
  const textOf = (tokens: XmlTokens, el: number): string => {
    const { from: a, to } = elementRange(tokens, el);
    return tokens.source.slice(a, to);
  };
  const set = (holder: number, source: number | undefined, words: string | null, put: (title: string) => void): void => {
    const [had, theirs] = [kid(t, holder, "title", CHART), source === undefined ? undefined : kid(from, source, "title", CHART)];
    if (words === null) {
      if (had !== undefined) e.cut(had);
      return;
    }
    const is = had === undefined ? "" : textOf(t, had);
    let n = 0;
    const said = !wordsOnly || !is.includes("<a:t>") || words.includes("\n") ? null : is.replace(/<a:t>[^<]*<\/a:t>/gu, () => `<a:t>${n++ === 0 ? escapeText(words) : ""}</a:t>`);
    const made = said ?? (theirs === undefined ? null : carried(textOf(from, theirs)));
    if (made === null) return;
    if (had === undefined) put(made);
    else e.replace(had, made);
  };
  const [chart, chartFrom] = [kid(t, t.root, "chart", CHART), kid(from, from.root, "chart", CHART)];
  if (chart !== undefined && figures.title !== (own.titleDeleted ? null : (own.title?.text ?? null))) {
    const [first, deleted] = [childElements(t, chart)[0], kid(t, chart, "autoTitleDeleted", CHART)];
    const mark = `<c:autoTitleDeleted val="${figures.title === null ? 1 : 0}"/>`;
    const put = (x: string): void => (first === undefined ? e.append(chart, x) : e.before(first, x));
    set(chart, chartFrom, figures.title, put);
    if (deleted !== undefined) e.replace(deleted, mark);
    else {
      const title = kid(t, chart, "title", CHART);
      if (title === undefined) put(mark);
      else e.after(title, mark);
    }
  }
  if (own.axes.length === figures.axes.length)
    own.axes.forEach((a, k) => {
      const words = figures.axes[k] ?? null;
      if (words === (a.title?.text ?? null)) return;
      set(a.el, other.axes.length === own.axes.length ? other.axes[k]?.el : undefined, words, (x) => {
        const before = BEFORE_TITLE.flatMap((name) => kid(t, a.el, name, CHART) ?? [])[0];
        if (before === undefined) e.append(a.el, x);
        else e.after(before, x);
      });
    });
  return spliceXml(xml, e.splices);
}

export function mergeChart(m: Merge, d: ChartDiff, n: ChartDiff | null, look: Act | null, now: PieceAt, slide: SlideKey | null, at: (unit: Unit) => Place): ChartAsk | null {
  const own = chartPart(now.piece);
  const act = (f: FigureDiff): Act | null => m.act(f, "figures");
  const isWanted = (f: FigureDiff): boolean => act(f) !== null;
  if (own === null || (look === null && !d.figures.some(isWanted))) return null;
  const nowIs = n?.b ?? d.a;
  const [rel, whole] = [relOf(m, now.piece.src.part, own), (): PartName | null => (m.rule.rewritten ? null : m.carrier.part(d.partB, "chart"))];
  if (n === null && !m.rule.rewritten && d.figures.every(isWanted) && (d.looks.length === 0 || look !== null)) {
    const part = whole();
    if (rel !== undefined && part !== null) m.plan.retarget(now.piece.src.part, rel, part);
    return null;
  }
  const theirs = wantedFigures(d, isWanted);
  const merged = mergedFigures(d.a, theirs, nowIs, (of, series) => {
    const f = d.figures.find((x) => x.of === of && (of !== "series" || (x.a !== null && d.a.series[x.a]?.name === series))) ?? d.figures.find((x) => x.of === "data");
    const clashed = f === undefined ? null : act(f);
    if (f === undefined || clashed === null) return false;
    const named = nowIs.series.findIndex((s) => s.name === series);
    return m.clash(clashed, { ...at(`chart ${f.of}`), ...(f.of === "series" ? { at: named < 0 ? (f.a ?? 0) : named } : {}) });
  });
  /** Writes what the chart in this part of the file does not say yet. */
  const asked = (part: PartName, was: ChartFigures, from: XmlTokens, carried: (xml: string) => string): ChartAsk | null => {
    const data = { ...merged, title: was.title, axes: was.axes };
    if (!sameFigures({ ...was, title: merged.title, axes: merged.axes }, was)) m.plan.reshape(part, (xml) => withTitles(xml, { from, figures: merged, wordsOnly: m.rule.rewritten, carried }));
    return slide === null || sameFigures(data, was) ? null : { slide, shape: now.piece.fileId, was, figures: data };
  };
  // Both gave the chart another look: one of them stands, whole.
  if (look !== null && d.looks.length > 0 && (n === null || n.looks.length === 0 || m.clash(look, at("box")))) {
    const part = whole();
    if (rel !== undefined && part !== null) {
      m.plan.retarget(now.piece.src.part, rel, part);
      // Theirs' chart came with theirs' figures: those that now has go into it.
      return asked(part, d.b, m.now.tokens(own), (xml) => xml);
    }
  }
  return asked(own, nowIs, m.theirs.tokens(d.partB), (xml) => m.carrier.markup(xml, d.partB, own));
}
