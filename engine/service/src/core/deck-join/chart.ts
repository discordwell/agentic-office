// A chart of theirs brought onto now's. Where now left the chart alone and theirs was not written anew, theirs comes
// over whole, its workbook with it. Else only the figures that theirs changed do, each at its series and category, and
// are written by the engine's own chart writer once the rest of the join stands.
import type { Act, Place, Unit } from "../deck-compare/acts.ts";
import { chartPart, pairedLines, sameFigure, type ChartDiff, type ChartFigures, type FigureDiff } from "../deck-compare/chart.ts";
import type { PieceAt } from "../deck-compare/pair-pieces.ts";
import { readChart } from "../charts/index.ts";
import { relationshipsOf } from "../opc/index.ts";
import { attr, CHART, kid } from "../pml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { spliceXml } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { PartEdit } from "./edit.ts";
import { mergedFigures, type MergedSeries } from "./figures.ts";
import type { PartName, SlideKey } from "@agentic-office/types";
import type { Merge } from "./merge.ts";

/** A chart with the figures it is to draw. */
export interface ChartAsk {
  readonly slide: SlideKey;
  readonly shape: number;
  /** null: those it has. */
  readonly categories: readonly string[] | null;
  /** All its series in their order, each by its place in the chart as it is, null for a new one. */
  readonly series: readonly { readonly from: number | null; readonly name: string; readonly values: readonly (number | null)[] }[];
  /** Where it is in now. */
  readonly at: Place;
}

/** The relationship by which a slide leads to a chart. */
const relOf = (m: Merge, part: PartName, chart: PartName) => relationshipsOf(m.now.s.doc, part).find((r) => r.part === chart);

/** Theirs' figures, with those that are not wanted as the base has them. */
function wantedFigures({ a, b, figures }: ChartDiff, isWanted: (f: FigureDiff) => boolean): ChartFigures {
  const wanted = figures.filter(isWanted);
  const of = (what: FigureDiff["of"], n: number | null): FigureDiff | undefined => wanted.find((f) => f.of === what && f.a === n);
  const series = a.series.flatMap((s, k) => {
    const f = of("series", k);
    return f === undefined ? [s] : f.b === null ? [] : (b.series[f.b] ?? []);
  });
  for (const f of wanted) {
    const own = f.of !== "series" || f.a !== null || f.b === null ? undefined : b.series[f.b];
    if (own !== undefined) series.splice(f.b ?? 0, 0, own);
  }
  return {
    title: of("title", null) === undefined ? a.title : b.title,
    axes: a.axes.map((t, k) => (of("axis", k) === undefined ? t : (b.axes[k] ?? null))),
    ...(of("data", null) === undefined ? { categories: a.categories, series } : { categories: b.categories, series: b.series }),
  };
}

/** A chart's titles, its own and its axes', as `from` has them, where `figures` has other ones than the chart. */
interface Titled {
  readonly from: XmlTokens;
  readonly figures: Pick<ChartFigures, "title" | "axes">;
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

/** What stands after the labels of a series. */
const AFTER_LABELS = ["trendline", "errBars", "cat", "xVal", "val", "yVal"];

/** A chart's series, by its place in it and in `from`, with the labels that somebody typed at its points as `from` has them. */
function withLabels(xml: string, from: XmlTokens, pairs: readonly (readonly [own: number, theirs: number])[], carried: (xml: string) => string): string {
  const read = tokenizeXml(xml);
  if (!read.ok) throw new Error("the chart does not read");
  const t = read.tokens;
  const e = new PartEdit("" as PartName, t);
  const [own, other] = [readChart(t), readChart(from)];
  const textOf = (el: number): string => carried(from.source.slice(elementRange(from, el).from, elementRange(from, el).to));
  const labelsIn = (x: XmlTokens, all: number | undefined): Map<string, number> => new Map((all === undefined ? [] : childElements(x, all)).flatMap((c) => (localName(tagName(x, c)) === "dLbl" ? [[attr(x, kid(x, c, "idx", CHART) ?? c, "val") ?? "", c] as const] : [])));
  for (const [k, j] of pairs) {
    const [mine, theirs] = [own.series[k], other.series[j]];
    if (mine === undefined || theirs === undefined) continue;
    const [all, source] = [kid(t, mine.el, "dLbls", CHART), kid(from, theirs.el, "dLbls", CHART)];
    if (all === undefined) {
      const next = childElements(t, mine.el).find((c) => AFTER_LABELS.includes(localName(tagName(t, c))));
      if (source !== undefined && next !== undefined) e.before(next, textOf(source));
      continue;
    }
    const [had, has] = [labelsIn(t, all), labelsIn(from, source)];
    const typed = (labels: readonly { readonly point: number }[]): Set<string> => new Set(labels.map((l) => String(l.point)));
    const [was, is] = [typed(mine.labels), typed(theirs.labels)];
    const first = childElements(t, all)[0];
    for (const point of new Set([...was, ...is])) {
      const [a, b] = [had.get(point), has.get(point)];
      if (!is.has(point) || b === undefined) {
        if (a !== undefined) e.cut(a);
      } else if (a !== undefined) e.replace(a, textOf(b));
      else if (first === undefined) e.append(all, textOf(b));
      else e.before(first, textOf(b));
    }
  }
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
  const merged = mergedFigures(d.a, theirs, nowIs, (of, line, wrote) => {
    const isIt = (f: FigureDiff): boolean => f.of === of && (of === "axis" ? f.a === line.b : of !== "series" || (line.b === null ? f.a === null && d.b.series[f.b ?? -1]?.name === theirs.series[line.t ?? -1]?.name : f.a === line.b));
    // A category that now took out comes back for the figures that theirs wrote in it, a change of their series.
    const f = d.figures.find(isIt) ?? d.figures.find((x) => x.of === "data") ?? (wrote === "theirs" ? d.figures.find((x) => x.of === "series" && isWanted(x)) : undefined);
    const clashed = f === undefined ? null : act(f);
    if (f === undefined || clashed === null) return wrote === "theirs";
    const place = at(`chart ${f.of}`);
    const nth = f.of === "axis" ? nowIs.axes.slice(0, line.n ?? 0).filter((t) => t !== null).length : (line.n ?? 0);
    const isThere = (f.of !== "series" && f.of !== "axis") || (of === f.of && line.n !== null);
    return m.clash(clashed, !isThere ? null : of === "series" || of === "axis" ? { ...place, at: nth } : place, wrote);
  });
  /** Writes what the chart in this part of the file does not say yet. `placeIn`: a series' place in it. */
  const asked = (part: PartName, was: ChartFigures, placeIn: (s: MergedSeries) => number | null, from: XmlTokens, carried: (xml: string) => string): ChartAsk | null => {
    if (merged.title !== was.title || merged.axes.some((t, k) => t !== was.axes[k])) m.plan.reshape(part, (xml) => withTitles(xml, { from, figures: merged, wordsOnly: m.rule.rewritten, carried }));
    // Words at a point are of the side that changed them; of both, one side's, whole. `part` is now's chart, or theirs' whole.
    const isOnNow = from === m.theirs.tokens(d.partB);
    const labelled = merged.series.flatMap((s): (readonly [number, number])[] => {
      const [b, to, t, own_] = [s.b === null ? undefined : d.a.series[s.b], placeIn(s), s.t === null ? undefined : theirs.series[s.t], s.n === null ? undefined : nowIs.series[s.n]];
      if (b === undefined || to === null) return [];
      if (!isOnNow) return own_ === undefined || s.n === null || own_.labels === b.labels ? [] : [[to, s.n]];
      const j = t === undefined ? -1 : d.b.series.indexOf(t);
      if (t === undefined || j < 0 || t.labels === b.labels || own_?.labels === t.labels) return [];
      const f = d.figures.find((x) => x.of === "series" && x.b === j) ?? d.figures.find((x) => x.of === "data");
      const wanted = f === undefined ? null : act(f);
      return wanted === null || (own_?.labels !== b.labels && !m.clash(wanted, at("box"))) ? [] : [[to, j]];
    });
    if (labelled.length > 0) m.plan.reshape(part, (xml) => withLabels(xml, from, labelled, carried));
    const isSame = (x: readonly (string | number | null)[], y: readonly (string | number | null)[]): boolean => x.length === y.length && x.every((v, k) => sameFigure(v, y[k]));
    const [labels, series] = [merged.categories.map((c) => c.label), merged.series.map((s) => ({ from: placeIn(s), name: s.name, values: s.values }))];
    const isAsIs = isSame(labels, was.categories) && series.length === was.series.length && series.every((s, k) => s.from === k && s.name === was.series[k]?.name && isSame(s.values, was.series[k].values));
    if (slide === null || isAsIs) return null;
    const figure = (v: string | number | null): number | null => (typeof v === "number" ? v : v === null || v.trim() === "" || Number.isNaN(Number(v)) ? null : Number(v));
    return { slide, shape: now.piece.fileId, categories: isSame(labels, was.categories) ? null : labels.map((v) => String(v ?? "")), series: series.map((s) => ({ ...s, values: s.values.map(figure) })), at: at("box") };
  };
  // The writer sets no point of a scatter or a bubble chart: where both changed some, the points of one stand, whole.
  const ofPoints = (f: FigureDiff): boolean => f.of === "series" || f.of === "data";
  if (nowIs.series.some((s) => s.points !== undefined) && d.figures.some((f) => ofPoints(f) && isWanted(f))) {
    const acts = d.figures.flatMap((f) => (ofPoints(f) ? (act(f) ?? []) : []));
    const [others, part] = [(n?.looks.length ?? 0) + (n?.figures.filter(ofPoints).length ?? 0), whole()];
    if (part === null || rel === undefined || (others > 0 && !acts.map((a) => m.clash(a, at("box"))).includes(true))) return asked(own, { ...nowIs, categories: merged.categories.map((c) => c.label), series: merged.series }, (s) => merged.series.indexOf(s), m.theirs.tokens(d.partB), (xml) => m.carrier.markup(xml, d.partB, own));
    m.plan.retarget(now.piece.src.part, rel, part);
    return asked(part, { ...d.b, categories: merged.categories.map((c) => c.label), series: merged.series }, (s) => merged.series.indexOf(s), m.now.tokens(own), (xml) => xml);
  }
  // Both gave the chart another look: one of them stands, whole.
  if (look !== null && d.looks.length > 0 && (n === null || n.looks.length === 0 || m.clash(look, at("box")))) {
    const part = whole();
    if (rel !== undefined && part !== null) {
      m.plan.retarget(now.piece.src.part, rel, part);
      // Theirs' chart came with theirs' figures: those that now has go into it.
      const own_ = pairedLines(merged.series.map((s) => s.name), d.b.series.map((s) => s.name), (i, j) => {
        const [x, y] = [merged.series[i]?.values ?? [], d.b.series[j]?.values ?? []];
        return x.length === y.length && x.every((v, k) => sameFigure(v, y[k]));
      });
      return asked(part, d.b, (s) => own_[merged.series.indexOf(s)] ?? null, m.now.tokens(own), (xml) => xml);
    }
  }
  return asked(own, nowIs, (s) => s.n, m.theirs.tokens(d.partB), (xml) => m.carrier.markup(xml, d.partB, own));
}
