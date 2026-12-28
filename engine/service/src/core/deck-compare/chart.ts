// Two charts compared by what they draw: their titles, each category, each series by its name and each of its values,
// and the rest of the chart's part, its look. A program rounds a figure in its fifteenth place, which is none.
import type { PartName } from "@agentic-office/types";
import { readChart, type ChartRead } from "../charts/index.ts";
import { relationshipsOf } from "../opc/index.ts";
import { firstColor } from "../pml/color.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { A, attr, CHART, int, kid } from "../pml/xml.ts";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { canon, type Spelling } from "./canon.ts";
import type { Ctx, PropDiff, Properties, SideCtx } from "./ctx.ts";
import { groundOf, inkOf, type Seen } from "./seen.ts";

export interface ChartFigures {
  readonly title: string | null;
  readonly axes: readonly (string | null)[];
  readonly categories: readonly (string | number | null)[];
  readonly series: readonly {
    readonly name: string;
    readonly values: readonly (string | number | null)[];
    /** Of a scatter or a bubble chart: where each point stands across and how large it is, as one word. */
    readonly points?: string;
    /** The words that somebody typed at its points, as one word; absent where there are none, and where another program wrote the chart anew. */
    readonly labels?: string;
  }[];
}
/**
 * One thing of a chart's figures that differs: its title, an axis's, one series, or its data all together where its
 * categories or the order of its series are others.
 */
export interface FigureDiff {
  readonly of: "title" | "axis" | "series" | "data";
  /** The place of a series or an axis in each chart; null where a series is not in it, and for the others. */
  readonly a: number | null;
  readonly b: number | null;
}
export interface ChartDiff {
  readonly part: PartName;
  readonly partB: PartName;
  readonly a: ChartFigures;
  readonly b: ChartFigures;
  readonly figures: readonly FigureDiff[];
  /** What else it draws differs in: its kind, a series' colour, its legend. */
  readonly looks: readonly PropDiff[];
}

export const chartPart = (p: PieceModel): PartName | null => (p.kind === "chart" ? (p.kept?.parts[0] ?? null) : null);

function figuresOf(r: ChartRead, isAnew: boolean): ChartFigures {
  const [title, axes] = [r.titleDeleted ? null : (r.title?.text ?? null), r.axes.map((a) => a.title?.text ?? null)];
  // Points that a chart names by words instead of figures stand at 1, 2, 3 across.
  const across = (points: readonly (string | number | null)[]): readonly (string | number | null)[] => (points.some((p) => typeof p === "string") ? points.map((_, k) => k + 1) : points);
  const typed = ({ labels }: ChartRead["series"][number]): { labels?: string } => (isAnew || labels.length === 0 ? {} : { labels: JSON.stringify(labels.map((l) => [l.point, l.text.text])) });
  if (r.plots.some((p) => /^(?:scatter|bubble)/u.test(p.local)))
    return { title, axes, categories: [], series: r.series.map((s) => ({ name: s.name?.text ?? "", values: s.values.points, points: JSON.stringify([across(s.categories.points), s.sizes?.points ?? []]), ...typed(s) })) };
  const labels = r.series[0]?.categories.points ?? [];
  // A point for each category, and a category for each point, whatever the chart states of them.
  const count = Math.max(labels.length, ...r.series.map((s) => s.values.points.length));
  const whole = <T>(of: readonly (T | null)[]): (T | null)[] => Array.from({ length: count }, (_, k) => of[k] ?? null);
  return {
    title,
    axes,
    categories: whole<string | number>(labels),
    series: r.series.map((s) => ({ name: s.name?.text ?? "", values: whole<string | number>(s.values.points), ...typed(s) })),
  };
}

export function sameFigure(a: string | number | null | undefined, b: string | number | null | undefined): boolean {
  if (typeof a === "number" && typeof b === "number") return a === b || Math.abs(a - b) <= 1e-12 * Math.max(Math.abs(a), Math.abs(b));
  return (a ?? null) === (b ?? null) || String(a ?? "") === String(b ?? "");
}
const sameList = (a: readonly (string | number | null)[], b: readonly (string | number | null)[]): boolean =>
  a.length === b.length && a.every((v, k) => sameFigure(v, b[k]));

/**
 * Each line of `p` by the one of `q` it is, null for one that is gone: those of one name, in turn; then one of a new
 * name that says the same, or that stands at the place of one that is gone.
 */
export function pairedLines(p: readonly string[], q: readonly string[], alike: (i: number, j: number) => boolean): (number | null)[] {
  const left = new Set(q.keys());
  const take = (j: number): number | null => (left.delete(j) ? j : null);
  const out = p.map((name) => take([...left].find((j) => q[j] === name) ?? -1));
  const [gone, news] = [out.flatMap((j, i) => (j === null ? [i] : [])), [...left]];
  for (const i of gone) out[i] = take(news.find((j) => left.has(j) && alike(i, j)) ?? -1);
  if (gone.length === news.length) for (const i of gone) if (out[i] === null && news.includes(i)) out[i] = take(i);
  return out;
}

function figuresBetween(a: ChartFigures, b: ChartFigures): FigureDiff[] {
  const whole = (of: FigureDiff["of"], isSame: boolean): FigureDiff[] => (isSame ? [] : [{ of, a: null, b: null }]);
  const said = [
    ...whole("title", a.title === b.title),
    // Charts of other kinds have other axes, which come with the kind.
    ...(a.axes.length !== b.axes.length ? [] : a.axes.flatMap((t, k): FigureDiff[] => (t === b.axes[k] ? [] : [{ of: "axis", a: k, b: k }]))),
  ];
  if (!sameList(a.categories, b.categories)) return [...said, ...whole("data", false)];
  const pairs = pairedLines(a.series.map((s) => s.name), b.series.map((s) => s.name), (i, j) => sameList(a.series[i]?.values ?? [], b.series[j]?.values ?? []));
  const kept = pairs.flatMap((j) => (j === null ? [] : [j]));
  if (kept.some((j, k) => j <= (kept[k - 1] ?? -1))) return [...said, ...whole("data", false)];
  return [
    ...said,
    ...a.series.flatMap((s, i): FigureDiff[] => {
      const j = pairs[i] ?? null;
      const other = j === null ? undefined : b.series[j];
      return other !== undefined && s.name === other.name && s.points === other.points && s.labels === other.labels && sameList(s.values, other.values) ? [] : [{ of: "series", a: i, b: j }];
    }),
    ...b.series.flatMap((_, j): FigureDiff[] => (pairs.includes(j) ? [] : [{ of: "series", a: null, b: j }])),
  ];
}

/** What of a chart's part is its figures, or is noted there for the program alone. */
const NO_LOOK: ReadonlySet<string> = new Set(["cat", "val", "xVal", "yVal", "bubbleSize", "tx", "externalData", "extLst", "date1904", "lang", "printSettings", "userShapes", "axId", "crossAx", "idx", "order"]);

/** An element without the figures and words in it; `leave`: its own children of these names. */
function lookIn(s: Spelling, el: number, leave: ReadonlySet<string> = new Set()): string {
  const name = localName(tagName(s.t, el));
  if (name === "txPr" || name === "spPr" || name === "marker") return canon(s, el);
  const kids = childElements(s.t, el).filter((c) => !NO_LOOK.has(localName(tagName(s.t, c))) && !leave.has(localName(tagName(s.t, c))));
  return kids.length === 0 ? canon({ ...s, without: new Set(childElements(s.t, el)) }, el) : `<${name}>${kids.map((c) => lookIn(s, c)).join("")}</>`;
}

interface ChartSide {
  readonly side: SideCtx;
  readonly slide: SlideModel | null;
  readonly part: PartName;
  readonly t: XmlTokens;
  readonly r: ChartRead;
}

/** The colour a series is drawn in: its own, else the theme's accent of its turn; null where a style of the chart gives it. */
function seriesInk(x: ChartSide, k: number): Seen | null {
  const s = x.r.series[k];
  const ground = x.slide === null ? null : groundOf(x.side.s, x.slide);
  if (s === undefined || ground === null) return null;
  const pr = kid(x.t, s.el, "spPr", CHART);
  const solid = (el: number | undefined): number | undefined => (el === undefined ? undefined : kid(x.t, el, "solidFill", A));
  const line = pr === undefined ? undefined : kid(x.t, pr, "ln", A);
  const isLine = /^(?:line|radar|scatter)/u.test(x.r.plots[s.plot]?.local ?? "");
  const own = isLine ? (solid(line) ?? solid(pr)) : solid(pr);
  const colour = own === undefined ? null : firstColor(x.t, own);
  if (colour !== null) return inkOf(colour, ground);
  if (pr !== undefined && childElements(x.t, pr).length > 0) return null;
  const idx = int(attr(x.t, kid(x.t, s.el, "idx", CHART) ?? s.el, "val")) ?? k;
  return idx > 5 ? null : inkOf({ slot: `accent${idx + 1}` as "accent1", mods: [] }, ground);
}

/** What a chart draws beside its figures, by what a person calls it. Its series are named where both charts have them. */
function looksOf(ctx: Ctx, x: ChartSide, both: ReadonlySet<string>): Properties {
  const s = x.side.spelling(x.part);
  const [stated, seen] = [new Map<string, string>([["kind", x.r.plots.map((p) => p.words).join(" and ")]]), new Map<string, Seen>()];
  x.r.series.forEach((ser, k) => {
    const name = ser.name?.text ?? "";
    if (!both.has(name)) return;
    const ink = seriesInk(x, k);
    if (ink !== null) seen.set(`colour of "${name}"`, ink);
    const pr = kid(x.t, ser.el, "spPr", CHART);
    if (pr !== undefined) stated.set(`colour of "${name}"`, canon(s, pr));
    if (!ctx.rewritten) stated.set(`look of "${name}"`, lookIn(s, ser.el, new Set(["spPr"])));
  });
  if (ctx.rewritten) return { stated, seen };
  const top = childElements(x.t, x.t.root);
  const chart = top.find((c) => localName(tagName(x.t, c)) === "chart");
  const area = chart === undefined ? undefined : kid(x.t, chart, "plotArea", CHART);
  const put = (key: string, el: number | undefined, leave?: ReadonlySet<string>): void => void (el !== undefined && stated.set(key, lookIn(s, el, leave)));
  put("legend", chart === undefined ? undefined : kid(x.t, chart, "legend", CHART));
  if (x.r.title !== null && chart !== undefined) put("title look", kid(x.t, chart, "title", CHART));
  for (const c of area === undefined ? [] : childElements(x.t, area)) {
    const name = localName(tagName(x.t, c));
    const key = /Ax$/u.test(name) ? "axes" : name === "layout" ? "layout" : name === "spPr" ? "background" : "plot";
    stated.set(key, `${stated.get(key) ?? ""}${lookIn(s, c, new Set(["ser", "title"]))}`);
  }
  const rest = [...top, ...(chart === undefined ? [] : childElements(x.t, chart))].filter((c) => !["chart", "plotArea", "legend", "title", "autoTitleDeleted"].includes(localName(tagName(x.t, c))) && !NO_LOOK.has(localName(tagName(x.t, c))));
  stated.set("other look", rest.map((c) => canon(s, c)).join("") + drawnBeside(x.side, x.part));
  return { stated, seen };
}

/** The parts beside the chart's own that draw it: what somebody drew on it, a palette of its own. */
const drawnBeside = (side: SideCtx, part: PartName): string =>
  relationshipsOf(side.s.doc, part)
    .flatMap((r) => (r.part !== null && /\/(?:chartUserShapes|themeOverride)$/u.test(r.type) ? [canon(side.spelling(r.part), side.tokens(r.part).root)] : []))
    .join("");

/**
 * What a program that writes a chart anew says of it where the other left it to be drawn: the title of a lone series,
 * an axis's, and the plain numbers of points whose names no axis shows.
 */
function unsaid(a: ChartFigures, b: ChartFigures, sameTitle: boolean): Partial<ChartFigures> {
  const one = (w: string | null): string => (w ?? "").replace(/\s+/gu, " ").trim();
  const used = (c: ChartFigures): string => JSON.stringify(c.categories.slice(0, c.categories.findLastIndex((v) => v !== null && v !== "") + 1));
  const counted = (c: ChartFigures): boolean => c.categories.every((v, k) => Number(v) === k + 1);
  return {
    ...(sameTitle || one(a.title) === one(b.title) ? { title: b.title } : {}),
    ...(JSON.stringify(a.axes.flatMap((v) => (v === null || v === "" ? [] : [one(v)])).sort()) === JSON.stringify(b.axes.flatMap((v) => (v === null || v === "" ? [] : [one(v)])).sort()) ? { axes: b.axes } : {}),
    ...(used(a) === used(b) || counted(a) !== counted(b) ? { categories: b.categories } : {}),
  };
}

/** The title a chart draws: its own, or where it leaves that to the program, its one series' name. */
function drawnTitle(x: ChartSide): string | null {
  const { r, t } = x;
  if (r.titleDeleted) return null;
  if (r.title !== null) return r.title.text;
  const chart = kid(t, t.root, "chart", CHART);
  const has = chart !== undefined && kid(t, chart, "title", CHART) !== undefined;
  const lone = r.series.length === 1 ? (r.series[0]?.name?.text ?? null) : null;
  return lone ?? (has ? "Chart Title" : null);
}

export function compareCharts(ctx: Ctx, x: { readonly slide: SlideModel | null; readonly piece: PieceModel }, y: { readonly slide: SlideModel | null; readonly piece: PieceModel }): ChartDiff | null {
  const [part, partB] = [chartPart(x.piece), chartPart(y.piece)];
  if (part === null || partB === null) return null;
  const read = (side: SideCtx, slide: SlideModel | null, p: PartName): ChartSide => {
    const t = side.tokens(p);
    return { side, slide, part: p, t, r: readChart(t) };
  };
  const [p, q] = [read(ctx.a, x.slide, part), read(ctx.b, y.slide, partB)];
  if (p.t.source === q.t.source) return null;
  const [a, b] = [figuresOf(p.r, ctx.rewritten), figuresOf(q.r, ctx.rewritten)];
  const figures = figuresBetween(ctx.rewritten ? { ...a, ...unsaid(a, b, drawnTitle(p) === drawnTitle(q)) } : a, b);
  const names = new Set(a.series.map((s) => s.name).filter((n) => b.series.some((s) => s.name === n)));
  // A title that came or went is told by its words.
  const looks = ctx.differing("chart", looksOf(ctx, p, names), looksOf(ctx, q, names)).filter((d) => d.key !== "chart title look" || (d.a !== null && d.b !== null));
  return figures.length > 0 || looks.length > 0 ? { part, partB, a, b, figures, looks } : null;
}
