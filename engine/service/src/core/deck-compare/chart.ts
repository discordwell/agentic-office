// Two charts compared by what they draw: their titles, each category, each series by its name and each of its values,
// and the rest of the chart's part, its look. A program rounds a figure in its fifteenth place, which is none.
import type { PartName } from "@agentic-office/types";
import { readChart, type ChartRead } from "../charts/index.ts";
import { relationshipsOf } from "../opc/index.ts";
import type { PieceModel } from "../pml/index.ts";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { canon, type Spelling } from "./canon.ts";
import type { Ctx, SideCtx } from "./ctx.ts";

export interface ChartFigures {
  readonly title: string | null;
  readonly axes: readonly (string | null)[];
  readonly categories: readonly (string | number | null)[];
  readonly series: readonly { readonly name: string; readonly values: readonly (string | number | null)[] }[];
}
export interface ChartDiff {
  readonly part: PartName;
  readonly partB: PartName;
  readonly a: ChartFigures;
  readonly b: ChartFigures;
  /** A word or a figure of it differs. */
  readonly figures: boolean;
  /** Its kind, colours, axes or anything else it draws differs. */
  readonly look: boolean;
}

export const chartPart = (p: PieceModel): PartName | null => (p.kind === "chart" ? (p.kept?.parts[0] ?? null) : null);

function figuresOf(r: ChartRead): ChartFigures {
  return {
    title: r.titleDeleted ? null : (r.title?.text ?? null),
    axes: r.axes.map((a) => a.title?.text ?? null),
    categories: r.series[0]?.categories.points ?? [],
    series: r.series.map((s) => ({ name: s.name?.text ?? "", values: s.values.points })),
  };
}

export function sameFigure(a: string | number | null | undefined, b: string | number | null | undefined): boolean {
  if (typeof a === "number" && typeof b === "number") return a === b || Math.abs(a - b) <= 1e-12 * Math.max(Math.abs(a), Math.abs(b));
  return (a ?? null) === (b ?? null) || String(a ?? "") === String(b ?? "");
}
const sameList = (a: readonly (string | number | null)[], b: readonly (string | number | null)[]): boolean =>
  a.length === b.length && a.every((v, k) => sameFigure(v, b[k]));

export const sameFigures = (a: ChartFigures, b: ChartFigures): boolean =>
  a.title === b.title &&
  sameList(a.axes, b.axes) &&
  sameList(a.categories, b.categories) &&
  a.series.length === b.series.length &&
  a.series.every((s, k) => s.name === b.series[k]?.name && sameList(s.values, b.series[k].values));

/** What of a chart's part is its figures, or is noted there for the program alone. */
const NO_LOOK: ReadonlySet<string> = new Set(["cat", "val", "xVal", "yVal", "bubbleSize", "tx", "externalData", "extLst", "date1904", "lang", "printSettings", "userShapes", "axId", "crossAx"]);

function lookIn(s: Spelling, el: number): string {
  const name = localName(tagName(s.t, el));
  if (name === "txPr" || name === "spPr" || name === "marker") return canon(s, el);
  const kids = childElements(s.t, el).filter((c) => !NO_LOOK.has(localName(tagName(s.t, c))));
  return kids.length === 0 ? canon(s, el) : `<${name}>${kids.map((c) => lookIn(s, c)).join("")}</>`;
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
function unsaid(a: ChartFigures, b: ChartFigures): Partial<ChartFigures> {
  const one = (w: string | null): string => (w ?? "").replace(/\s+/gu, " ").trim();
  const used = (c: ChartFigures): string => JSON.stringify(c.categories.slice(0, c.categories.findLastIndex((v) => v !== null && v !== "") + 1));
  const counted = (c: ChartFigures): boolean => c.categories.every((v, k) => Number(v) === k + 1);
  return {
    ...(a.title === null || b.title === null || one(a.title) === one(b.title) ? { title: b.title } : {}),
    ...(a.axes.length !== b.axes.length || a.axes.some((v, k) => v === null || b.axes[k] == null) ? { axes: b.axes } : {}),
    ...(used(a) === used(b) || counted(a) !== counted(b) ? { categories: b.categories } : {}),
  };
}

export function compareCharts(ctx: Ctx, x: PieceModel, y: PieceModel): ChartDiff | null {
  const [part, partB] = [chartPart(x), chartPart(y)];
  if (part === null || partB === null) return null;
  const read = (side: SideCtx, p: PartName): { t: XmlTokens; r: ChartRead } => {
    const t = side.tokens(p);
    return { t, r: readChart(t) };
  };
  const [p, q] = [read(ctx.a, part), read(ctx.b, partB)];
  if (p.t.source === q.t.source) return null;
  const [a, b] = [figuresOf(p.r), figuresOf(q.r)];
  const figures = !sameFigures(ctx.rewritten ? { ...a, ...unsaid(a, b) } : a, b);
  // A program that writes the chart anew writes its look out in its own way, all of it; its kind alone is telling then.
  const kinds = (r: ChartRead): string => r.plots.map((k) => k.words).join(" and ");
  const look = ctx.rewritten
    ? kinds(p.r) !== kinds(q.r)
    : lookIn(ctx.a.spelling(part), p.t.root) + drawnBeside(ctx.a, part) !== lookIn(ctx.b.spelling(partB), q.t.root) + drawnBeside(ctx.b, partB);
  return figures || look ? { part, partB, a, b, figures, look } : null;
}
