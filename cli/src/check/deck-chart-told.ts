// A sentence on a chart's own slide that gives one of its points, "Berths made 31 in Q3", and stands as it was while the
// chart draws another value there. Certain, since the sentence names the category, and the series too where the figure is
// a short one, and gave that very value before. One that names no point, "the crop came to 14.2 tonnes", is told where the
// chart or the slide says that tonnes are what it draws.
import { decimalsOf, figuresIn, telling, worthOf } from "@agentic-office/service/ao";
import { cut, every, listed, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { titleText } from "@agentic-office/service/core";
import { readChart, type ChartRead } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import { plainText } from "@agentic-office/service/core/pieces";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

/** A value a chart draws. `series`: null where it has one alone, which a sentence need not name. */
interface Point {
  readonly series: string | null;
  readonly measure: string;
  readonly category: string;
  readonly value: number;
}

/** What a series draws, by its name without its figures: "Dues 2030" and "Dues 2031" are one measure, "Dues" and "Members" two. */
export const measureOf = (name: string | undefined): string => (name?.toLowerCase().match(/\p{L}+/gu) ?? []).join(" ");

export const chartsOn = ({ doc }: DeckRead, s: SlideModel): { readonly piece: PieceModel; readonly read: ChartRead }[] =>
  every(s.pieces).flatMap((piece) =>
    piece.kind !== "chart" || piece.hidden
      ? []
      : (piece.kept?.parts ?? []).flatMap((part) => {
          const x = partXml(doc, part);
          const read = x?.ok === true ? readChart(x.xml.tokens) : null;
          return read === null ? [] : [{ piece, read }];
        }),
  );

const pointsOf = ({ series }: ChartRead): Point[] =>
  series.flatMap((s) =>
    s.values.points.flatMap((value, k): Point[] => {
      const category = String(s.categories.points[k] ?? "").trim();
      return typeof value !== "number" || category === "" ? [] : [{ series: series.length === 1 ? null : (s.name?.text.trim() ?? ""), measure: measureOf(s.name?.text), category, value }];
    }),
  );

const linesOn = (s: SlideModel): string[] => every(s.pieces).flatMap((p) => (p.hidden ? [] : (p.text?.paragraphs ?? []).map((x) => plainText(x).trim())));
const sentences = (line: string): string[] => line.split(/(?<=[.!?;])\s+/u).filter((t) => /\d/u.test(t));

const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
const names = (sentence: string, name: string | null): boolean => name === null || (name !== "" && new RegExp(`(?<![\\p{L}\\p{N}])${escaped(name)}(?![\\p{L}\\p{N}])`, "iu").test(sentence));

type Figure = ReturnType<typeof figuresIn>[number];
/** Whether a figure is the value, as far as it is rounded there; a share may be drawn as 0.42 and told as 42%, and 1,200,000 told as £1.2m. */
export function gives(figure: Figure, value: number): boolean {
  const is = (v: number): boolean => Number(Math.abs(v).toFixed(decimalsOf(figure))) === Number(figure.n);
  return is(value) || (figure.unit === "%" && is(value * 100)) || (Number(figure.n) !== 0 && is((value * Number(figure.n)) / worthOf(figure).n));
}

interface Stale {
  readonly text: string;
  readonly point: Point;
}

const isSame = (a: Point, b: Point): boolean => a.series === b.series && a.measure === b.measure && a.category === b.category;

/** The figures of a sentence that the old chart drew for a point it names, and the new one does for none that it names. A
 *  long figure tells its point by the category alone: "August was best, with 201 crates". */
function staleIn(sentence: string, old: readonly Point[], now: readonly Point[]): Stale[] {
  const [had, has] = [old, now].map((ps) => ps.filter((p) => names(sentence, p.category))) as [Point[], Point[]];
  const figures = figuresIn(sentence);
  return figures.flatMap((f): Stale[] => {
    if (has.some((p) => gives(f, p.value))) return [];
    const was = had.filter((p) => (telling(f) || names(sentence, p.series)) && gives(f, p.value));
    const point = has.find((p) => was.length === 1 && was[0] !== undefined && isSame(p, was[0]));
    return point === undefined || point.category === f.text || figures.some((x) => gives(x, point.value)) ? [] : [{ text: f.text.trim(), point }];
  });
}

/** The words of what a slide's charts draw, cut to what their forms share: the series', the axes' and the titles'. */
function drawnThings(s: SlideModel, charts: readonly ChartRead[]): ReadonlySet<string> {
  const said = [titleText(s) ?? "", ...charts.flatMap((c) => [c.title?.text ?? "", ...c.axes.map((a) => a.title?.text ?? ""), ...c.series.map((x) => x.name?.text ?? "")])];
  return new Set(said.flatMap((t) => (t.match(/\p{L}{3,}/gu) ?? []).map((w) => w.toLowerCase().slice(0, 5))));
}

/** The long figures of a sentence that names no point, each the value of one that the old chart drew and of none now, and
 *  counting what the chart draws. */
function staleOf(sentence: string, old: readonly Point[], now: readonly Point[], things: ReadonlySet<string>): Stale[] {
  if ([...old, ...now].some((p) => names(sentence, p.category))) return [];
  const figures = figuresIn(sentence);
  return figures.flatMap((f): Stale[] => {
    if (!telling(f) || !things.has(f.of[0] ?? "") || now.some((p) => gives(f, p.value))) return [];
    const [was, ...others] = old.filter((p) => gives(f, p.value));
    const point = now.find((p) => was !== undefined && isSame(p, was));
    return point === undefined || others.length > 0 || figures.some((x) => gives(x, point.value)) ? [] : [{ text: f.text.trim(), point }];
  });
}

const said = ({ point: { series, category, value } }: Stale): string => `${String(Number(value.toPrecision(6)))} for ${series === null ? "" : `"${cut(series)}" in `}"${cut(category)}"`;

export function chartTold({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  if (was === null) return [];
  const before = was.deck.slides.map((s) => ({ lines: new Set(linesOn(s)), charts: chartsOn(was, s) }));
  return now.deck.slides.flatMap((s, i) => {
    const charts = s.hidden ? [] : chartsOn(now, s);
    if (charts.length === 0) return [];
    return [...new Set(linesOn(s))].flatMap((line) => {
      const old = before.filter((b) => b.lines.has(line)).flatMap((b) => b.charts.flatMap((c) => pointsOf(c.read)));
      const points = charts.flatMap((c) => pointsOf(c.read));
      const things = drawnThings(s, charts.map((c) => c.read));
      return old.length === 0 ? [] : sentences(line).flatMap((sentence): Finding[] => {
        const stale = [...staleIn(sentence, old, points), ...staleOf(sentence, old, points, things)];
        return stale.length === 0 ? [] : [{
          key: `chart told ${sentence}`,
          at: `slide ${i + 1} ("${cut(sentence)}")`,
          seen: `it still says ${listed(stale.map((x) => `"${x.text}"`))}, where the chart on the slide now draws ${listed(stale.map(said))}`,
          fix: "Give what the chart draws now, and see whether the rest of the sentence still holds",
          rank: 1,
        }];
      });
    });
  });
}
