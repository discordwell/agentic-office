// A sentence on a chart's own slide that gives one of its points, "Berths made 31 in Q3", and stands as it was while the
// chart draws another value there. Certain, short as the figure is, since the sentence names the series and the category
// and gave that very value before; a figure of three digits or more is found wherever it stands (ao/stale/figures.ts).
import { figuresIn, telling } from "@agentic-office/service/ao";
import { cut, every, listed, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { readChart, type ChartRead } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import { plainText } from "@agentic-office/service/core/pieces";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

/** A value a chart draws. `series`: null where it has one alone, which a sentence need not name. */
interface Point {
  readonly series: string | null;
  readonly category: string;
  readonly value: number;
}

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
      return typeof value !== "number" || category === "" ? [] : [{ series: series.length === 1 ? null : (s.name?.text.trim() ?? ""), category, value }];
    }),
  );

const linesOn = (s: SlideModel): string[] => every(s.pieces).flatMap((p) => (p.hidden ? [] : (p.text?.paragraphs ?? []).map((x) => plainText(x).trim())));
const sentences = (line: string): string[] => line.split(/(?<=[.!?;])\s+/u).filter((t) => /\d/u.test(t));

const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
const names = (sentence: string, name: string | null): boolean => name === null || (name !== "" && new RegExp(`(?<![\\p{L}\\p{N}])${escaped(name)}(?![\\p{L}\\p{N}])`, "iu").test(sentence));

type Figure = ReturnType<typeof figuresIn>[number];
/** Whether a figure is the value, as far as it is rounded there; a share may be drawn as 0.42 and told as 42%. */
function gives({ n, unit }: Figure, value: number): boolean {
  const places = n.split(".")[1]?.length ?? 0;
  const is = (v: number): boolean => Number(Math.abs(v).toFixed(places)) === Number(n);
  return is(value) || (unit === "%" && is(value * 100));
}

interface Stale {
  readonly text: string;
  readonly point: Point;
}

/** The figures of a sentence that the old chart drew for a point it names, and the new one does for none that it names. */
function staleIn(sentence: string, old: readonly Point[], now: readonly Point[]): Stale[] {
  const named = (ps: readonly Point[]): Point[] => ps.filter((p) => names(sentence, p.series) && names(sentence, p.category));
  const [had, has] = [named(old), named(now)];
  return figuresIn(sentence).flatMap((f): Stale[] => {
    if (telling(f) || has.some((p) => gives(f, p.value))) return [];
    const was = had.filter((p) => gives(f, p.value));
    const point = has.find((p) => was.length === 1 && p.series === was[0]?.series && p.category === was[0]?.category);
    return point === undefined || point.category === f.text ? [] : [{ text: f.text.trim(), point }];
  });
}

const said = ({ point: { series, category, value } }: Stale): string => `${String(Number(value.toPrecision(6)))} for ${series === null ? "" : `"${cut(series)}" in `}"${cut(category)}"`;

export function chartTold({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const before = was.deck.slides.map((s) => ({ lines: new Set(linesOn(s)), charts: chartsOn(was, s) }));
  return now.deck.slides.flatMap((s, i) => {
    const charts = s.hidden ? [] : chartsOn(now, s);
    if (charts.length === 0) return [];
    return [...new Set(linesOn(s))].flatMap((line) => {
      const old = before.filter((b) => b.lines.has(line)).flatMap((b) => b.charts.flatMap((c) => pointsOf(c.read)));
      const points = charts.flatMap((c) => pointsOf(c.read));
      return old.length === 0 ? [] : sentences(line).flatMap((sentence): Finding[] => {
        const stale = staleIn(sentence, old, points);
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
