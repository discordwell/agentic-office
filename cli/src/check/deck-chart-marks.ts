// What was set by hand on one point of a chart and went by the point's number while the chart's figures were written
// anew, as python-pptx's `chart.replace_data` leaves it: a colour that picks a bar out, on another bar now, and a label
// typed on it, which stands over another bar or gives the figure of before.
import { figuresIn } from "@agentic-office/service/ao";
import { cut, every, slideName, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { isTyped, pointLooks, readChart } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { SlideModel } from "@agentic-office/service/core/pml";
import { gives } from "./deck-chart-told.ts";
import type { DeckLook } from "./parts.ts";

/** The points of a series from which on a look of their own picks some out; and how many of them at most, as a share. */
const POINTS = 3;
const PICKED = 1 / 3;

/** One series of a chart: its points' names and values, and what was set on some of them by their number. */
interface Marked {
  readonly chart: string;
  readonly series: string;
  readonly names: readonly string[];
  readonly values: readonly (number | null)[];
  readonly looks: ReadonlyMap<number, string>;
  readonly labels: ReadonlyMap<number, string>;
}

function markedIn({ doc }: DeckRead, s: SlideModel): Marked[] {
  return every(s.pieces).flatMap((p) =>
    p.kind !== "chart" || p.hidden
      ? []
      : (p.kept?.parts ?? []).flatMap((part): Marked[] => {
          const x = partXml(doc, part);
          const read = x?.ok === true ? readChart(x.xml.tokens) : null;
          if (x?.ok !== true || read === null || read.ex) return [];
          const t = x.xml.tokens;
          return read.series.map((r) => ({
            ...{ chart: p.name, series: r.name?.text.trim() ?? "" },
            names: r.categories.points.map((c) => String(c ?? "").trim()),
            values: r.values.points.map((v) => (typeof v === "number" ? v : null)),
            // Each slice of a pie has a colour of its own, by its place.
            looks: /pie|doughnut/u.test(read.plots[r.plot]?.words ?? "") ? new Map() : pointLooks(t, r),
            labels: new Map(r.labels.filter((l) => isTyped(t, l)).map((l) => [l.point, l.text.text.trim()] as const)),
          }));
        }),
  );
}

/** Whether the points marked are those with the highest values, or with the lowest, or the last or the first ones: then the marks say that, and no name. */
function tells({ values }: Marked, marks: readonly number[]): { readonly high: boolean; readonly low: boolean; readonly last: boolean; readonly first: boolean } {
  const [on, off] = [values.filter((_, i) => marks.includes(i)), values.filter((_, i) => !marks.includes(i))].map((vs) => (vs ?? []).filter((v) => v !== null));
  const some = (on ?? []).length > 0 && (off ?? []).length > 0;
  const end = values.length - marks.length;
  return {
    high: some && Math.min(...(on ?? [])) > Math.max(...(off ?? [])),
    low: some && Math.max(...(on ?? [])) < Math.min(...(off ?? [])),
    last: marks.every((i) => i >= end),
    first: marks.every((i) => i < marks.length),
  };
}
function sameSense(old: Marked, now: Marked, marks: readonly number[]): boolean {
  const [a, b] = [tells(old, marks), tells(now, marks)];
  return (a.high && b.high) || (a.low && b.low) || (a.last && b.last) || (a.first && b.first);
}

const alone = (names: readonly string[]): boolean => names.length >= POINTS && names.every((n) => n !== "") && new Set(names).size === names.length;
const place = (n: number): string => `${n + 1}${n % 10 === 0 && n !== 10 ? "st" : n % 10 === 1 && n !== 11 ? "nd" : n % 10 === 2 && n !== 12 ? "rd" : "th"}`;
const plain = (v: number): string => String(Number(v.toPrecision(6)));

/** Where the point that stood `i`th stands now; null where the points are not told by their names, or stand as they stood. */
function movedTo(old: Marked, now: Marked, i: number): { readonly from: string; readonly is: string; readonly to: number } | null {
  const [from, is] = [old.names[i], now.names[i]];
  if (from === undefined || is === undefined || from === is || !alone(old.names) || !alone(now.names)) return null;
  const to = now.names.indexOf(from);
  // Another name in its place that stood nowhere before may be its own, written anew.
  return to < 0 && !old.names.includes(is) ? null : { from, is, to };
}

function colours(old: Marked, now: Marked, at: string): Finding[] {
  const picked = [...old.looks.keys()];
  if (picked.length === 0 || picked.length > old.names.length * PICKED || sameSense(old, now, picked)) return [];
  const off = picked.flatMap((i) => {
    const moved = now.looks.get(i) === old.looks.get(i) ? movedTo(old, now, i) : null;
    return moved === null || (moved.to >= 0 && now.looks.get(moved.to) === old.looks.get(i)) ? [] : [{ i, ...moved }];
  });
  const [first] = off;
  if (first === undefined) return [];
  const { i, from, is, to } = first;
  return [{
    key: `mark colour ${at}`,
    at,
    seen: `the colour that picked out "${cut(from, 40)}" is on "${cut(is, 40)}" now, as it stayed on the ${place(i)} point while ${to < 0 ? `"${cut(from, 40)}" went` : "the order changed"}${off.length > 1 ? `, and so did ${off.length - 1} more` : ""}`,
    fix: to < 0 ? `Take it off (the c:dPt whose c:idx is ${i}), or give it to the point that it is meant for` : `Give it to "${cut(from, 40)}" (python-pptx: series.points[${to}].format) and take it off "${cut(is, 40)}" (the c:dPt whose c:idx is ${i})`,
    rank: 1,
  }];
}

function labels(old: Marked, now: Marked, at: string): Finding[] {
  return [...now.labels].flatMap(([i, text]): Finding[] => {
    if (text === "" || old.labels.get(i) !== text) return [];
    const moved = movedTo(old, now, i);
    const [had, has] = [old.values[i] ?? null, now.values[i] ?? null];
    const figures = figuresIn(text);
    const isOld = had !== null && has !== null && had !== has && figures.some((f) => gives(f, had)) && !figures.some((f) => gives(f, has));
    if (moved !== null && (moved.to < 0 || now.labels.get(moved.to) !== text) && !sameSense(old, now, [i]))
      return [{
        key: `drawn label ${at} ${i}`,
        at,
        seen: `the label "${cut(text, 40)}" that was typed on "${cut(moved.from, 40)}" stands on "${cut(moved.is, 40)}" now${isOld ? `, which draws ${plain(has)}` : ""}`,
        fix: moved.to < 0 ? "Take it out (its c:dLbl)" : `Put it on "${cut(moved.from, 40)}" (python-pptx: series.points[${moved.to}].data_label), with the figure drawn there, and take it off "${cut(moved.is, 40)}" (the c:dLbl whose c:idx is ${i})`,
        rank: 0,
      }];
    return isOld
      ? [{
          key: `drawn label ${at} ${i}`,
          at,
          seen: `the label "${cut(text, 40)}" typed on "${cut(now.names[i] ?? place(i), 40)}" still gives the figure of before, where the chart draws ${plain(has)} there now`,
          fix: `Type what it draws now (python-pptx: series.points[${i}].data_label), and see whether the rest of the label still holds`,
          rank: 0,
        }]
      : [];
  });
}

export function chartMarks({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  if (was === null || !now.deck.slides.some((s) => every(s.pieces).some((p) => p.kind === "chart"))) return [];
  return [...slidesNow(was, now).to].flatMap(([a, b]): Finding[] => {
    const [olds, news] = [markedIn(was, a), markedIn(now, b)];
    const by = (of: readonly Marked[], m: Marked): Marked[] => of.filter((o) => o.chart === m.chart && o.series === m.series);
    return news.flatMap((m): Finding[] => {
      const [old, twin] = by(olds, m);
      if (old === undefined || twin !== undefined || by(news, m).length > 1) return [];
      const [charts, series] = [new Set(news.map((n) => n.chart)).size, news.filter((n) => n.chart === m.chart).length];
      const at = `${slideName(now.deck, b)}, the chart${charts === 1 ? "" : ` "${m.chart}"`}${series === 1 ? "" : `, "${cut(m.series, 40)}"`}`;
      return [...labels(old, m, at), ...colours(old, m, at)];
    });
  });
}
