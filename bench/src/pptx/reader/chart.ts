// What a chart shows, as the bench reads it (ECMA-376 Part 1): its title, axis titles, and each series' name,
// categories and values from the part's caches, which is what PowerPoint and LibreOffice draw, and the fixed text of
// its data labels. Written from the standard, apart from the core's reader, so a writer's mistake is not read as right.
import type { ChartRead } from "./model.ts";
import { descendants, kid, kids, NS, textOf, type XElement } from "./xml.ts";

const A = NS.a;
const C = NS.c;

/** A c:tx or c:title's text: its rich runs, or the cached or typed value. */
function textIn(el: XElement | undefined): string | null {
  if (el === undefined) return null;
  const rich = descendants(el, C, "rich")[0];
  if (rich !== undefined)
    return kids(rich, A, "p")
      .map((p) =>
        descendants(p, A, "t")
          .map((t) => textOf(t))
          .join(""),
      )
      .join(" ");
  const v = descendants(el, C, "v")[0];
  return v === undefined ? null : textOf(v);
}

/** A cache's or literal's points by c:idx, c:ptCount long. */
function points(el: XElement | undefined): (string | null)[] {
  if (el === undefined) return [];
  const holder = descendants(el, C, "ptCount")[0];
  const pts = descendants(el, C, "pt");
  const idx = pts.map((p) => Number(p.attrs.find((a) => a.local === "idx")?.value ?? "-1"));
  const stated = Number(holder?.attrs.find((a) => a.local === "val")?.value ?? "0");
  const count = Math.max(Number.isFinite(stated) ? stated : 0, ...idx.map((i) => i + 1), 0);
  const out: (string | null)[] = Array.from({ length: count }, () => null);
  pts.forEach((p, k) => {
    const i = idx[k] ?? -1;
    const v = kid(p, C, "v");
    if (i >= 0 && v !== undefined) out[i] = textOf(v);
  });
  return out;
}

const PLOT = /Chart$/u;
const AXES = new Set(["catAx", "valAx", "dateAx", "serAx"]);

export function readChartPart(root: XElement): ChartRead {
  const chart = kid(root, C, "chart");
  const area = kid(chart, C, "plotArea");
  const plots = (area?.children ?? []).filter(
    (c): c is XElement => c.kind === "el" && c.uri === C && PLOT.test(c.local),
  );
  const axes = (area?.children ?? []).filter(
    (c): c is XElement => c.kind === "el" && c.uri === C && AXES.has(c.local),
  );
  return {
    kinds: plots.map((p) => p.local),
    title: textIn(kid(kid(chart, C, "title"), C, "tx")),
    axisTitles: axes.flatMap((a) => {
      const t = textIn(kid(kid(a, C, "title"), C, "tx"));
      return t === null ? [] : [t];
    }),
    series: plots.flatMap((p) =>
      kids(p, C, "ser").map((s) => ({
        name: textIn(kid(s, C, "tx")),
        categories: points(kid(s, C, "cat") ?? kid(s, C, "xVal")),
        values: points(kid(s, C, "val") ?? kid(s, C, "yVal")).map((v) =>
          v === null || v.trim() === "" || !Number.isFinite(Number(v)) ? null : Number(v),
        ),
        labels: kids(kid(s, C, "dLbls") ?? s, C, "dLbl").flatMap((l) => {
          const t = textIn(kid(l, C, "tx"));
          return t === null ? [] : [t];
        }),
      })),
    ),
  };
}

/** A chart's words as a reader of the slide sees them: title, axis titles, series names, categories, labels. */
export function chartWords(c: ChartRead): string[] {
  const cats = c.series[0]?.categories ?? [];
  return [
    ...(c.title === null ? [] : [c.title]),
    ...c.axisTitles,
    ...c.series.flatMap((s) => (s.name === null ? [] : [s.name])),
    ...cats.flatMap((x) => (x === null ? [] : [x])),
    ...c.series.flatMap((s) => s.labels),
  ];
}
