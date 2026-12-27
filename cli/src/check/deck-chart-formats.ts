// A chart whose labels or value axis take the number format of its figures, and whose figures lost theirs: a script that
// writes them anew (python-pptx's `chart.replace_data`, which gives them the format General unless it is told another)
// leaves "0.25" where the chart showed "25%", and "1250000" for "£1,250,000". One that draws another measure now, members
// where it drew pounds, has a format of its own.
import { every, listed, slideName, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { readChart, valueFormatsOf, type ChartRead } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { SlideModel } from "@agentic-office/service/core/pml";
import { formatKind, renderNumber } from "@agentic-office/service/core/sml";
import { measureOf } from "./deck-chart-told.ts";
import type { DeckLook } from "./parts.ts";

/** What a chart shows its figures in: null where it draws none so. */
interface Shows {
  readonly name: string;
  readonly measures: readonly string[];
  readonly labels: string | null;
  readonly axis: string | null;
  /** The figures it draws, the largest first. */
  readonly values: readonly number[];
}
const valuesOf = (read: ChartRead): number[] => read.series.flatMap((s) => s.values.points.filter((v) => typeof v === "number")).toSorted((a, b) => Math.abs(b) - Math.abs(a));

function chartsIn({ doc }: DeckRead, s: SlideModel): Shows[] {
  return every(s.pieces).flatMap((p) =>
    p.kind !== "chart" || p.hidden
      ? []
      : (p.kept?.parts ?? []).flatMap((part): Shows[] => {
          const x = partXml(doc, part);
          const read = x?.ok === true ? readChart(x.xml.tokens) : null;
          if (x?.ok !== true || read === null || read.ex) return [];
          const by = valueFormatsOf(x.xml.tokens, read);
          const axis = read.axes.find((a) => a.kind === "value");
          return [
            {
              name: p.name,
              measures: read.series.map((r) => measureOf(r.name?.text)),
              labels: read.series.some((r) => r.showsValues) ? (by.labels ?? by.own) : null,
              axis: axis === undefined || axis.deleted ? null : (by.axis ?? by.own),
              values: valuesOf(read),
            },
          ];
        }),
  );
}

const shown = (n: number, code: string): string => {
  const r = renderNumber({ kind: "number", n }, code, false);
  return "shown" in r ? r.shown.trim() : "";
};
/** Whether a figure shows without what the old format gave it. A share counted in hundredths before may be a count of percent now. */
const bared = (was: string | null, now: string | null, n: number): was is string =>
  was !== null && now !== null && was !== now && formatKind(now) === "general" && shown(n, was) !== shown(n, now) && !(formatKind(was) === "percent" && Math.abs(n) > 1);

export function chartFormats({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  if (was === null || !now.deck.slides.some((s) => every(s.pieces).some((p) => p.kind === "chart"))) return [];
  return [...slidesNow(was, now).to].flatMap(([a, b]): Finding[] => {
    const [olds, news] = [chartsIn(was, a), chartsIn(now, b)];
    return news.flatMap((c): Finding[] => {
      const [old, twin] = olds.filter((o) => o.name === c.name);
      const top = c.values[0];
      if (old === undefined || twin !== undefined || top === undefined || news.filter((o) => o.name === c.name).length > 1 || !c.measures.some((m) => old.measures.includes(m))) return [];
      const lost = (["labels", "axis"] as const).filter((k) => bared(old[k], c[k], top));
      const code = old[lost[0] ?? "labels"];
      if (lost.length === 0 || code === null) return [];
      const at = `${slideName(now.deck, b)}, the chart${olds.length === 1 ? "" : ` "${c.name}"`}`;
      return [
        {
          key: `chart format lost ${at}`,
          at,
          seen: `its ${listed(lost.map((k) => (k === "labels" ? "value labels" : "value axis")))} ${lost.length === 1 && lost[0] === "axis" ? "shows" : "show"} plain numbers now, "${shown(top, "General")}" where the format it had shows "${shown(top, code)}", as its figures were written without a number format`,
          fix: `Give them the format \`${code}\` again (python-pptx: \`CategoryChartData(number_format='${code}')\` for \`chart.replace_data\`)`,
          rank: formatKind(code) === "percent" ? 0 : 1,
        },
      ];
    });
  });
}
