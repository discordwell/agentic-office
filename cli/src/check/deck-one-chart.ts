// A chart that two slides share since a script copied one of them, shapes and all: python-pptx leads the copy to the chart
// of the first, and figures written for the one show on both. The slide that was there draws them without a word.
import { every, slideName, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { readChart } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { SlideModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import type { DeckLook } from "./parts.ts";

const chartsOf = (s: SlideModel): { readonly name: string; readonly part: PartName }[] => every(s.pieces).flatMap((p) => (p.kind === "chart" ? (p.kept?.parts.slice(0, 1) ?? []).map((part) => ({ name: p.name, part })) : []));

/** The chart parts that several slides show, with those slides. */
function sharedIn({ deck }: DeckRead): Map<PartName, SlideModel[]> {
  const by = Map.groupBy(deck.slides.flatMap((s) => [...new Set(chartsOf(s).map((c) => c.part))].map((part) => ({ part, s }))), (x) => x.part);
  return new Map([...by].filter(([, on]) => on.length > 1).map(([part, on]) => [part, on.map((x) => x.s)] as const));
}

/** Each value a chart draws, under what names it: `"June" of "Cars"`. */
function drawnBy({ doc }: DeckRead, part: PartName): Map<string, number> {
  const x = partXml(doc, part);
  const read = x?.ok === true ? readChart(x.xml.tokens) : null;
  if (read === null || read.ex) return new Map();
  return new Map(read.series.flatMap((r) => r.values.points.flatMap((v, i) => (typeof v === "number" ? [[`"${String(r.categories.points[i] ?? i + 1).trim()}" of "${r.name?.text.trim() ?? ""}"`, v] as const] : []))));
}

export function oneChart({ was, now }: DeckLook): Finding[] {
  if (was === null || sharedIn(was).size > 0) return [];
  const { to } = slidesNow(was, now);
  const from = new Map([...to].map(([old, s]) => [s, old] as const));
  return [...sharedIn(now)].flatMap(([part, slides]): Finding[] => {
    const news = slides.filter((s) => !from.has(s));
    const draws = drawnBy(now, part);
    return slides.flatMap((s): Finding[] => {
      const [old, copy] = [from.get(s), news[0]];
      const name = chartsOf(s).find((c) => c.part === part)?.name;
      const had = old === undefined ? undefined : chartsOf(old).find((c) => c.name === name);
      if (had === undefined || copy === undefined) return [];
      const drew = drawnBy(was, had.part);
      const other = [...draws].find(([of, v]) => drew.has(of) && drew.get(of) !== v) ?? null;
      const isOther = other !== null || (drew.size > 0 && ![...drew.keys()].some((of) => draws.has(of)));
      if (!isOther) return [];
      const number = now.deck.slides.indexOf(copy) + 1;
      return [
        {
          key: `one chart ${part}`,
          at: slideName(now.deck, s),
          seen: `it and slide ${number}, which is new, show one and the same chart of the file, so the figures written for slide ${number} show here too${other === null ? "" : `: ${other[0]} was ${drew.get(other[0]) ?? 0} and is ${other[1]}`}`,
          fix: `Give slide ${number} a chart of its own (python-pptx: take its frame out and use add_chart), and write the figures of before back here`,
          rank: 1,
        },
      ];
    });
  });
}
