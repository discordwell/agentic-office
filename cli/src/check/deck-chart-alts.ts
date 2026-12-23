// The alt text of a deck's chart that stands as it was while the chart draws other values: somebody who hears the slide
// is told the old ones. Certain, since each figure named was a value of the chart those words were written for.
import { figuresIn } from "@agentic-office/service/ao";
import { cut, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { readChart } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { PieceModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

type Figure = ReturnType<typeof figuresIn>[number];
interface Told {
  readonly slide: number;
  readonly name: string;
  readonly alt: string;
  readonly values: readonly number[];
}

const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);

/** The charts that have alt text, each with the values it draws. */
const toldIn = ({ doc, deck }: DeckRead): Told[] =>
  deck.slides.flatMap((s, i) =>
    every(s.pieces).flatMap((p) => {
      const alt = (p.alt ?? "").trim();
      if (p.kind !== "chart" || alt === "") return [];
      const reads = (p.kept?.parts ?? []).flatMap((part) => {
        const x = partXml(doc, part);
        return (x?.ok === true ? readChart(x.xml.tokens) : null) ?? [];
      });
      const values = reads.flatMap((r) => r.series.flatMap((x) => x.values.points.filter((v) => typeof v === "number")));
      const title = reads[0]?.title?.text.trim() ?? "";
      return values.length === 0 ? [] : [{ slide: i + 1, name: title === "" ? p.name : title, alt, values }];
    }),
  );

/** Whether one of the values is the figure, rounded as it is there; a share may be drawn as 0.42 and told as 42%. */
function draws({ values }: Told, { n, unit }: Figure): boolean {
  const places = n.split(".")[1]?.length ?? 0;
  const is = (v: number): boolean => Number(Math.abs(v).toFixed(places)) === Number(n);
  return values.some((v) => is(v) || (unit === "%" && is(v * 100)));
}
/** Whether the figures are values and no count that one of them was by chance: "£9", "5.6", "120", "41 and 47", and not the "5" of "5 regions" alone. */
const areValues = (fs: readonly Figure[]): boolean => fs.length > 1 || fs.some((f) => f.unit !== null || f.n.length > 2);

export function chartAlts({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  const before = was === null ? [] : toldIn(was);
  return toldIn(now).flatMap((c) => {
    const [old, ...others] = before.filter((o) => o.alt === c.alt);
    if (old === undefined || others.length > 0) return [];
    const gone = figuresIn(c.alt).filter((f) => draws(old, f) && !draws(c, f));
    if (!areValues(gone)) return [];
    return [
      {
        key: `chart alt ${c.alt}`,
        at: `slide ${c.slide}, the chart "${cut(c.name)}"`,
        seen: `its alt text still gives ${some(gone.map((f) => `"${f.text}"`))}, which the chart drew before and draws no longer`,
        fix: "Say in the alt text what the chart draws now: it is all that somebody who hears the slide is told of it",
        rank: 2,
      },
    ];
  });
}
