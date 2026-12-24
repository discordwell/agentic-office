// The alt text of a deck's chart that stands as it was while the chart draws other values, or more parts: somebody who
// hears the slide is told the old ones. Certain, since each figure named was a value of the chart those words were
// written for, or since they name each of its parts, as "founders, angels and the option pool" does, and no new one.
import { decimalsOf, figuresIn } from "@agentic-office/service/ao";
import { cut, listed, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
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
  /** What it draws along its axis or as its slices, and its series, each as a list. */
  readonly parts: readonly (readonly string[])[];
}
/** A chart of fewer parts than this is described by its subject; one that names so many names them all. */
const PARTS = 2;
/** More new parts than these are not named one by one. */
const FEW = 4;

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
      const [first] = reads.flatMap((r) => r.series);
      const parts = [textsOf(first?.categories?.points ?? []), textsOf(reads.flatMap((r) => r.series.map((x) => x.name?.text ?? null)))];
      return values.length === 0 ? [] : [{ slide: i + 1, name: title === "" ? p.name : title, alt, values, parts }];
    }),
  );

/** Whether one of the values is the figure, rounded as it is there; a share may be drawn as 0.42 and told as 42%. */
function draws({ values }: Told, figure: Figure): boolean {
  const is = (v: number): boolean => Number(Math.abs(v).toFixed(decimalsOf(figure))) === Number(figure.n);
  return values.some((v) => is(v) || (figure.unit === "%" && is(v * 100)));
}
/** Whether the figures are values and no count that one of them was by chance: "£9", "5.6", "120", "41 and 47", and not the "5" of "5 regions" alone. */
const areValues = (fs: readonly Figure[]): boolean => fs.length > 1 || fs.some((f) => f.unit !== null || f.n.length > 2);

const textsOf = (points: readonly unknown[]): string[] => points.flatMap((x) => (typeof x === "string" && x.trim() !== "" ? [x.trim()] : []));
const names = (alt: string, part: string): boolean => alt.toLowerCase().includes(part.toLowerCase());
/** The parts the chart draws now and did not, where its words name each of those it drew and none of these. */
function unnamed(old: Told, now: Told): string[] {
  return old.parts.flatMap((had, i) => {
    const added = (now.parts[i] ?? []).filter((x) => !had.includes(x));
    const all = had.length >= PARTS && had.every((x) => /\p{L}{3}/u.test(x) && names(old.alt, x));
    return all && added.length > 0 && added.length <= FEW && !added.some((x) => names(old.alt, x)) ? added : [];
  });
}

export function chartAlts({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  const before = was === null ? [] : toldIn(was);
  return toldIn(now).flatMap((c) => {
    const [old, ...others] = before.filter((o) => o.alt === c.alt);
    if (old === undefined || others.length > 0) return [];
    const gone = figuresIn(c.alt).filter((f) => draws(old, f) && !draws(c, f));
    const added = unnamed(old, c);
    const seen = [
      ...(areValues(gone) ? [`still gives ${some(gone.map((f) => `"${f.text}"`))}, which the chart drew before and draws no longer`] : []),
      ...(added.length > 0 ? [`names what the chart drew before, and not ${listed(added.map((x) => `"${cut(x)}"`))}, which it draws now too`] : []),
    ];
    if (seen.length === 0) return [];
    return [
      {
        key: `chart alt ${c.alt}`,
        at: `slide ${c.slide}, the chart "${cut(c.name)}"`,
        seen: `its alt text ${seen.join(", and ")}`,
        fix: "Say in the alt text what the chart draws now: it is all that somebody who hears the slide is told of it",
        rank: 2,
      },
    ];
  });
}
