// A chart put into a deck in colours of its own: a script gives each series one it was told of once, or that a palette has
// that is not the deck's, and the chart looks as if it came from another file. Said only where every colour of the
// series is fixed and none of them stands anywhere in the deck as it was, whose own theme has six for this.
import { every, listed, slideName, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { readChart, seriesColours } from "@agentic-office/service/core/charts";
import { packageParts, partXml } from "@agentic-office/service/core/opc";
import type { SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

const HEX = /^[0-9A-F]{6}$/u;
/** The least by which a colour's red, green and blue differ, for it to be no grey. */
const COLOURED = 24;
const isColoured = (hex: string): boolean => {
  const parts = [0, 2, 4].map((k) => Number.parseInt(hex.slice(k, k + 2), 16));
  return Math.max(...parts) - Math.min(...parts) >= COLOURED;
};
/** Whether colours run from red to green with no blue among them, which say good and bad and are no palette's. */
function areSignals(colours: readonly string[]): boolean {
  const all = colours.map((hex) => [0, 2, 4].map((k) => Number.parseInt(hex.slice(k, k + 2), 16)) as [number, number, number]);
  return all.some(([r, g, b]) => r > 2 * Math.max(g, b)) && all.some(([r, g, b]) => g > Math.max(r, b)) && all.every(([r, g, b]) => b <= Math.max(r, g));
}

interface Chart {
  readonly name: string;
  readonly at: string;
  /** What it draws, by which it is known in both decks. */
  readonly draws: string;
  /** The fixed colours of its series; null where one has another. */
  readonly colours: readonly string[] | null;
}
function chartsOn({ doc, deck }: DeckRead, s: SlideModel): Chart[] {
  return every(s.pieces).flatMap((p) =>
    (p.kind === "chart" && !p.hidden ? (p.kept?.parts ?? []) : []).flatMap((part): Chart[] => {
      const x = partXml(doc, part);
      const read = x?.ok === true ? readChart(x.xml.tokens) : null;
      if (x?.ok !== true || read === null || read.ex || read.series.length === 0) return [];
      const names = seriesColours(x.xml.tokens, read.series.map(({ el }, idx) => ({ el, idx })), null).map((c) => (c.own ? c.name : ""));
      const draws = JSON.stringify(read.series[0]?.categories.points ?? []).replaceAll(/\\n|\s/gu, "");
      return [{ name: read.title?.text.trim() || p.name, at: slideName(deck, s), draws, colours: names.every((n) => HEX.test(n)) ? [...new Set(names)] : null }];
    }),
  );
}

/** Every fixed colour that stands in a deck's parts. */
const coloursIn = ({ doc }: DeckRead): Set<string> =>
  new Set(packageParts(doc).flatMap(({ name }) => {
    const x = /\.xml$/iu.test(name) ? partXml(doc, name) : null;
    return x?.ok === true ? [...x.xml.text.matchAll(/(?:srgbClr val|lastClr)="([0-9A-Fa-f]{6})"/gu)].map((m) => (m[1] ?? "").toUpperCase()) : [];
  }));

export function chartColours({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  if (was === null) return [];
  const olds = new Set(was.deck.slides.flatMap((s) => chartsOn(was, s)).map((c) => c.draws));
  const before = new Map([...slidesNow(was, now).to].map(([a, b]) => [b, a] as const));
  const fresh = now.deck.slides.flatMap((s) => {
    const [old, own] = [before.get(s), chartsOn(now, s)];
    return own.length <= (old === undefined ? 0 : chartsOn(was, old).length) ? [] : own.filter((c) => !olds.has(c.draws) && c.colours?.some(isColoured) === true);
  });
  if (fresh.length === 0) return [];
  const known = coloursIn(was);
  return fresh.filter((c) => c.colours?.some((x) => known.has(x)) === false && !areSignals(c.colours)).map((c): Finding => ({
    key: `chart colours ${c.at} ${c.name}`,
    at: `${c.at}, the chart`,
    seen: `its series are drawn in ${listed(c.colours ?? [])}, which stand${c.colours?.length === 1 ? "s" : ""} nowhere else in the deck`,
    fix: "Give them the deck's own (python-pptx: `series.format.fill.solid()`, `series.format.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1`, and so on)",
    rank: 3,
  }));
}
