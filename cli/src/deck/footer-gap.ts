// Body text that ends just above a slide's footer, date or slide-number placeholder without reaching into it: less than
// 0.1 in between the text's last line and the placeholder's box, which reads as crowded. The fit's overlap check names
// only a box the text runs into, so a look names this, with the gap. A placeholder the slide leaves empty draws nothing
// and is left out.
import { union } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import { slideFit } from "@agentic-office/deck/drawn";

const FEET: Readonly<Record<string, string>> = {
  dt: "date",
  ftr: "footer",
  sldNum: "slide number",
};
/** 0.1 in, in EMU. */
const NEAR = 91_440;
const inch = (emu: number): string => (emu / 914_400).toFixed(2);

export interface Crowded {
  readonly index: number;
  /** The body text's first words, or "its table". */
  readonly what: string;
  /** "footer", "date" or "slide number". */
  readonly foot: string;
  readonly gap: number;
}

/** A piece's first words, as a reader finds it on the slide. */
function wordsOf(p: PieceModel): string {
  if (p.table !== null) return "its table";
  const words = (p.text?.paragraphs ?? [])
    .flatMap((q) => q.runs.map((r) => (r.kind === "text" ? r.text : "")))
    .join(" ")
    .split(/\s+/u)
    .filter((w) => w !== "");
  return `"${words.slice(0, 6).join(" ")}${words.length > 6 ? " …" : ""}"`;
}

/** Slide i's body text that ends less than 0.1 in above a footer placeholder that draws text, the nearest; or null. */
function crowdedOn(deck: DeckModel, index: number): Crowded | null {
  const sf = slideFit(deck, index);
  if (sf === null) return null;
  const feet = sf.all.flatMap(([p, , e]) => {
    const foot = FEET[p.placeholder?.type ?? ""];
    return foot === undefined || e === undefined || e.text === null ? [] : [{ foot, box: e.box }];
  });
  let near: Crowded | null = null;
  for (const [p, , e] of sf.all) {
    if (e === undefined || p.kind === "group" || FEET[p.placeholder?.type ?? ""] !== undefined)
      continue;
    const text = p.table === null ? (union(e.words) ?? e.text) : e.ink;
    if (text === null) continue;
    const bottom = text.y + text.h;
    for (const f of feet) {
      const gap = f.box.y - bottom;
      const beside = text.x < f.box.x + f.box.w && f.box.x < text.x + text.w;
      if (beside && gap >= 0 && gap < NEAR && (near === null || gap < near.gap))
        near = { index, what: wordsOf(p), foot: f.foot, gap };
    }
  }
  return near;
}

/** Each slide whose body text crowds a footer placeholder, in order. */
export const crowdedFeet = (deck: DeckModel): Crowded[] =>
  deck.slides.flatMap((_, i) => crowdedOn(deck, i) ?? []);

/** The look's note on such a slide: the text, the placeholder, the gap, and what to do. */
export const crowdedNote = (c: Crowded): string =>
  `slide ${c.index + 1}: the text of ${c.what} ends ${inch(c.gap)} in above its ${c.foot}, without touching it: leave 0.1 in or more there, by moving the text up or setting it a little smaller`;
