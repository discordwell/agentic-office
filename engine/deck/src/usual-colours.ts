// The words' colours most text pieces have, `words X on Y`, which deck.md names and only the other pieces' lines name;
// and what one of those lines asks once it names no colours. A piece with a colour or a fill of its own asks for the
// usual ones: its own fill taken off, or the usual one where the usual colours stand on a piece's own, and its words
// in the usual colour where that reads on what is then behind them, else in a colour that does. A piece with neither,
// as a title in its layout's colours, asks nothing: a line typed again without its colours leaves its look as it is.
import { colourOf } from "@agentic-office/service/ao/deck";
import { contrast } from "@agentic-office/service/core/checks";
import { drawColor, type ColorContext, type PieceModel } from "@agentic-office/service/core/pml";
import { shownOf, type WordsOn } from "./behind.ts";

/** `own`: most of the pieces that have them have what the words are on as a fill of their own. */
export interface Usual {
  readonly colours: WordsOn;
  readonly own: boolean;
}

export function usualOf(colors: ReadonlyMap<PieceModel, WordsOn>): Usual | null {
  const counts = new Map<string, { colours: WordsOn; all: number; own: number }>();
  for (const w of colors.values()) {
    const n = counts.get(w.fact) ?? { colours: w, all: 0, own: 0 };
    counts.set(w.fact, { ...n, all: n.all + 1, own: n.own + (w.own ? 1 : 0) });
  }
  const [most] = [...counts.values()].sort((a, b) => b.all - a.all);
  return most === undefined ? null : { colours: most.colours, own: most.own * 2 > most.all };
}

/** deck.md's line of them. Where they stand on a fill of each piece's own, a new piece gets it only by a fill too. */
export const usualLine = (u: Usual): string =>
  `A text piece's ${u.colours.fact.replace(/^words /u, "words are ")}${u.own ? ", its own fill" : ""}, unless its line names other colours.`;

/**
 * A piece's colours on its line, beside deck.md's: none where they are the usual ones, and its words' alone where they
 * are on what the usual ones are on, a background and no fill of the piece's: `on` names a fill or another ground.
 */
export function shownBeside(u: Usual | null, w: WordsOn): string | null {
  if (u === null) return w.fact;
  if (w.fact === u.colours.fact) return null;
  const on = ` on ${shownOf(w.on)}`;
  return u.own || w.own || w.on.from !== null || on !== ` on ${shownOf(u.colours.on)}` ? w.fact : w.fact.slice(0, -on.length);
}

/** What a piece's line that names no colours asks, where it names some now; null for a part that stays as it is. */
export interface UsualBack {
  readonly color: string | null;
  /** `color` is the usual one; else one that shows where the usual one would not. */
  readonly usual: boolean;
  /** The piece's own fill: another colour, or taken off. */
  readonly fill: string | "none" | null;
}

/** WCAG 2's least contrast for text of any size. */
const READS = 4.5;

const drawnAs = (said: string, colors: ColorContext): string =>
  /^[0-9A-F]{6}$/u.test(said) ? said : drawColor({ slot: said as "tx1", mods: [] }, colors).rgb;

/** The fill in place of the piece's own: none, or the usual one; null where the usual one is no one colour. */
function fillBack(u: Usual, colors: ColorContext): { said: string; rgb: string } | "none" | null {
  if (!u.own) return "none";
  const said = colourOf(shownOf(u.colours.on));
  return said === null ? null : { said, rgb: drawnAs(said, colors) };
}

/** null where the line asks nothing: the piece has no colours of its own, or keeps those that read where it is. */
export function usualBack(u: Usual, w: WordsOn, colors: ColorContext): UsualBack | null {
  const { inks, own, body } = w.words;
  const [main, usual] = [inks[0], u.colours.words.inks[0]];
  if ((!own && !w.filled) || main === undefined || usual === undefined) return null;
  const to = w.filled ? fillBack(u, colors) : null;
  const ground = to === null ? w.on.rgb : to === "none" ? w.under.rgb : to.rgb;
  // Nothing says what shows on a picture whose colours are not read.
  if (ground === null) return null;
  const fill = to === null || to === "none" ? to : to.said === shownOf(w.on) ? null : to.said;
  const back = (color: string | null, isUsual: boolean): UsualBack | null =>
    color === null && fill === null ? null : { color, usual: isUsual, fill };
  const reads = (rgb: string): boolean => contrast(rgb, ground) >= READS;
  const rgb = drawnAs(usual.said, colors);
  if (reads(rgb) || ground === u.colours.on.rgb)
    return back(inks.length === 1 && main.said === usual.said ? null : usual.said, true);
  if (body !== null && reads(body)) return back(inks.every((i) => i.rgb === body) ? null : body, false);
  if (reads(main.rgb)) return back(null, false);
  const on = (slot: string): number => contrast(drawnAs(slot, colors), ground);
  return back(on("bg1") > on("tx1") ? "bg1" : "tx1", false);
}
