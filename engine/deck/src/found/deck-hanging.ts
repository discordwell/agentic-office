// Bullets whose second line starts under the bullet and not under the words, as a script leaves them that types "• " in
// the text, or gives a paragraph a bullet and no indent. Told only of lines that wrap, as laid out.
import { bodyWords, type Finding } from "@agentic-office/service/ao/check";
import { effectivePara, type DeckModel, type EffectivePara, type ParagraphModel } from "@agentic-office/service/core/pml";
import type { BodyFit } from "@agentic-office/service/core/fit";
import { slideFit } from "../drawn.ts";
import type { DeckLook } from "@agentic-office/service/ao/found";
import { quoted, saidOnce, type Spot } from "@agentic-office/service/ao/found";

const TYPED = /^[•●▪◦‣■□·]\s*\S/u;
/** A negative indent of this, 0.05 in, sets the words apart from their bullet. */
const HANGS = 45_720;
/** The fewest characters on a paragraph's last line for the wrap to be sure: a face's widths are known to a few in a hundred. */
const SURE = 6;

interface Under extends Spot {
  readonly words: string;
  readonly typed: boolean;
}

/** Whether a paragraph's own words take a second line, which a break typed in it does not make. */
function wraps(p: ParagraphModel, counts: readonly number[] | undefined): boolean {
  const [n, last] = [counts?.length ?? 0, counts?.at(-1) ?? 0];
  return n > 1 && last >= SURE && !p.runs.some((r) => r.kind === "break");
}

/** How a line begins: one that was worded a little otherwise is the same. */
const start = (words: string): string => words.replace(/\s+/gu, " ").trim().slice(0, 24);

const level = ({ align, marL, indent }: EffectivePara): boolean => (align === "l" || align === "just") && indent > -HANGS && marL + indent < 914_400;

/** The bullets with no indent that take a second line; with `all`, those on one line too. */
function underIn(deck: DeckModel, all = false): Under[] {
  const seen = (b: BodyFit, i: number): Under[] => {
    const s = deck.slides[i];
    const sf = slides[i];
    const piece = sf?.all.find(([, path]) => path.join() === b.path.join())?.[0];
    if (s === undefined || piece?.text == null || b.cell !== undefined) return [];
    const body = piece.text;
    return body.paragraphs.flatMap((p, n): Under[] => {
      if (!all && !wraps(p, b.layout.counts[n])) return [];
      const words = bodyWords({ ...body, paragraphs: [p] });
      const look = effectivePara(deck, s, { piece: b.path }, n);
      const drawn = look.bullet !== null && look.bullet.kind !== "none";
      const typed = !drawn && TYPED.test(words);
      return level(look) && (drawn || typed) ? [{ key: `hangs ${words}`, slide: i + 1, words, typed }] : [];
    });
  };
  const slides = deck.slides.map((_, i) => slideFit(deck, i));
  return slides.flatMap((sf, i) => (sf?.fit.bodies ?? []).flatMap((b) => seen(b, i)));
}

export function hanging(at: DeckLook): Finding[] {
  // A line that stood so and only wraps now, its box made narrower or its last word a longer one, is set as its deck's are.
  const had = new Set((at.was === null ? [] : underIn(at.was.deck, true)).map((u) => start(u.words)));
  return saidOnce(at, (read) => underIn(read.deck).filter((u) => read === at.was || !had.has(start(u.words))), (all, { words, typed }) => ({
    seen: `the second line of ${all.length === 1 ? "a bullet" : `${all.length} bullets`} starts under the bullet, not under the words: ${quoted(typed ? words : `• ${words}`)}`,
    fix: `${typed ? 'Take the typed "•" out, give each line a bullet of the list\'s own, and set' : "Set"} a left margin and a negative indent of the same size (marL="285750" indent="-285750"), or use the bullets of the layout's text place`,
    rank: 2,
  }));
}
