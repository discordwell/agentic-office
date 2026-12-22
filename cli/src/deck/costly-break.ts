// A line break typed in the words of a piece ao composed, a card's or a timeline step's, that leaves one word alone on
// the line before it and takes a line more than the words do without it: its ⚑ says to take the break out. ao sets such
// words so that none ends on one short word where it can (compose/needs.ts, compose/steps.ts), and a short last line of
// words a save wrote is no fault.
import { oneLine } from "@agentic-office/service/ao/deck";
import { laidLines, layoutBody, packMetrics, type BodyFit } from "@agentic-office/service/core/fit";
import { plainText } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { heldBefore, withWords } from "./para-words.ts";

const BREAK = "↵";
const isOne = (s: string): boolean => s !== "" && !/\s/u.test(s);

/** The one word a typed line break leaves alone on the line before it, the end of words that wrap; null for none. */
function aloneBefore(text: string, counts: readonly number[]): string | null {
  const lines = laidLines(text, counts);
  let [at, first] = [0, true];
  const chars = Array.from(text);
  for (const [i, n] of counts.entries()) {
    at += n;
    const typed = chars[at] === BREAK;
    if (typed && !first && isOne(lines[i] ?? "")) return lines[i] ?? null;
    if (typed) at++;
    first = typed;
  }
  return null;
}

/** The ⚑ lines of a composed card or step, its text laid in `body`; `before`: its lines before the save, null for a new one. */
export function costlyBreaks(
  deck: DeckModel,
  slide: SlideModel,
  at: { readonly p: PieceModel; readonly path: readonly number[]; readonly body: BodyFit },
  before: readonly string[] | null,
): string[] {
  const all = at.p.text;
  if (all === null) return [];
  const countsOf = (i: number, words: string): readonly number[] =>
    layoutBody(withWords(all, i, words), at.body.box, deck, slide, { piece: at.path }, packMetrics()).counts[i] ?? [];
  return all.paragraphs.flatMap((para, i) => {
    const text = plainText(para);
    if (before !== null && heldBefore(text, before)) return [];
    const counts = at.body.layout.counts[i] ?? [];
    const cut = aloneBefore(text, counts);
    const whole = text.replace(/\s*↵\s*/gu, " ");
    return cut !== null && countsOf(i, whole).length < counts.length
      ? [
          `⚑ "${oneLine(text)}" leaves "${oneLine(cut)}" alone on a line before its ↵: take the ↵ out, and the words take a line less`,
        ]
      : [];
  });
}
