// Speaker notes that repeat an earlier slide's notes word for word: a read flags the later slide's notes, and the
// close lists them as left to fix.
import type { DeckModel } from "../pml/index.ts";
import { plainText } from "./text.ts";

/** At least this many words: two slides that both say "Questions?" copy nothing. */
const WORDS = 6;

/** Each slide index whose notes say word for word what an earlier slide's notes say, with that slide's number. */
export function notesTwins(deck: DeckModel): ReadonlyMap<number, number> {
  const seen = new Map<string, number>();
  const out = new Map<number, number>();
  deck.slides.forEach((s, i) => {
    const words = (s.notes?.body?.paragraphs ?? [])
      .map(plainText)
      .join(" ")
      .split(/\s+/u)
      .filter((w) => w !== "");
    if (words.length < WORDS) return;
    const key = words.join(" ");
    const first = seen.get(key);
    if (first === undefined) seen.set(key, i + 1);
    else out.set(i, first);
  });
  return out;
}
