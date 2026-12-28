// The words with a year of late that the masters and layouts of a deck draw on its slides, still those of the deck it was
// made from: one made in the look of another (ao new --like) or written over it. Every slide shows them, and a person
// reads them as this deck's: "Spring 2024" on the slides of an autumn one. A year this deck's own slides say too is this
// deck's, one of long ago is its owner's, as "since 1987" is, and so is an address.
import type { StillFault } from "@agentic-office/service/ao/found";
import { isAnother } from "./another-deck.ts";
import { keyOf, type DeckSaid } from "./deck-said.ts";
import { OLD, quote } from "./left-of-old.ts";
import { MASTER_MD } from "@agentic-office/deck/master-words";
import type { Work } from "./work.ts";

const YEARS = /\b20\d\d\b/gu;
/** A year this long ago or less dates a deck. */
const LATE = 10;

/** The years of the words that date a deck, but those its own slides say. */
function dated(words: string, now: DeckSaid, today: number): string[] {
  const said = now.slides.flatMap((s) => [...s.lines, ...s.notes]).join("\n");
  return (words.match(YEARS) ?? []).filter((y) => Number(y) >= today - LATE && !said.includes(y));
}

/** Those words, each with its line of master.md. */
export function drawnLeft({ old, now, base }: Pick<Work, "old" | "now" | "base">): StillFault[] {
  // A deck made in another's look begins with no slide.
  if (old.slides.length > 0 && !isAnother(old, now)) return [];
  const lines = (base.files[MASTER_MD] ?? "").split("\n");
  const today = new Date().getFullYear();
  return old.drawn.flatMap(({ words }): StillFault[] => {
    if (!now.drawn.some((d) => d.words === words && d.slides.length > 0) || dated(words, now, today).length === 0) return [];
    const n = lines.findIndex((l) => l.startsWith("{") && ` ${keyOf(l)} `.includes(` ${keyOf(words)} `)) + 1;
    return [
      {
        key: `old drawn ${keyOf(words)}`,
        at: `the words ${quote(words)}, which the master or the layouts draw on the slides`,
        seen: `still of ${OLD}`,
        fix: `Write this deck's own on ${n === 0 ? MASTER_MD : `${MASTER_MD} line ${n}`}, or delete the line`,
        rank: 2,
        named: false,
      },
    ];
  });
}
