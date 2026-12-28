// read, of a deck.
import { matchText } from "@agentic-office/contracts/marks";
import { laidAsFiled } from "@agentic-office/deck/laid-out";
import type { ReadOptions, Refusal, Refused } from "../types.ts";
import { factsOf } from "./facts.ts";
import { linesOf, type Laid } from "./lines.ts";
import { openedDeck } from "../deck-pairs/open.ts";
import { placeOf } from "./place.ts";
import type { DeckLine, DeckReading } from "./types.ts";

/** Why a deck is not read; null for one that is. */
export function deckUnread(file: Uint8Array): Refusal | null {
  const opened = openedDeck(file);
  return opened.ok ? null : opened.refused;
}

/** A line as a caller has it, without where the folder has it. */
const lineOf = ({ file: _file, at: _at, pad: _pad, brace: _brace, mark: _mark, ...line }: Laid): DeckLine => line;

export async function readDeck(file: Uint8Array, { part, slide, find }: ReadOptions): Promise<DeckReading | Refused> {
  const unread = deckUnread(file);
  if (unread !== null) return { ok: false, refused: [unread] };
  const layout = await laidAsFiled(placeOf(file).open());
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean => sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const lines = linesOf(layout).filter(
    (l) => (part === undefined || l.part === part) && (slide === undefined || l.slide === slide) && holds(l.text),
  );
  return { ok: true, format: "deck", lines: lines.map(lineOf), facts: factsOf(layout) };
}
