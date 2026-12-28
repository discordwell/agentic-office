// read, of a deck.
import { matchText } from "@agentic-office/contracts/marks";
import { giveWay } from "@agentic-office/contracts/turns";
import { laidAsFiled } from "@agentic-office/deck/laid-out";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck as deckIn } from "@agentic-office/service/core/pml";
import type { ReadOptions, Refusal, Refused } from "../types.ts";
import { factsOf } from "./facts.ts";
import { linesOf, type Laid } from "./lines.ts";
import { placeOf } from "./place.ts";
import type { DeckLine, DeckReading } from "./types.ts";

/** Why a deck is not read, a slide show, a template and one with macros among them; null for one that is. */
export function deckUnread(file: Uint8Array): Refusal | null {
  const refused = (code: string, said: string): Refusal => ({ edit: null, code, said });
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  if (opened.ok) {
    const read = deckIn(opened.doc);
    return read.ok ? null : refused("file_unreadable", `The deck does not read: ${read.refusal.detail}.`);
  }
  const { reason, detail } = opened.refusal;
  if (reason === "strict_presentation")
    return refused("strict_not_served", "The deck is saved as Strict Open XML, which is not read here: saved as a plain .pptx, it is.");
  return refused("file_unreadable", `The deck does not read: ${detail}.`);
}

/** A line as a caller has it, without where the folder has it. */
const lineOf = ({ file: _file, at: _at, pad: _pad, brace: _brace, mark: _mark, ...line }: Laid): DeckLine => line;

export async function readDeck(file: Uint8Array, { part, slide, find }: ReadOptions): Promise<DeckReading | Refused> {
  const unread = deckUnread(file);
  if (unread !== null) return { ok: false, refused: [unread] };
  await giveWay();
  const layout = await laidAsFiled(placeOf(file).open());
  await giveWay();
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean => sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const lines = linesOf(layout).filter(
    (l) => (part === undefined || l.part === part) && (slide === undefined || l.slide === slide) && holds(l.text),
  );
  return { ok: true, format: "deck", lines: lines.map(lineOf), facts: factsOf(layout) };
}
