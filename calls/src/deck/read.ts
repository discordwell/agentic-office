// read, of a deck.
import { matchText } from "@agentic-office/contracts/marks";
import { laidAsFiled } from "@agentic-office/deck/laid-out";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { ReadOptions, Refusal, Refused } from "../types.ts";
import { factsOf } from "./facts.ts";
import { linesOf, type Laid } from "./lines.ts";
import { placeOf } from "./place.ts";
import type { DeckLine, DeckReading } from "./types.ts";

/** Whether the bytes are a deck, a slide show, a template and one with macros among them, and why such a one is not read. */
export function openedDeck(file: Uint8Array): { readonly refused: Refusal | null } | null {
  const refused = (code: string, said: string): { readonly refused: Refusal } => ({ refused: { edit: null, code, said } });
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  if (opened.ok) {
    const read = readDeck(opened.doc);
    return read.ok ? { refused: null } : refused("file_unreadable", `The deck does not read: ${read.refusal.detail}.`);
  }
  const { reason } = opened.refusal;
  if (reason === "strict_presentation")
    return refused("strict_not_served", "The deck is saved as Strict Open XML, which is not read here: saved as a plain .pptx, it is.");
  if (reason === "binary_presentation")
    return refused("format_not_served", "This is a deck of the old form (.ppt), which is not read here: saved as a .pptx, it is.");
  return null;
}

/** A line as a caller has it, without where the folder has it. */
const lineOf = ({ file: _file, at: _at, pad: _pad, brace: _brace, mark: _mark, ...line }: Laid): DeckLine => line;

/** Null for a file that is no deck. */
export async function readDeckFile(file: Uint8Array, { part, slide, find }: ReadOptions): Promise<DeckReading | Refused | null> {
  const opened = openedDeck(file);
  if (opened === null) return null;
  if (opened.refused !== null) return { ok: false, refused: [opened.refused] };
  const layout = await laidAsFiled(placeOf(file).open());
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean => sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const lines = linesOf(layout).filter(
    (l) => (part === undefined || l.part === part) && (slide === undefined || l.slide === slide) && holds(l.text),
  );
  return { ok: true, format: "deck", lines: lines.map(lineOf), facts: factsOf(layout) };
}
