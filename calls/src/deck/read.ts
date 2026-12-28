// read, of a deck.
import { matchText } from "@agentic-office/contracts/marks";
import { deckLineAt } from "../check/deck.ts";
import { hintsIn, withHints } from "../hints.ts";
import type { ReadOptions, Refused } from "../types.ts";
import { sideWith } from "./compare.ts";
import { factsOf } from "./facts.ts";
import { fitsOf } from "./fits.ts";
import type { Laid } from "./lines.ts";
import { openedDeck } from "./open.ts";
import type { DeckLine, DeckReading } from "./types.ts";

/** A line as a caller has it, without where the folder has it. */
const lineOf = ({ file: _file, at: _at, pad: _pad, brace: _brace, mark: _mark, point: _point, ...line }: Laid): DeckLine => line;

export async function readDeck(file: Uint8Array, { part, slide, find, fits }: ReadOptions): Promise<DeckReading | Refused> {
  const opened = openedDeck(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const laid = await opened.file.laid();
  const { layout, lines, masters } = laid;
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean => sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const found = lines.filter((l) => (part === undefined || l.part === part) && (slide === undefined || l.slide === slide) && holds(l.text));
  const { doc } = layout.filed;
  // The title beside an alternative text has a line of its own.
  const hints = hintsIn(doc).filter((h) => h.what !== "alt_title");
  const side = sideWith({ ...laid, file: opened.file });
  const measured = new Map(fits === true ? [...new Set(found.map((l) => l.slide))].map((n) => [n, fitsOf(side, n - 1)] as const) : []);
  const fitted = (l: Laid): DeckLine => {
    const its = l.kind === "box" ? measured.get(l.slide)?.get(l.line) : undefined;
    return { ...lineOf(l), ...(its === undefined ? {} : { fits: its }) };
  };
  return { ok: true, format: "deck", lines: withHints(found.map(fitted), hints, deckLineAt(doc, layout.filed.deck.slides, lines)), facts: factsOf(layout, masters) };
}
