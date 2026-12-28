// make: a new file out of what others hold, its maker found by what is asked.
import { called } from "../called.ts";
import type { CallOptions, Refused } from "../types.ts";
import { pdfBundle } from "./bundle.ts";
import { cleanCopy } from "./copy.ts";
import { wordFilled } from "./filled.ts";
import { wordJoined } from "./joined.ts";
import { bookNew } from "./new-book.ts";
import { deckNew } from "./new-deck.ts";
import { wordNew } from "./new-word.ts";
import type { BookNew, CleanCopy, DeckNew, FromOld, Made, MadeBase, MadeCopy, MadeFilled, MadeFromOld, MadeJoined, MadePdf, MakeAsk, PdfBundle, WordFilled, WordOfParts, WordNew } from "./types.ts";

const notServed = (what: string): Refused => ({ ok: false, refused: [{ edit: null, code: "not_served", said: `This version does not make ${what} yet.` }] });

/**
 * A new file: `as` says of what kind, and what else is given says how it is made. Nothing given is changed. In a refusal
 * `edit` is the place, from 0, of what stands in the way: in `parts`, `papers`, `sheets` or among the names of `values`.
 */
export function make(ask: WordFilled, options?: CallOptions): Promise<MadeFilled | Refused>;
export function make(ask: WordOfParts, options?: CallOptions): Promise<MadeJoined | Refused>;
export function make(ask: CleanCopy, options?: CallOptions): Promise<MadeCopy | Refused>;
export function make(ask: PdfBundle, options?: CallOptions): Promise<MadePdf | Refused>;
export function make(ask: FromOld, options?: CallOptions): Promise<MadeFromOld | Refused>;
export function make(ask: WordNew | BookNew | DeckNew, options?: CallOptions): Promise<MadeBase | Refused>;
export async function make(ask: MakeAsk, options: CallOptions = {}): Promise<Made | Refused> {
  return called(options, [ask], madeOf);
}

async function madeOf(ask: MakeAsk): Promise<Made | Refused> {
  if ("fill" in ask) return wordFilled(ask);
  if ("parts" in ask) return wordJoined(ask);
  if ("papers" in ask) return pdfBundle(ask);
  if (ask.as === "copy") return cleanCopy(ask);
  if (ask.as === "word" && !("from" in ask)) return wordNew(ask);
  if (ask.as === "workbook" && "sheets" in ask) return bookNew(ask);
  if (ask.as === "deck" && !("from" in ask)) return deckNew(ask);
  return notServed("a file of today's kind from an older one");
}
