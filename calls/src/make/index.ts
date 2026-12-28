// make: a new file out of what others hold, its maker found by what is asked.
import { recordedFile } from "@agentic-office/service/core";
import { called } from "../called.ts";
import type { CallOptions, Refused } from "../types.ts";
import { askRead } from "./asked.ts";
import { pdfBundle } from "./bundle.ts";
import { cleanCopy } from "./copy.ts";
import { wordFilled } from "./filled.ts";
import { wordJoined } from "./joined.ts";
import { fromOld } from "./from-old.ts";
import { bookNew } from "./new-book.ts";
import { deckNew } from "./new-deck.ts";
import { wordNew } from "./new-word.ts";
import type { BookNew, CleanCopy, DeckNew, FromOld, Made, MadeBase, MadeCopy, MadeFilled, MadeFromOld, MadeJoined, MadePdf, MakeAsk, PdfBundle, WordFilled, WordOfParts, WordNew } from "./types.ts";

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
  return called("make", options, [ask], madeOf);
}

async function madeOf(given: MakeAsk): Promise<Made | Refused> {
  const read = askRead(given);
  if (!read.ok) return read;
  const made = await madeBy(read.ask);
  // A template in which nothing was filled is the file it was.
  if (!made.ok || made.format === "pdf" || ("fill" in read.ask && made.file === read.ask.fill)) return made;
  const file = recordedFile(made.file);
  return file === made.file ? made : { ...made, file };
}
/** The file made, by who makes such. */
async function madeBy(ask: MakeAsk): Promise<Made | Refused> {
  if ("fill" in ask) return wordFilled(ask);
  if ("parts" in ask) return wordJoined(ask);
  if ("papers" in ask) return pdfBundle(ask);
  if (ask.as === "copy") return cleanCopy(ask);
  if ("from" in ask) return fromOld(ask);
  if (ask.as === "word") return wordNew(ask);
  return ask.as === "workbook" ? bookNew(ask) : deckNew(ask);
}
