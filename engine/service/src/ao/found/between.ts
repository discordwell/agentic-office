// What the rules of ao check find in a file held against the file as it was, for whoever has only the two files: no page
// is drawn, nothing is looked up on a disk, and a rule that fails is given to `failed` and passed over.
import { DEFAULT_LIMITS, openPackage } from "../../core/index.ts";
import type { StaleWorked } from "../../core/calc/index.ts";
import { deckChange, pdfChange, wordChange, wordUntrue, type BookRead, type Finding, type PdfRead } from "../check/index.ts";
import { bookParts } from "./book-parts.ts";
import { foundBy, type BookLook, type Finder } from "./look.ts";
import { notSummed, offTotalsInWord } from "./off-totals.ts";
import { innerStreams } from "./pdf-inner-streams.ts";
import { pdfUntrue } from "./pdf-untrue.ts";
import { numberedAs, readBook } from "./read-book.ts";
import { readDeckOf } from "./read-deck.ts";
import { BOOK_RULES, DECK_RULES, PDF_RULES, WORD_RULES } from "./rules.ts";

export interface Pair {
  readonly was: Uint8Array;
  readonly now: Uint8Array;
  /** "2027-03-02", as sentences say what is past. */
  readonly today: string;
  readonly failed: (rule: string, error: unknown) => void;
}
/** Null where one of the two does not read as a file of its kind. */
type Between = Promise<readonly Finding[] | null>;

export async function wordBetween({ was, now, today, failed }: Pair): Between {
  const [old, own] = [was, now].map((b) => openPackage(b, DEFAULT_LIMITS)) as [ReturnType<typeof openPackage>, ReturnType<typeof openPackage>];
  if (!old.ok || !own.ok) return null;
  const at = { was: old.doc, now: own.doc, bytes: { was, now } };
  return [...wordChange(old.doc, own.doc), ...(await foundBy(WORD_RULES, at, failed)), ...wordUntrue(old.doc, own.doc, today).filter(notSummed(offTotalsInWord(at)))];
}

/** `worked`: what the formulas of the workbook come to, asked for where the change may have left one stale. */
export async function bookBetween({ was, now, today, failed }: Pair, worked: (now: BookRead, was: BookRead) => Promise<StaleWorked>): Between {
  const [old, own] = [readBook(was), readBook(now)];
  if (typeof old === "string" || typeof own === "string") return null;
  const is = numberedAs(old, own);
  let come: Promise<StaleWorked> | null = null;
  const { parts } = bookParts<BookLook>({
    ...{ now: is, was: old, bytes: { was, now }, joined: false, today, rules: BOOK_RULES },
    worked: () => (come ??= worked(is, old)),
    look: (own) => own,
    run: (rules: readonly Finder<BookLook>[], at) => foundBy(rules, at, failed),
  });
  const found: Finding[] = [];
  for (const part of parts) found.push(...((await part()) ?? []));
  return found;
}

export async function deckBetween({ was, now, failed }: Pair): Between {
  const [old, own] = [readDeckOf(was), readDeckOf(now)];
  if (typeof old === "string" || typeof own === "string") return null;
  return [...deckChange(old, own), ...(await foundBy(DECK_RULES, { was: old, now: own, bytes: { was, now }, toFill: false }, failed))];
}

export async function pdfBetween({ was, now, today, failed }: Pair, read: (file: Uint8Array, beside: PdfRead | null) => Promise<PdfRead | string>): Between {
  const own = await read(now, null);
  const old = typeof own === "string" ? own : await read(was, own);
  if (typeof own === "string" || typeof old === "string") return null;
  const inner = innerStreams(old, own);
  if (inner.length > 0) return inner;
  return [...pdfChange(old, own), ...(await foundBy(PDF_RULES, { was: old, now: own, bytes: { was, now } }, failed)), ...pdfUntrue(old, own, today)];
}
