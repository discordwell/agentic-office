// What the rules of ao check find in a file held against the file as it was, for whoever has only the two files: no page
// is drawn, nothing is looked up on a disk, and a rule that fails is given to `failed` and passed over.
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "../../core/index.ts";
import type { StaleWorked } from "../../core/calc/index.ts";
import { deckChange, pdfChange, wordChange, wordUntrue, type BookRead, type DeckRead, type Finding, type PdfRead } from "../check/index.ts";
import { wordReadPlaces } from "../check/word-places.ts";
import { wordRead } from "../check/word-read.ts";
import { bookParts } from "./book-parts.ts";
import { foundBy, NOTHING_BESIDE, type BookLook, type DeckLook, type Finder } from "./look.ts";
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

/** One of a place that reads as others in its file do: which of them it is, from 0, in the file's order, and how many they are. */
export interface FoundAmong extends Finding {
  readonly among?: { readonly nth: number; readonly of: number };
}

/** A finding whose key names a paragraph or a row by its number, with which of those of the same words it is. */
function among(doc: OpenDocument): (f: Finding) => FoundAmong {
  const places = wordReadPlaces(wordRead(doc));
  return (f) => {
    const own = places.find((p) => ` ${f.key} `.includes(` ${p.id} `));
    const alike = own === undefined ? [] : places.filter((p) => p.text === own.text);
    return own === undefined || alike.length < 2 ? f : { ...f, among: { nth: alike.indexOf(own), of: alike.length } };
  };
}

export async function wordBetween({ was, now, today, failed }: Pair): Promise<readonly FoundAmong[] | null> {
  const [old, own] = [was, now].map((b) => openPackage(b, DEFAULT_LIMITS)) as [ReturnType<typeof openPackage>, ReturnType<typeof openPackage>];
  if (!old.ok || !own.ok) return null;
  const at = { was: old.doc, now: own.doc, bytes: { was, now } };
  return [...wordChange(old.doc, own.doc), ...(await foundBy(WORD_RULES, at, failed)), ...wordUntrue(old.doc, own.doc, today).filter(notSummed(offTotalsInWord(at))).map(among(own.doc))];
}

/** `worked`: what the formulas of the workbook come to, asked for where the change may have left one stale. */
export async function bookBetween({ was, now, today, failed }: Pair, worked: (now: BookRead, was: BookRead) => Promise<StaleWorked>): Between {
  const [old, own] = [readBook(was), readBook(now)];
  if (typeof old === "string" || typeof own === "string") return null;
  const is = numberedAs(old, own);
  let come: Promise<StaleWorked> | null = null;
  const { parts } = bookParts<BookLook>({
    ...{ now: is, was: old, bytes: { was, now }, joined: false, beside: NOTHING_BESIDE, today, rules: BOOK_RULES },
    worked: () => (come ??= worked(is, old)),
    look: (own) => own,
    run: (rules: readonly Finder<BookLook>[], at) => foundBy(rules, at, failed),
  });
  const found: Finding[] = [];
  for (const part of parts) found.push(...((await part()) ?? []));
  return found;
}

/** `more`: the rules that reckon with where a deck's pieces lie, and `untrue`, what its words say that is so no more: these are of who lays decks out (engine/deck/src/found). */
export async function deckBetween({ was, now, failed }: Pair, more: readonly Finder<DeckLook>[], untrue: (read: { readonly was: DeckRead; readonly now: DeckRead }) => Promise<readonly Finding[]>): Between {
  const [old, own] = [readDeckOf(was), readDeckOf(now)];
  if (typeof old === "string" || typeof own === "string") return null;
  const looked = await foundBy([...DECK_RULES, ...more], { was: old, now: own, bytes: { was, now }, toFill: false }, failed);
  return [...deckChange(old, own), ...looked, ...(await untrue({ was: old, now: own }))];
}

export async function pdfBetween({ was, now, today, failed }: Pair, read: (file: Uint8Array, beside: PdfRead | null) => Promise<PdfRead | string>): Between {
  const own = await read(now, null);
  const old = typeof own === "string" ? own : await read(was, own);
  if (typeof own === "string" || typeof old === "string") return null;
  const inner = innerStreams(old, own);
  if (inner.length > 0) return inner;
  return [...pdfChange(old, own), ...(await foundBy(PDF_RULES, { was: old, now: own, bytes: { was, now } }, failed)), ...pdfUntrue(old, own, today)];
}
