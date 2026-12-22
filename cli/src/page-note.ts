// What is said of a Word file's drawn page: the note's shape and the words it names a line by.
import type { PageEnd, Placing } from "./page-ends.ts";
import type { BodyLine, PageText } from "./page-lines.ts";

export interface PageNote {
  /** What it is of, on whatever page: a note of the same key said of an earlier version is the same one. */
  readonly key: string;
  readonly page: number;
  /** Its place, `page 3`. */
  readonly at: string;
  /** What a person sees there, as the rest of a sentence that starts with the place. */
  readonly seen: string;
  /** What puts it right, a sentence without its stop. */
  readonly fix: string;
}

/** The note as one line. */
export const noteLine = (n: PageNote): string => `${n.at}: ${n.seen}. ${n.fix}.`;

/** The pages of a file, laid on its folder's lines. */
export interface Laid {
  readonly pages: readonly PageText[];
  readonly lines: readonly BodyLine[];
  readonly placing: Placing;
}

/** A line that ends a page by its own break, or starts one. */
const breaksAfter = (l: BodyLine): boolean =>
  l.breaks === true ? /\bpage\b/u.test(l.words) : / (?:page break|section break next page)$/u.test(l.words);
const breaksBefore = (l: BodyLine): boolean => l.pageBreak === true || /^page break /u.test(l.words);

/** Whether the file asks for this end: a break on the lines from the page's last to the next page's first. */
export const asked = (lines: readonly BodyLine[], e: PageEnd): boolean => {
  const next = lines[e.next];
  return (
    lines.slice(e.last, e.next).some(breaksAfter) || (!e.within && next !== undefined && breaksBefore(next))
  );
};

export const nameOf = (lines: readonly BodyLine[], at: number): string => `{${lines[at]?.anchor ?? ""}}`;

/** At most this many of a line's words are quoted. */
const QUOTED = 6;

/** The first words a page draws of the folder's line `at`, as drawn. */
export function quoted({ pages, placing }: Laid, page: number, at: number): string {
  const own = (pages[page]?.lines ?? []).filter((_, k) => placing.of[page]?.[k] === at);
  const words = own.join(" ").split(/\s+/u).filter((w) => w !== "");
  return `"${words.slice(0, QUOTED).join(" ")}${words.length > QUOTED ? " …" : ""}"`;
}

/** The empty lines between a page's last line and the next page's first. */
export const empties = (lines: readonly BodyLine[], e: PageEnd): number[] =>
  lines.flatMap((l, i) =>
    i > e.last && i < e.next && l.draws.words.length === 0 && l.table === undefined && l.breaks !== true
      ? [i]
      : [],
  );

/** At most this many words are a label, "For and on behalf of the landlord": more are text, as a sentence is. */
const SHORT = 8;
/** Whether a line is a few words of its own, a name or a date, and no text. */
export const isShort = ({ row, draws }: BodyLine): boolean =>
  row === undefined && draws.sentence !== true && draws.words.length > 0 && draws.words.length <= SHORT;
