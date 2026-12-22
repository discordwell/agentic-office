// The part of a file a place stands in, by its headings: what a "Last reviewed" line, a version or a record of versions
// speaks for. One at the front, in what every page repeats or under a heading that is about the document ("Document
// control") speaks for the whole; one in a section for that section, and one in an appendix for what is quoted there.
import type { Place } from "./places.ts";
import { CHANGED, VERSION } from "./version.ts";

export interface Part {
  readonly head: Place;
  /** The places from its heading to the next of its depth, less a header, a footer, a note and a property. */
  readonly ids: ReadonlySet<string>;
  /** Of the file's first heading, whose words are often the whole's title. */
  readonly first: boolean;
  /** An appendix, which can quote another document. */
  readonly appendix: boolean;
}

const APPENDIX =
  /^\P{L}*(?:appendix|appendice|annex(?:e|ure)?|schedule|exhibit|attachment|anhang|anlage|anexo|apéndice|apêndice|allegato|bijlage|bilaga|bilag|vedlegg|załącznik)(?!\p{L})/iu;
const ABOUT = /(?<!\p{L})(?:about|document|dokument|documento|imprint|impressum|colophon|cover)/iu;
/** Words of a heading over what a document says of itself. */
const SHORT = 6;

/** Whether a heading is over what the document says of itself: its history, its control sheet. */
const ofItself = (text: string): boolean =>
  (text.match(/\p{L}+/gu) ?? []).length <= SHORT && [VERSION, CHANGED, ABOUT].some((is) => is.test(text));

const placed = (p: Place): boolean =>
  p.kind === "line" || p.kind === "row" || p.kind === "head" || (p.kind === "unseen" && p.id.includes(" alt "));

/** Which part each place stands in; null where it speaks for the whole file. */
export function partsOf(places: readonly Place[]): (p: Place) => Part | null {
  const body = places.filter(placed);
  const heads = body.flatMap((p, k) => (p.level === undefined ? [] : [{ p, k, level: p.level }]));
  const parts = heads.map(({ p, k, level }, n): Part & { readonly level: number; readonly whole: boolean } => {
    const next = heads.slice(n + 1).find((h) => h.level <= level);
    const ids = new Set(body.slice(k, next?.k).map((x) => x.id));
    return { head: p, ids, level, first: n === 0, appendix: APPENDIX.test(p.text), whole: n === 0 && next === undefined };
  });
  const of = new Map<string, Part | null>();
  const over: (typeof parts)[number][] = [];
  let n = 0;
  for (const p of body) {
    const part = parts[n];
    if (part !== undefined && part.head === p) {
      while ((over.at(-1)?.level ?? -1) >= part.level) over.pop();
      over.push(part);
      n += 1;
    }
    of.set(
      p.id,
      over.find((x) => x.appendix && !ofItself(x.head.text)) ?? over.findLast((x) => !x.whole && !ofItself(x.head.text)) ?? null,
    );
  }
  return (p) => of.get(p.id) ?? null;
}
