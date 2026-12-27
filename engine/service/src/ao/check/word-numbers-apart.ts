// A new caption or heading of a Word file whose number is not made as the others' are: "Figure 3" typed among captions
// that a field counts, so that a list of figures passes it over and the next one is 3 again; and a heading without a
// number where all others of its level have one that somebody typed.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, listed, type Finding } from "./things.ts";
import { pairedParas, wordRead, type TextPara, type WordRead } from "./word-read.ts";

/** Captions that a field counts, and headings with a typed number, from which on that is the file's way. */
const COUNTED = 2;
const NUMBERED = 3;
const CAPTION = /^(\p{L}[\p{L}.]*)\s(\d{1,3})(?=\s?[:.–—|-](?!\d)|\s+\p{Lu}|$)/u;
const NUMBER = /^\d{1,2}(?:\.\d{1,2})*[.):]?\s+(?=\p{L})/u;
/** Headings that many a file leaves without a number among numbered ones. */
const OWN_WAY = /^(?:contents|table of|references|bibliography|sources|glossary|index|abstract|summary|acknowledg|appendi|annex|schedule|attachment|exhibit|notes?\b|about\b|sign|contact|inhalt|literatur|quellen|anhang|anlage|sommaire|bibliographie|annexe)/iu;

/** The word and the number of a caption, and whether somebody typed the number; null for another line. */
function captionOf(p: TextPara): { readonly of: string; readonly n: string; readonly isTyped: boolean; readonly way: string } | null {
  const [, of, n] = CAPTION.exec(p.said) ?? [];
  return of === undefined || n === undefined || p.body === null ? null : { of, n, isTyped: CAPTION.exec(p.words)?.[2] === n, way: `${of} ${p.body.style}` };
}

/** The captions with a typed number among those of the same word and style that a field counts. */
function typedAmong(r: WordRead): { readonly said: string; readonly of: string; readonly n: string }[] {
  const all = r.paras.flatMap((p) => { const c = captionOf(p); return c === null ? [] : [{ ...c, said: p.said }]; });
  const byField = Map.groupBy(all.filter((c) => !c.isTyped), (c) => c.way);
  return all.filter((c) => c.isTyped && (byField.get(c.way)?.length ?? 0) >= COUNTED);
}

function captionsTyped(was: WordRead | null, now: WordRead): Finding[] {
  const old = new Set(was === null ? [] : typedAmong(was).map((c) => c.said));
  return typedAmong(now).filter((c) => !old.has(c.said)).map((c) => ({
    key: `typed among counted ${c.said}`,
    at: `the caption "${cut(c.said)}"`,
    seen: `its number is typed, where a field counts the others: a list of them passes it over, and the next one put in is ${c.n} again`,
    fix: `Put a field in the number's place, as the others have it (SEQ ${c.of} \\* ARABIC, copied from one of them)`,
    rank: 2,
  }));
}

const headsOf = (r: WordRead): TextPara[] => r.paras.filter((p) => p.heading !== null && p.said !== "" && !p.cell);

/** The headings of one level from the first with a typed number on. */
const countedFrom = (all: readonly TextPara[]): readonly TextPara[] => all.slice(Math.max(0, all.findIndex((p) => NUMBER.test(p.said))));

/** Whether the headings of a level have all a typed number, from the first that has one on. */
function isNumbered(all: readonly TextPara[] | undefined): boolean {
  const from = countedFrom(all ?? []);
  return from.length >= NUMBERED && from.every((p) => p.label === null && NUMBER.test(p.said));
}

function headingsBare(was: WordRead, now: WordRead): Finding[] {
  const old = Map.groupBy(headsOf(was), (p) => p.heading);
  if (![...old.values()].some(isNumbered)) return [];
  const stood = new Set(pairedParas(was, now).to.values());
  return [...Map.groupBy(headsOf(now), (p) => p.heading)].filter(([level]) => isNumbered(old.get(level))).flatMap(([, all]): Finding[] => {
    const from = countedFrom(all);
    const bare = from.filter((p) => !stood.has(p) && p.label === null && !/\d/u.test(p.said) && !OWN_WAY.test(p.said));
    const [first] = bare;
    const before = from.slice(0, first === undefined ? 0 : from.indexOf(first)).findLast((p) => NUMBER.test(p.said));
    if (before === undefined) return [];
    const isOne = bare.length === 1;
    return [{
      key: `bare among numbered ${bare.map((p) => p.said).join("|")}`,
      at: "the text",
      seen: `the new ${isOne ? "heading" : "headings"} ${listed(bare.map((p) => `"${cut(p.said)}"`))} ${isOne ? "has" : "have"} no number, where those of ${isOne ? "its" : "their"} level have a typed one, as "${cut(before.said)}" before ${isOne ? "it" : "them"}`,
      fix: `Give ${isOne ? "it its number" : "them their numbers"} and count on in those after, and in what refers to them`,
      rank: 2,
    }];
  });
}

export function numbersApart(before: OpenDocument | null, after: OpenDocument): Finding[] {
  const [was, now] = [before === null ? null : wordRead(before), wordRead(after)];
  return [...captionsTyped(was, now), ...(was === null ? [] : headingsBare(was, now))];
}
