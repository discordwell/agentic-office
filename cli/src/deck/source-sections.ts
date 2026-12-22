// Which sections of a document no slide or note of a deck made from it stands for: none of the deck's lines holds the
// heading's words, a figure or a name that the document gives in that section alone, or two more of its own words.
import type { WordSection } from "@agentic-office/service/ao";
import { marksIn } from "./another-deck.ts";

/** Letters by which two forms of a word are one: "survey", "surveys", "surveyed". */
const STEM = 6;
/** A word this short names nothing. */
const SHORT = 4;
/** A section of fewer words is a line of its own, not a part of the document. */
const LEAST = 15;
/** Own words that say a line speaks of the section. */
const OWN = 2;

const words = (s: string): string[] => s.normalize("NFC").toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
const stems = (s: string): Set<string> => new Set(words(s).flatMap((w) => (w.length < SHORT || /^\d/u.test(w) ? [] : [w.slice(0, STEM)])));

interface Said {
  readonly stems: ReadonlySet<string>;
  readonly marks: ReadonlySet<string>;
}
const saidIn = (lines: readonly string[]): Said => ({ stems: stems(lines.join("\n")), marks: marksIn(lines) });
const shared = (a: ReadonlySet<string>, b: ReadonlySet<string>): string[] => [...a].filter((x) => b.has(x));

export interface Stood {
  readonly section: WordSection;
  /** The lines of the deck that speak of it. */
  readonly by: readonly string[];
}

/** Each section with the lines of the deck that stand for it. */
export function stoodFor(sections: readonly WordSection[], lines: readonly string[]): Stood[] {
  const said = sections.map((s) => saidIn([s.heading, ...s.texts]));
  const only = (k: "stems" | "marks", i: number): Set<string> =>
    new Set([...(said[i] as Said)[k]].filter((x) => said.every((o, j) => j === i || !o[k].has(x))));
  const deck = lines.map((line) => ({ line, ...saidIn([line]), figures: marksIn([`x ${line}`]) }));
  return sections.map((section, i) => {
    const [own, marks, head] = [only("stems", i), only("marks", i), stems(section.heading)];
    const by = deck.filter(
      (l) => shared(own, l.stems).length >= OWN || shared(marks, l.figures).length > 0 || (head.size > 0 && shared(head, l.stems).length === head.size),
    );
    return { section, by: by.map((l) => l.line) };
  });
}

const long = (s: WordSection): boolean => words(s.texts.join(" ")).length >= LEAST;

/** The long sections nothing stands for, and how many long ones there are. */
export function unstood(sections: readonly WordSection[], lines: readonly string[]): { readonly missing: readonly WordSection[]; readonly of: number } {
  const all = stoodFor(sections, lines).filter((x) => long(x.section));
  return { missing: all.flatMap((x) => (x.by.length === 0 ? [x.section] : [])), of: all.length };
}
