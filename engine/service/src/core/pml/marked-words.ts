// The words a deck shows and speaks, by the proofing language their runs are marked in: which language is the deck's
// main one, and the runs of a paragraph marked in another.
import type { PartName } from "@agentic-office/types";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { DeckModel } from "./model.ts";
import { A, attr, descendants, kid } from "./xml.ts";

/** A tag's language without its region or script: `fr` of `fr-CA`. */
export const languageOf = (tag: string): string => tag.split("-")[0]?.toLowerCase() ?? "";

interface MarkedRun {
  /** Its a:rPr. */
  readonly look: number;
  readonly lang: string;
  readonly text: string;
}

const LETTER = /\p{L}/u;

/** The runs and fields of paragraph `p` that hold a letter and state the language they are in. */
export const markedRuns = (t: XmlTokens, p: number): MarkedRun[] =>
  [...descendants(t, p, "r", A), ...descendants(t, p, "fld", A)].flatMap((run) => {
    const look = kid(t, run, "rPr", A);
    const lang = look === undefined ? undefined : attr(t, look, "lang");
    const words = kid(t, run, "t", A);
    const text = words === undefined ? "" : textContent(t, words);
    return look === undefined || lang === undefined || !LETTER.test(text) ? [] : [{ look, lang, text }];
  });

export interface LanguageWords {
  words: number;
  /** The slides it is on, by number: their own words, their notes' and their charts'. */
  readonly slides: Set<number>;
}

type Tokens = (part: PartName) => XmlTokens | undefined;

/** A part and the number of the slide its words are on; 0 for one of no slide's own, as a layout. */
type PartOn = readonly [PartName, number];

/** The parts whose words a slide shows or speaks: the slide, its notes and its charts. */
export const slideParts = (deck: DeckModel): PartOn[] =>
  deck.slides.flatMap((s, i) => [
    [s.part, i + 1] as const,
    ...(s.notes === null ? [] : [[s.notes.part, i + 1] as const]),
    ...deck.kept
      .filter((k) => k.kind === "chart" && k.slides.includes(s.key))
      .map((k) => [k.part, i + 1] as const),
  ]);

/** The words of `parts`, counted by the tag they are marked in. */
export function wordsByLanguage(parts: readonly PartOn[], tokens: Tokens): Map<string, LanguageWords> {
  const out = new Map<string, LanguageWords>();
  for (const [part, slide] of parts) {
    const t = tokens(part);
    if (t === undefined) continue;
    for (const p of descendants(t, t.root, "p", A)) {
      const texts = new Map<string, string>();
      for (const r of markedRuns(t, p)) texts.set(r.lang, `${texts.get(r.lang) ?? ""}${r.text}`);
      for (const [lang, text] of texts) {
        const had = out.get(lang) ?? { words: 0, slides: new Set<number>() };
        had.words += text.split(/\s+/u).filter((w) => LETTER.test(w)).length;
        had.slides.add(slide);
        out.set(lang, had);
      }
    }
  }
  return out;
}

/** The least share of the words that makes one of the languages asked for the main one, as in a deck in two languages. */
const MAIN_SHARE = 1 / 3;

/**
 * The main language of `words`: the first of `asked` that a third of them are in, else the one most are in; null where
 * no word is marked. The regions of a language are one here, as a deck's words are often marked in several.
 */
export function mainLanguage(
  words: ReadonlyMap<string, LanguageWords>,
  asked: readonly (string | null)[],
): string | null {
  const by = new Map<string, number>();
  for (const [tag, x] of words) by.set(languageOf(tag), (by.get(languageOf(tag)) ?? 0) + x.words);
  const all = [...by.values()].reduce((a, b) => a + b, 0);
  const first = asked
    .flatMap((tag) => (tag === null ? [] : [languageOf(tag)]))
    .find((l) => (by.get(l) ?? 0) >= Math.max(1, all * MAIN_SHARE));
  return first ?? [...by].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}
