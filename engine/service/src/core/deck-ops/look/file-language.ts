// The proofing language of a deck's words, so that a screen reader speaks them in it: of the slides, their notes, the
// layouts, the masters and the charts, whose text the slides show or inherit. A run with no a:rPr gains one; every
// a:rPr, a:endParaRPr and list level's a:defRPr takes the tag, a chart's too. Words marked in a language other than
// the main one stay in it, unless every word is asked.
import type { PartName } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { readEl, RPR_ATTRS, withAttr, writeEl } from "../../deck-write/el.ts";
import {
  languageOf,
  mainLanguage,
  markedRuns,
  slideParts,
  wordsByLanguage,
  type DeckModel,
} from "../../pml/index.ts";
import { A, attr, descendants, kid } from "../../pml/xml.ts";
import { elementRange, isElement, localName, namespaceOf, tagName } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import { TOKEN, type XmlTokens } from "../../xml/tokenize.ts";

const TAGGED = ["rPr", "endParaRPr", "defRPr"] as const;
const IS_TAGGED: ReadonlySet<string> = new Set(TAGGED);

/** Whether a tag is of another language than each of `these`. */
const isOther = (tag: string, these: ReadonlySet<string>): boolean => !these.has(languageOf(tag));

/** The text properties of a part that stay in their language: those of words in none of `these`, their paragraph's with them. */
function staying(t: XmlTokens, these: ReadonlySet<string>): Set<number> {
  const out = new Set<number>();
  for (const p of descendants(t, t.root, "p", A)) {
    if (!markedRuns(t, p).some((r) => isOther(r.lang, these))) continue;
    for (const el of TAGGED.flatMap((name) => descendants(t, p, name, A))) {
      const lang = attr(t, el, "lang");
      if (lang !== undefined && isOther(lang, these)) out.add(el);
    }
  }
  return out;
}

/** Each language tag of a part but those that stay set to `lang`, a run with no properties given them. */
function tagSplices(t: XmlTokens, lang: string, stays: ReadonlySet<number>): XmlSplice[] {
  const a = prefixFor(t, A);
  const pfx = a === null ? "" : `${a}:`;
  const out: XmlSplice[] = [];
  const last = t.pair[t.root] ?? t.root;
  for (let el = t.root + 1; el < last; el++) {
    if (!isElement(t, el) || namespaceOf(t, el) !== A || stays.has(el)) continue;
    const local = localName(tagName(t, el));
    if (IS_TAGGED.has(local))
      out.push({
        ...elementRange(t, el),
        text: writeEl(withAttr(readEl(t, el), "lang", lang, RPR_ATTRS)),
      });
    else if (
      (local === "r" || local === "fld") &&
      t.kind[el] === TOKEN.start &&
      kid(t, el, "rPr", A) === undefined
    ) {
      const at = t.start[el + 1] ?? elementRange(t, el).from;
      out.push({ from: at, to: at, text: `<${pfx}rPr lang="${lang}"/>` });
    }
  }
  return out;
}

/** The parts whose text the slides inherit: their masters and layouts, and the notes' master. */
const sharedParts = (deck: DeckModel): PartName[] => [
  ...deck.masters.flatMap((m) => [m.part, ...m.layouts.map((l) => l.part)]),
  ...(deck.notesMaster === null ? [] : [deck.notesMaster.part]),
];

/**
 * The splices of each part that set the deck's words to `asked`'s first tag: its main language's (mainLanguage) and
 * those of no language, or `all`. The masters and layouts, which may come from another deck, have a main one of their own.
 */
export function languageSplices(
  deck: DeckModel,
  tokens: (part: PartName) => XmlTokens,
  asked: readonly [string, string | null],
  all: boolean,
): (readonly [PartName, XmlSplice[]])[] {
  const [lang] = asked;
  const of = (parts: readonly (readonly [PartName, number])[]): (readonly [PartName, XmlSplice[]])[] => {
    const main = mainLanguage(wordsByLanguage(parts, tokens), asked);
    const these = new Set([languageOf(lang), ...(main === null ? [] : [main])]);
    return [...new Set(parts.map(([part]) => part))].map((part) => {
      const t = tokens(part);
      return [part, tagSplices(t, lang, all ? new Set() : staying(t, these))] as const;
    });
  };
  const charts = deck.kept.filter((k) => k.kind === "chart").map((k) => k.part);
  const onSlides = slideParts(deck);
  const loose = charts.filter((c) => !onSlides.some(([part]) => part === c)).map((c) => [c, 0] as const);
  return [...of([...onSlides, ...loose]), ...of(sharedParts(deck).map((part) => [part, 0] as const))];
}
