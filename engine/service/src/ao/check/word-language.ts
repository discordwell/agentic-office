// The language a Word file says its words are in, against the one they are in: a script's file says English until told
// otherwise, and Word then marks every word of a Norwegian text as misspelt.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { countried } from "@agentic-office/contracts/marks";
import { attr, mainDocumentPart, namedPart, related, relationshipsOf, smallWordHits } from "../../core/index.ts";
import { langOf } from "../../core/styles/index.ts";
import { wordRead } from "./word-read.ts";
import { isElement } from "../../core/xml/index.ts";
import { over } from "./word-tokens.ts";
import { textsIn } from "./word-words.ts";

export interface WrongLanguage {
  /** The tag the file gives most of its words. */
  readonly stated: string;
  /** The tag of the language they are in. */
  readonly spoken: string;
  /** Words of its text that Word marks for their spelling alone, British ones in a text said to be American; none where all its words are another language's. */
  readonly spelt: readonly string[];
}

const baseOf = (tag: string): string => tag.toLowerCase().split("-")[0] ?? "";
/** Danish and the two ways of writing Norwegian share most of their small words. */
const NORDIC = new Set(["no", "nb", "nn", "da"]);
const DANISH = /(?<!\p{L})(?:af|at|efter|nu|blev|bliver|hvad|mellem|være|meget|også|kun|bare|noget|nogle|uge|dage)(?!\p{L})/giu;
const NORWEGIAN = /(?<!\p{L})(?:av|å|etter|nå|ble|blir|hva|mellom|være|mye|også|kun|bare|noe|noen|uke|dager)(?!\p{L})/giu;
const NYNORSK = /(?<!\p{L})(?:ikkje|eit|frå|vere|dei|ho|kva|noko|berre|vart|meir)(?!\p{L})/giu;

/** The small words that tell a text's language must be this many, and three times those of the language it states. */
const LEAST = 12;
const TIMES = 3;

/** Spellings that American English has not, in small letters, as a name's own spelling stays; and those that British English has not. */
const BRITISH = /(?<![\p{L}-])(?:(?:col|fav|neighb|hon|harb|lab|behavi|endeav|rum)our(?:s|ed|ing|able|hood)?|(?:cent|met|lit|kilomet|centimet|millimet)res?|(?:organ|real|recogn|apolog|author|summar|priorit|minim|maxim|final|emphas|util|categor|special)is(?:e|es|ed|ing|ation|ations)|cheques?|licences?|instalments?|enrol|enrolments?|fulfil|kerbs?|jewellery|aluminium|storeys?)(?!\p{L})/gu;
const AMERICAN = /(?<!\p{L})(?:(?:col|fav|neighb|hon|harb|lab|behavi|endeav|rum)or(?:s|ed|ing|able|hood)?|(?:cent|lit|kilomet|centimet|millimet)ers?|(?:organ|real|recogn|apolog|author|summar|priorit|minim|maxim|final|emphas|util|categor|special)iz(?:e|es|ed|ing|ation|ations))(?!\p{L})/iu;
const SPELT = 3;

/** The British spellings of a text, where it has several and no American one. */
function britishIn(text: string): string[] {
  const words = [...new Set(text.match(BRITISH) ?? [])];
  return words.length < SPELT || AMERICAN.test(text) ? [] : words;
}

const count = (text: string, words: RegExp): number => (text.match(words) ?? []).length;

/** The language as its own tag: Norwegian and Danish told apart by the words they do not share. */
function told(text: string, tag: string): string {
  if (!NORDIC.has(tag)) return tag;
  const [da, nb, nn] = [count(text, DANISH), count(text, NORWEGIAN), count(text, NYNORSK)];
  return da > nb ? "da" : nn > nb ? "nn" : "nb";
}

/** Whether an element of this name is on in a part, inside an element `within` where one is named. */
function isOn(doc: OpenDocument, part: PartName | null, name: string, within?: string): boolean {
  const n = namedPart(doc, part);
  if (n === null) return false;
  return n.name.some((x, i) => x === name && isElement(n.t, i) && !OFF.has(attr(n, i, "w", "val") ?? "") && (within === undefined || over(n, i, within) >= 0));
}
const OFF = new Set(["0", "false", "off"]);

/** Whether Word is told to mark no misspelt words in this file. */
function unmarked(doc: OpenDocument): boolean {
  const parts = relationshipsOf(doc, mainDocumentPart(doc));
  return isOn(doc, related(parts, "settings"), "w:hideSpellingErrors") || isOn(doc, related(parts, "styles"), "w:noProof", "w:rPrDefault");
}

/** The language `text` is plainly in though it is stated to be in `stated`; null for none. */
function spokenIn(text: string, stated: string): string | null {
  const like = (a: string, b: string): boolean => a === b || (NORDIC.has(a) && NORDIC.has(b));
  const hits = smallWordHits(text);
  const [first] = hits;
  const own = hits.find(([tag]) => like(tag, stated));
  if (first === undefined || own === undefined || like(first[0], stated)) return null;
  const next = hits.find(([tag]) => !like(tag, first[0]))?.[1] ?? 0;
  const words = text.match(/\p{L}+/gu)?.length ?? 0;
  const plain = first[1] >= LEAST && first[1] * 7 >= words && first[1] * 2 >= next * 3 && first[1] >= own[1] * TIMES;
  return plain ? told(text, first[0]) : null;
}

/** The language most of a file's words are in, where the file says that they are in another; null where it is not plain. */
export function wrongLanguage(doc: OpenDocument): WrongLanguage | null {
  const by = new Map<string, string[]>();
  for (const p of wordRead(doc).paras) {
    // Runs of one language beside each other are one text: a word may stand in several.
    let last: string | null = null;
    for (const { text, props } of textsIn(p.para.pieces)) {
      const tag = langOf(props, "val") ?? "";
      const all = by.get(tag) ?? [];
      all.push(tag === last ? `${all.pop() ?? ""}${text}` : text);
      by.set(tag, all);
      last = tag;
    }
  }
  const texts = [...by].map(([tag, all]) => ({ tag, text: all.join(" ") }));
  const most = texts.find((t) => t.text.length * 2 > texts.reduce((n, x) => n + x.text.length, 0));
  if (most === undefined || most.tag === "") return null;
  const spoken = spokenIn(most.text, baseOf(most.tag));
  const spelt = spoken === null && most.tag.toLowerCase() === "en-us" ? britishIn(most.text) : [];
  if ((spoken === null && spelt.length === 0) || unmarked(doc)) return null;
  return { stated: most.tag, spoken: spoken === null ? "en-GB" : countried(spoken), spelt };
}
