// A hand-set face in the folder's words: "Times New Roman 12 pt", "colour FF0000", "highlight yellow", joined by "
// · " in a line's [ ] and in a span's braces, [words]{colour FF0000}. Read and written here alone. The language a
// run's Latin text is checked in is one of its words too: "lang es-ES". Words in two scripts drawn in two typefaces
// name each script's: "Latin font Georgia", "East Asian font SimSun", "complex script font Arial".
import { COLOUR_NAMES } from "./colour-names.ts";
import { HIGHLIGHTS } from "@agentic-office/types";
import type { RunLook } from "../projection.ts";
import { gutterOf, isParaLookWord, tableWidthOf, unreadHeightWord, widthsOf } from "./para-look.ts";
import { heightOf } from "./row-height.ts";
import { SCRIPTS, type Script } from "./scripts.ts";

/** A font and its size in one word, the word font before them or not. */
const FACE = /^(?:font )?(.+\S) (\d+(?:\.\d+)?) pt$/u;
const SIZE = /^(\d+(?:\.\d+)?) pt$/u;
/** A paragraph's rule, box or room typed with a width, "top rule 1 pt", "spacing 6 pt": no typeface has such a name. */
const RULED =
  /^(?:boxed|border|(?:top|bottom|left|right) (?:rule|border)|rule (?:above|below)|(?:space|gap)(?: \d| before\b| after\b| above\b| below\b)|(?:spacing|margins?|padding)\b)/iu;
/**
 * A word of a look in small letters: a name that holds one, "letter spacing 1 pt" or "bold line height 14 pt", is no
 * typeface's, and its figure no size of the words.
 */
const LOOKING =
  /(?:^|[ ,])(?:bold|italic|underlined?|strike|outlined?|shadow|shaded|shading|fill|background|highlight(?:ed)?|border(?:ed)?|boxed|rule|spacing|margins?|padding|indent|hanging|tracking|kerning|leading|raised|lowered|position|offset|baseline|width|height|rows?|columns?|level|exactly|least|before|after|centered|justified|aligned|colou?r|opacity|scale)(?=[ ,]|$)/u;
export const saysLook = (words: string): boolean => LOOKING.test(words);
/**
 * Such a rule or box with its width after it among other look words, "centered boxed 1 pt", "border bottom red 1pt": the
 * width is no size of the words'.
 */
const EDGE = "box(?:ed)?|border(?:ed)?(?: (?:top|bottom|left|right|above|below))?|(?:top|bottom|left|right) (?:rule|border|bar)|(?:rule|line) (?:above|below|under)";
const RULE_WIDTH = new RegExp(`(?:^| )(?:${EDGE})(?: (?:in )?(?:[0-9A-F]{6}|${COLOUR_NAMES}))? \\d+(?:\\.\\d+)? ?p[tx]\\b(?! (?:before|after)\\b)`, "iu");
export const holdsRuleWidth = (words: string): boolean => RULE_WIDTH.test(words);
const FONT = /^font (.+\S)$/u;
const SCRIPT_FONT = /^(Latin|East Asian|complex script) font (.+?\S)(?: (\d+(?:\.\d+)?) pt)?$/iu;
/** Each script as a look word names its typeface. */
const SCRIPT_NAMES: Readonly<Record<Script, string>> = {
  latin: "Latin",
  eastAsia: "East Asian",
  complex: "complex script",
};
/** One script's typeface as a look word, "East Asian font SimSun", or the script's typeface alone, "East Asian font". */
export const scriptFont = (script: Script, font?: string): string =>
  [`${SCRIPT_NAMES[script]} font`, ...(font === undefined ? [] : [font])].join(" ");
const INK = /^colou?r (auto|[0-9A-Fa-f]{6})$/u;
const MARKER = /^highlight (\S+)$/u;
/** A language tag as Word writes one in w:lang: "es-ES", "x-none". A longer first word, as "English", is a name. */
export const LANGUAGE_TAG: RegExp = /^(?:[A-Za-z]{2,3}|x)(?:-[A-Za-z0-9]{1,8})*$/u;
const LANG = /^lang (\S+)$/u;
const MARKERS = new Map<string, string>(
  [...HIGHLIGHTS, "none"].map((h) => [h.toLowerCase(), h] as const),
);

/** One face word read into `out`, or false when it is none. */
export function faceWord(
  item: string,
  out: { -readonly [K in keyof RunLook]: RunLook[K] },
): boolean {
  // "indent 18 pt" reads as a font and a size: an indent word is no face word, nor a table's width, widths, gutter or
  // its rows' height, nor a line spacing or a height in a form no save reads, nor a rule with a width.
  if (
    RULED.test(item) ||
    holdsRuleWidth(item) ||
    isParaLookWord(item) ||
    unreadHeightWord(item) ||
    heightOf(item, "rows") !== null ||
    widthsOf(item) !== null ||
    tableWidthOf(item) !== null ||
    gutterOf(item) !== null
  )
    return false;
  const own = SCRIPT_FONT.exec(item);
  const script = SCRIPTS.find((s) => SCRIPT_NAMES[s].toLowerCase() === own?.[1]?.toLowerCase());
  if (own !== null && script !== undefined) {
    out[script] = own[2] ?? "";
    if (own[3] !== undefined) out.size = Number(own[3]);
    return true;
  }
  const face = FACE.exec(item);
  if (face !== null && saysLook(face[1] ?? "")) return false;
  if (face !== null) {
    out.font = face[1] ?? "";
    out.size = Number(face[2]);
    return true;
  }
  const size = SIZE.exec(item);
  if (size !== null) out.size = Number(size[1]);
  const font = FONT.exec(item);
  if (font !== null) out.font = font[1] ?? "";
  const ink = (INK.exec(item)?.[1] ?? "").toUpperCase();
  if (ink !== "") out.color = ink === "AUTO" ? "auto" : ink;
  const marker = MARKERS.get((MARKER.exec(item)?.[1] ?? "").toLowerCase());
  if (marker !== undefined) out.highlight = marker;
  const lang = LANG.exec(item)?.[1];
  const tagged = lang !== undefined && LANGUAGE_TAG.test(lang);
  if (tagged) out.lang = lang;
  return size !== null || font !== null || ink !== "" || marker !== undefined || tagged;
}

/** True when an item of a line's [ ] is a face word. */
export const isFaceWord = (item: string): boolean => faceWord(item, {});

/** True when an item of a line's [ ] names a language. */
export const isLangWord = (item: string): boolean => /^lang /u.test(item) && isFaceWord(item);

/** A word that starts as a language does and names no language tag: read as nothing, it would set no language. */
export const unreadLangWord = (word: string): boolean => /^lang\b/u.test(word) && !isFaceWord(word);

/** A language as English names it, "Spanish" for "es". */
export const languageName = (tag: string): string =>
  new Intl.DisplayNames(["en"], { type: "language" }).of(tag) ?? tag;

/** A language with the country most of its speakers live in, "es-ES" for "es", as Word names one. */
export function countried(tag: string): string {
  const { language, region } = new Intl.Locale(tag).maximize();
  return region === undefined ? language : `${language}-${region}`;
}

/** The languages a word may name in place of their tags, by code. */
const NAMED =
  "ar bg cs cy da de el en es et fi fr ga he hi hr hu id is it ja ko lt lv nb nl pl pt ro ru sk sl sr sv th tr uk vi zh";
/** The tag of the language that `words` name in English, "de-DE" for "lang German"; es-ES where they name none. */
function tagNamed(words: string): string {
  const said = words.toLowerCase();
  const nameOf = (c: string): string => languageName(c).toLowerCase().split(" ")[0] ?? c;
  return countried(NAMED.split(" ").find((c) => said.includes(nameOf(c))) ?? "es");
}

/** How a language is written, from the words the reader takes, for `words` that name one in no such form. */
export const langForm = (words: string): string =>
  `a language as lang ${tagNamed(words)}, its language tag`;

/** A span's words read as a face, or null when one of them is no face word. */
export function readFace(words: string): RunLook | null {
  const out: { -readonly [K in keyof RunLook]: RunLook[K] } = {};
  const items = words.split("·").map((w) => w.trim());
  return items.every((w) => faceWord(w, out)) ? out : null;
}

const NAMED_LOOK = /^(?:colou?r|highlight|(?:(?:Latin|East Asian|complex script) )?font) \S/iu;

/**
 * The { } of a [words]{look} in a text whose file takes none, as a slide's or a cell's, or null: face words, or a
 * colour by a name no { } reads, as {colour accent1}. A backslash before the ] or the { keeps them as signs.
 */
export function typedLook(text: string): string | null {
  for (const [whole, words = ""] of text.matchAll(/(?<!\\)\]\{([^{}]*)\}/gu))
    if (words.split("·").every((w) => isFaceWord(w.trim()) || NAMED_LOOK.test(w.trim())))
      return whole.slice(1);
  return null;
}

/**
 * A face as its words, in a fixed order. The font goes with a size, so `fill` gives the one missing: its styles'
 * value, which a reader takes back as no change.
 */
export function faceWords(look: RunLook, fill: RunLook = {}): string[] {
  const own = SCRIPTS.flatMap((s) => (look[s] === undefined ? [] : [scriptFont(s, look[s])]));
  const filled = own.length > 0 || look.size === undefined ? undefined : fill.font;
  const font = look.font ?? filled;
  const size = look.size ?? (look.font === undefined ? undefined : fill.size);
  const out: string[] = [];
  if (font !== undefined && size !== undefined) out.push(`${font} ${String(size)} pt`, ...own);
  else {
    if (font !== undefined) out.push(`font ${font}`);
    out.push(...own);
    if (size !== undefined) out.push(`${String(size)} pt`);
  }
  if (look.color !== undefined) out.push(`colour ${look.color}`);
  if (look.highlight !== undefined) out.push(`highlight ${look.highlight}`);
  if (look.lang !== undefined) out.push(`lang ${look.lang}`);
  return out;
}

/** One key per face: two faces with one key show alike. */
export const faceKey = (look: RunLook | null | undefined): string =>
  look === null || look === undefined
    ? ""
    : [
        ...[look.font, look.latin, look.eastAsia, look.complex].map((f) => f?.toLowerCase()),
        look.size,
        look.color,
        look.highlight,
        look.lang?.toLowerCase(),
      ].join("|");
