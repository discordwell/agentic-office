// What a script's source leaves in a text: Markdown's marks, "**Bring a rope**" or "## Fees", the codes of a program,
// "Pier A\nPier B" or "Larch &amp; Lowe", the way a program writes a value out for itself, "['Larch', 'Lowe']" or
// "datetime.date(2026, 1, 5)", the midnight it gives a day that has no time, "2026-01-05 00:00:00", its word for no
// value, "nan", in a cell, a figure as it holds one, "12.700000000000001", and a place it never filled in, "{name}". "None" and "**" beside a figure are a
// writer's own. So does the mark ao's own text of a Word file starts a line with, "[Title] The year" (word-markup.ts).
// And letters that it read in the wrong encoding (garbled.ts).
import { inQuotes } from "../stale/standing.ts";
import { garbledIn } from "./garbled.ts";

export type MarkupKind = "markdown" | "codes" | "values" | "midnights" | "empty" | "emptied" | "style" | "garbled" | "digits" | "places";
export interface Markup {
  readonly kind: MarkupKind;
  /** The words that show it. */
  readonly words: string;
}

/** Faces that code is set in, in which such marks are the code's own. */
export const CODE_FACE: RegExp = /courier|consol|mono|menlo|monaco|typewriter|cmtt|lmtt|sftt|(?:source|fira|cascadia) ?code/iu;

const MARKDOWN = [
  /(?<![*\p{L}\p{N}])\*\*(?=[^\s*])[^*]{1,120}?(?<=[^\s*])\*\*(?![*\p{L}\p{N}])/gu,
  // "__init__" is a name a program gives, and no word in bold.
  /(?<![_\p{L}\p{N}])__(?![a-z]+__)(?=[^\s_])[^_]{1,120}?(?<=[^\s_])__(?![_\p{L}\p{N}])/gu,
  /^#{2,6} (?=\p{L}|\d).{1,120}/gu,
  /^\|?(?:\s*:?-{3,}:?\s*\|)+(?:\s*:?-{3,}:?\s*)?$/gu,
  /^```.*/gu,
  /(?<!!)\[[^\]]{1,80}\]\(https?:\/\/[^)\s]+\)/gu,
];
/** What is left behind a word where bold words were taken out from between their marks. */
const EMPTIED = /\S*\p{L}{3}[.,;:!?)]?\*{4}(?![*\p{L}\p{N}])/gu;
/** Four stars are a house's own, and three or five beside them make them a count. */
const STARRED = /hotel|\bstars?\b|\bsterne?\b|\blodge\b|\bresort\b|(?<!\*)\*{3}(?:\*\*)?(?!\*)/iu;
const CODES = [
  /[^\s\\]*[\p{L}\p{N}.,;)]\\n(?=[\p{Lu}\p{N}•*-])[^\s\\]*/gu,
  /\S*&(?:amp|lt|gt|nbsp|quot|apos|ndash|mdash|#\d{2,5}|#x[0-9a-f]{2,5});\S*/giu,
  /\S*\\u[0-9a-f]{4}\S*/giu,
  /\S*<br\s?\/?>\S*|<(b|i|u|strong|em|p|li)>[^<>]{1,120}<\/\1>/gu,
  /\[object Object\]/gu,
];
const QUOTED = `(?:'[^'\\n]*'|"[^"\\n]*'[^"\\n]*")`;
const ITEM = `(?:${QUOTED}|-?\\d+(?:\\.\\d+)?|None|True|False|nan)`;
/** A list, a pair that is the whole text, a dict, a value by the name of its type, and a thing by its place in memory. */
const VALUES = [
  new RegExp(`\\[(?:${ITEM}, )*${QUOTED}(?:, ${ITEM})*\\]`, "gu"),
  new RegExp(`^\\((?=[^']*')${ITEM}(?:, ${ITEM})+\\)$`, "gu"),
  new RegExp(`\\{${QUOTED}: [^{}]+\\}`, "gu"),
  /\b(?:datetime\.(?:datetime|date|time|timedelta)\((?=[-\d]|\w+=)|(?:Timestamp|Timedelta|Decimal|UUID)\((?=')|np\.\w+\(|array\((?=\[))[^()]*\)/gu,
  /<(?:class '[^'<>]+'|[\w.]+ object at 0x[\da-f]+)>/giu,
];
const MIDNIGHT = /(?<![\d-])\d{4}-\d{2}-\d{2}[ T]00:00:00(?:\.0+)?(?![\d:])/gu;
const OTHER_TIME = /(?<![\d-])\d{4}-\d{2}-\d{2}[ T](?!00:00:00)\d{2}:\d{2}:\d{2}/u;
/** A number that is none as a script puts it out, "£nan" too, and a heading that pandas gives a column without one. */
const NO_VALUE = /^(?:[£$€¥]\s?)?(?:nan|NaN)(?:\s?%)?$|^(?:NaT|<NA>|undefined|null|Unnamed: \d+)$/u;
/** A sum to the last digit a program holds it by, "12.700000000000001", but pi, and the ".0" it puts behind a whole amount, "£1200.0": a writer who sets one decimal parts the thousands. */
const DIGITS = [/(?<![\d.,])(?!3\.14159|2\.71828)[£$€¥]?\d[\d,]*\.\d{12,17}(?![\d.])%?/gu, /[£$€¥]\s?\d{4,}\.0(?![\d.,]*\d)(?!\s?\p{L})/gu];
/** A place that a script was to fill in, "{name}", "${owner}", "{fee:,.2f}", "%s" or "%(name)s", and its word for nothing where one was, "£NaN", "Dear None". */
const PLACES = [
  /(?<![{\w\\^_])\$?\{(?:[a-z_]\w{2,}(?:\.[a-z_]\w*|\[[^[\]{}]{1,30}\])*(?:![rsa])?(?::[^{}\s]{1,8})?|[a-z_]\w*:[,.\d]*[a-z%])\}(?![}@])/gu,
  /(?<![\w%])(?<!\d\s)%(?:\([a-z_][\w ]*\)[sd]|s|\.\df)(?![\p{L}\p{N}])/gu,
  /(?:[£$€¥]\s?|(?<!\p{L})[Dd]ear )(?:nan|NaN|None|undefined|null)(?!\p{L})/gu,
  /(?:(?<!\p{L})(?:to|for|by|from|with|and)|:) (?:undefined|NaN|NaT|(?<=: )nan)(?=[,.;)]|\s*$| (?:for|on|to|by|from|and|of|in|at)(?!\p{L}))/gu,
];
/** A path, whose parts begin with a backslash. */
const PATH = /\p{L}:\\|\\\\/u;
/** What a text is about that shows such marks on purpose. */
const ABOUT = /\b(?:markdown|html|xml|json|javascript|python|regex|latex|source code|escape sequences?|utf-?8|unicode|character (?:encodings?|sets?)|mojibake)\b/iu;

const shown = (text: string, all: readonly RegExp[]): string[] => all.flatMap((re) => [...text.matchAll(re)].map((m) => m[0].trim()));

/** The places left in a text's own words: a letter it quotes whole, "“Dear {name}, your boat is ready”", shows where each name goes. */
const placesIn = (text: string): string[] => PLACES.flatMap((re) => [...text.matchAll(re)].filter((m) => !inQuotes(text, m.index)).map((m) => m[0].trim()));

/** Whether a text is about such marks: it means those it shows. */
export const aboutMarkup = (text: string): boolean => ABOUT.test(text);

/** What the diagrams of UML say of a thing in braces, "+ rooms {ordered}", and the sign by which one knows them, "«FeatureType»". */
const SAID_OF = /^\{(?:ordered|unordered|unique|nonunique|sequence|bag|union|root|leaf|abstract|disjoint|complete|incomplete|overlapping|readOnly|frozen|addOnly|xor)\}$/iu;
const STEREOTYPE = /(?:«|<<)\s?\p{L}[\p{L} ]*(?:»|>>)/u;

/** The marks of a file's texts, less those that others of its texts explain: where one tells another time, a midnight is a time too, and a diagram says "{ordered}" of what it shows. */
export function lessMeant<M extends Markup>(marks: readonly M[], texts: readonly string[]): readonly M[] {
  const [times, said] = [marks.some((m) => m.kind === "midnights") && texts.some((t) => OTHER_TIME.test(t)), marks.some((m) => SAID_OF.test(m.words)) && texts.some((t) => STEREOTYPE.test(t))];
  return times || said ? marks.filter((m) => !(times && m.kind === "midnights") && !(said && SAID_OF.test(m.words))) : marks;
}

/** Whether a mark is the old file's own, by the marks that it had: the same words, or one of a kind that its owner goes on with in other words, a template's line or place or a day of an export. */
export const isOwnMark = (m: Markup, had: readonly Markup[]): boolean =>
  had.some((h) => h.words === m.words || (h.kind === m.kind && (m.kind === "style" || m.kind === "midnights" || m.kind === "places")));

/** Every such mark of one text; `cell`: the text is all that a cell holds. */
export function markupOf(text: string, cell: boolean): Markup[] {
  const of = (kind: MarkupKind, words: readonly string[]): Markup[] => words.map((w) => ({ kind, words: w }));
  if (cell && NO_VALUE.test(text)) return of("empty", [text]);
  return [
    ...of("markdown", shown(text, MARKDOWN)),
    ...of("emptied", STARRED.test(text) ? [] : shown(text, [EMPTIED])),
    ...of("codes", PATH.test(text) ? [] : shown(text, CODES)),
    ...of("values", shown(text, VALUES)),
    ...of("midnights", shown(text, [MIDNIGHT])),
    ...of("digits", shown(text, DIGITS)),
    ...of("garbled", garbledIn(text)),
    ...of("places", placesIn(text)),
  ];
}
