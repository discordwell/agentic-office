// A look word of a [ ] as it is typed another way, made the word the folder writes: `center`, `space after 12pt`, `red`,
// `line spacing 1.5`, `indent 0.5 in`. Read as they stand, some are refused as styles the document has not, and some
// set a typeface, as `space after 12 pt` one called "space after". A name of a style of the document is that style.
import { colourNamed, holdsRuleWidth, OFFICE_FACES, runTogether } from "@agentic-office/contracts/marks";
import { HIGHLIGHTS } from "@agentic-office/types";
import { isLook, leadWords, lookSaid, THIN } from "./lead.ts";

const N = String.raw`(\d*\.?\d+)`;
const UNIT = String.raw`(pt|points?|in|inch|inches|"|”|cm|mm)`;
const LENGTH = `${N} ?${UNIT}`;
const POINTS: Readonly<Record<string, number>> = { p: 1, i: 72, '"': 72, "”": 72, c: 72 / 2.54, m: 72 / 25.4 };
/** A length in points as the folder writes one, to the twentieth a file holds. */
const pt = (n = "", unit = "pt"): string => `${Number((Math.round(Number(n) * (POINTS[unit[0]?.toLowerCase() ?? "p"] ?? 1) * 20) / 20).toFixed(2))} pt`;
const SIDE = { before: "before", above: "before", after: "after", below: "after", under: "after" } as const;
const sideOf = (w = ""): string => SIDE[w.toLowerCase() as keyof typeof SIDE] ?? "after";
const LINES: Readonly<Record<string, string>> = { single: "1", "one and a half": "1.5", double: "2", triple: "3" };

const STOP = new RegExp(`^${LENGTH}(?: (left|cent(?:er|re)(?:ed)?|right|decimal))?(?: (?:with )?(dotted|dashed|underlined?)(?: leaders?)?)?$`, "iu");
/** Tab stops as the folder writes them, `tabs 216 pt, 432 pt right dotted`; null where a part is none. */
function stopsTyped(list: string, side = ""): string | null {
  const stops = list.split(/,\s*| and /u).map((x) => {
    const [, n, unit, own = side, leader] = STOP.exec(x) ?? [];
    const at = own.toLowerCase().replace(/^cent.*/u, "center").replace("left", "");
    return n === undefined ? null : [pt(n, unit), at, leader?.toLowerCase().replace(/^underline$/u, "underlined") ?? ""].filter((w) => w !== "").join(" ");
  });
  return stops.includes(null) ? null : `tabs ${stops.join(", ")}`;
}

type Form = readonly [RegExp, string | ((m: RegExpExecArray) => string | null)];
const like = (form: string): RegExp => new RegExp(`^(?:${form})$`, "iu");
const FORMS: readonly Form[] = [
  [like("(?:text )?(?:align(?:ed|ment)?:? )?cent(?:er|re)(?:ed|d)?(?:[- ]align(?:ed)?| text)?"), "centered"],
  [like("(?:text )?(?:align(?:ed|ment)?:? )?(left|right)(?:[- ]align(?:ed|ment)?)?"), (m) => `${m[1]?.toLowerCase() ?? ""}-aligned`],
  [like("(?:text )?(?:align(?:ed|ment)?:? )?(?:full(?:y)? )?justif(?:y|ied)(?: text)?"), "justified"],
  [like(`(?:paragraph )?(?:space|spacing|gap|margin)[- ](before|after|above|below|under):? ${N} ?${UNIT}?`), (m) => `${pt(m[2], m[3])} ${sideOf(m[1])}`],
  [like(`${N} ?${UNIT}? (?:of )?(?:space|spacing|gap) (before|after|above|below|under)`), (m) => `${pt(m[1], m[2])} ${sideOf(m[3])}`],
  [like(`(before|after|above|below):? ${LENGTH}`), (m) => `${pt(m[2], m[3])} ${sideOf(m[1])}`],
  [like(`${LENGTH} (before|after|above|below)`), (m) => `${pt(m[1], m[2])} ${sideOf(m[3])}`],
  [like("no (?:space|spacing|gap)(?: (before|after|above|below|under))?"), (m) => (m[1] === undefined ? "0 pt before · 0 pt after" : `0 pt ${sideOf(m[1])}`)],
  [like("(?:(left|center|centre|right|decimal)[- ])?tabs?(?:[- ]?stops?)?(?: at)?:? (.+)"), (m) => stopsTyped(m[2] ?? "", m[1])],
  [like("line[- ](?:spacing|height):? ([1-4](?:\\.\\d+)?)(?: ?lines?| ?x)?"), (m) => `line ${m[1] ?? ""}`],
  [like("([1-4](?:\\.\\d+)?)(?: ?x)? (?:line[- ])?spac(?:ing|ed)"), (m) => `line ${m[1] ?? ""}`],
  [like("(single|one and a half|double|triple)[- ](?:line[- ])?spac(?:ing|ed)"), (m) => `line ${LINES[m[1]?.toLowerCase() ?? ""] ?? "1"}`],
  [like(`(?:left[- ])?(?:indent(?:ed|ation)?)(?: left| by)?:? ${LENGTH}(?: from the left)?`), (m) => `indent ${pt(m[1], m[2])}`],
  [like(`(?:right[- ]indent(?:ed|ation)?|indent(?:ed)? right):? ${LENGTH}`), (m) => `right indent ${pt(m[1], m[2])}`],
  [like(`(?:hanging(?:[- ]indent)?|indent hanging):? ${LENGTH}`), (m) => `hanging ${pt(m[1], m[2])}`],
  [like(`(?:first[- ]line(?:[- ]indent)?|indent first[- ]line):? ${LENGTH}`), (m) => `first line ${pt(m[1], m[2])}`],
  [like(`(?:(?:font|text)[- ])?size:? ${N} ?(?:pt|points?)?|${N} ?(?:pt|points?)(?: font| text)?`), (m) => `${m[1] ?? m[2] ?? ""} pt`],
  [like("(?:(?:font|text|ink) )?(?:colou?r(?:ed)?:? )?#?(?=[0-9a-f]*\\d)([0-9a-f]{6})(?: (?:font|text))?"), (m) => `colour ${m[1]?.toUpperCase() ?? ""}`],
  [like("highlight(?:ed|ing)?:?(?: in)?(?: (\\w+(?: \\w+)?))?"), (m) => marker(m[1] ?? "yellow")],
  [like("(\\w+(?: \\w+)?) highlight(?:ed|ing)?"), (m) => marker(m[1] ?? "")],
  [like("(?:shad(?:ed|ing|e)|background|fill|bg)(?: colou?r)?:?(?: in| with)? (#?[0-9a-f]{6}|[a-z]+(?: [a-z]+)?)"), (m) => inked("shaded", m[1] ?? "")],
  [like("(?:(?:font|text|ink) )?(?:colou?r(?:ed)?:? )?([a-z]+(?: [a-z]+)?)(?: (?:font|text|ink))?"), (m) => inked("colour", m[1] ?? "")],
  [like("(?:font|typeface)(?: name| family)?:? (.+?),? (\\d+(?:\\.\\d+)?)(?: ?pt| points?)?"), (m) => `${m[1] ?? ""} ${m[2] ?? ""} pt`],
  [like("(?:font|typeface)(?: name| family)?: (.+)"), (m) => `font ${m[1] ?? ""}`],
  [like(`(${OFFICE_FACES})(?: (\\d+(?:\\.\\d+)?)(?: ?pt| points?)?)?`), (m) => (m[2] === undefined ? `font ${m[1] ?? ""}` : `${m[1] ?? ""} ${m[2]} pt`)],
  [like("bold(?:ed)?|strong"), "bold"],
  [like("italics?|italici[sz]ed|emphasis|emphasi[sz]ed"), "italic"],
  [like("underlined?"), "underlined"],
  [like("keep(?: it| this)?(?: paragraph)? with (?:the )?next(?: paragraph| line)?"), "keep with next"],
  [like("keep(?: the)?(?: lines)? together"), "keep lines together"],
  [like("(?:start(?:s)? (?:on )?a )?new page(?: before)?|page[- ]break(?:[- ]before)?|break before"), "page break before"],
  [like("(?:border[- ](?:bottom|below|under)|bottom[- ]border|(?:rule|line) (?:below|under))"), "bottom rule"],
  [like("(?:border[- ](?:top|above)|top[- ]border|(?:rule|line) above)"), "top rule"],
  [like("box|border(?:ed)?(?: all)?(?: a?round)?|full border"), "boxed"],
  [like("(?:style:? )?h(?:ead(?:ing|er))? ?([1-9])"), (m) => `Heading ${m[1] ?? ""}`],
  [like("(?:style:? )?(title|subtitle|caption|quote)"), (m) => `${m[1]?.[0]?.toUpperCase() ?? ""}${m[1]?.slice(1).toLowerCase() ?? ""}`],
  [like("bullet(?:s|ed)?(?: list| item| point)?"), "List Bullet"],
  [like("number(?:s|ed|ing)(?: list| item)?|number(?: list| item)"), "List Number"],
  [like("style:? (\\S.*)"), (m) => m[1] ?? null],
];

function inked(part: string, name: string): string | null {
  const hex = /^#?([0-9a-f]{6})$/iu.exec(name)?.[1] ?? colourNamed(name);
  return hex === undefined ? null : `${part} ${hex.toUpperCase()}`;
}
function marker(name: string): string | null {
  const said = name.replace(/\s/gu, "").toLowerCase().replace("grey", "gray");
  const known = HIGHLIGHTS.find((h) => h.toLowerCase() === said);
  return known === undefined ? null : `highlight ${known}`;
}

/** One word with a capital may be the text's own, `[Red] Late` of a list of risks, but for those that name nothing else. */
const NAMES = new RegExp(`^(?!(?:Cent(?:er|re)|Justif|Bold|Itali|Underlin|H(?:eading)?\\d|(?:${OFFICE_FACES})$))[A-Z]\\p{L}*$`, "u");

/** The folder's word for one typed another way; null for a word that is the folder's own or none it knows. */
function wordTyped(word: string): string | null {
  for (const [form, said] of NAMES.test(word) ? [] : FORMS) {
    const m = form.exec(word);
    const shown = m === null ? null : typeof said === "string" ? said : said(m);
    if (shown !== null) return shown === word ? null : shown;
  }
  return null;
}

/** The words with a rule's or a box's width beside it, `boxed, 1 pt`: no words of a line are that small. */
const widthsBeside = (words: string): string =>
  words
    .split(", ")
    .reduce((all, w) => (THIN.test(w) && holdsRuleWidth(`${all} ${w}`) ? `${all} ${w}` : `${all}, ${w}`));

/** Whether every word of a [ ] is one of a look, as the folder writes them. */
export const allLooks = (words: string): boolean => leadWords(words).every(isLook);

/**
 * The words of a [ ] as the folder writes them, where some are typed another way; null where none is. `isStyle`: whether
 * a word is the name of a style of the document.
 */
export function lookTyped(words: string, isStyle: (name: string) => boolean): string | null {
  const known = (w: string): readonly string[] | null => {
    if (isStyle(w)) return [w];
    if (THIN.test(w)) return null;
    const said = wordTyped(w);
    return said === null ? lookSaid(w) : [said];
  };
  const out = words.split(" · ").flatMap((part) => {
    const w = widthsBeside(part.trim());
    if (isStyle(w)) return [w];
    const one = wordTyped(w);
    if (one !== null) return [one];
    if (holdsRuleWidth(w)) return [w];
    const parts = w.split(/,\s*/u);
    const listed = parts.map(known);
    // `space before 6 pt, space after 6 pt` alone reads as a typeface and its size, so its parts go first.
    if (isLook(w) && !(parts.length > 1 && listed.every((x) => x !== null) && parts.some((x) => wordTyped(x) !== null))) return [w];
    const read = listed.length === 1 ? runTogether(w, known) : listed.every((x) => x !== null) ? listed.flat() : null;
    // Words the folder's own reader parts alike stand as they are typed.
    return read === null || read.join(" · ") === leadWords(w).join(" · ") ? [w] : read;
  });
  const said = out.join(" · ");
  return said === words ? null : said;
}
