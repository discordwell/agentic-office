// A word of a look as it is typed another way, made the word format.md shows: `strikethrough`, `vertical middle`,
// `font size 14`, `background yellow`, `0.0%`, and one that says several, `Georgia 12` or `bold, centered`. A border's
// are borders.ts's.
import { borderTyped } from "./borders.ts";

/** The colours the colour button of Excel and Word names. */
const COLOURS: Readonly<Record<string, string>> = {
  black: "000000",
  white: "FFFFFF",
  "dark red": "C00000",
  red: "FF0000",
  orange: "FFC000",
  yellow: "FFFF00",
  "light green": "92D050",
  green: "00B050",
  "light blue": "00B0F0",
  blue: "0070C0",
  "dark blue": "002060",
  navy: "002060",
  purple: "7030A0",
  "light gray": "D9D9D9",
  gray: "808080",
  "dark gray": "404040",
};
const colourOf = (name: string): string | undefined => COLOURS[name.toLowerCase().replace("grey", "gray")];

const UPRIGHT = String.raw`(?:v(?:ertical(?:ly)?|align)(?: align(?:ed|ment)?)?:?)`;
const like = (form: string): RegExp => new RegExp(`^(?:${form})$`, "iu");
/** The parts of a date's code, and the text of a number's: `dd/mm/yyyy`, `$#,##0.00`, `0.0%`. */
const DATE_CODE = String.raw`(?:d{1,4}|m{1,4}|y{2,4})(?:[-/., ]+(?:d{1,4}|m{1,4}|y{2,4}))+`;
const NUMBER_CODE = String.raw`(?=[^A-Za-z]*(?:#|0[.%]|0$))(?!\d*[1-9])[#0?,.%$£€¥()_;\- ]+`;

type Form = readonly [RegExp, string | ((m: RegExpExecArray) => string)];
const SAME: readonly Form[] = [
  [like("underlined?"), "underlined"],
  [like("(?:strike|struck)[ -]?through"), "struck through"],
  [like(`(?:${UPRIGHT}|align(?:ed)?) top|top[ -]aligned`), "vertical top"],
  [like(`${UPRIGHT} (?:middle|cent(?:er|re)(?:ed|d)?)|align(?:ed)? middle|middle[ -]aligned`), "vertical center"],
  [like(`(?:${UPRIGHT}|align(?:ed)?) bottom|bottom[ -]aligned`), "vertical bottom"],
  [like(String.raw`(?:text )?(?:rotat(?:e|ed|ion)|turn(?:ed)?)(?: text)?:? (-?\d+)(?: ?°| ?deg(?:rees)?)?`), (m) => `rotate ${m[1] ?? ""}`],
  [like("rotated? (?:text )?(up|down)(?:wards?)?"), (m) => (/up/iu.test(m[1] ?? "") ? "rotate 90" : "rotate -90")],
  [like("align(?:ed)? cent(?:er|re)(?:ed|d)?"), "align center"],
  [like("align(?:ed)? (left|right)"), (m) => `align ${m[1]?.toLowerCase() ?? ""}`],
  [like("(left|right)[ -]aligned"), (m) => `align ${m[1]?.toLowerCase() ?? ""}`],
  [like(String.raw`(?:font[ -])?size:? (\d+(?:\.\d+)?)(?: ?pt| points?)?`), (m) => `size ${m[1] ?? ""}`],
  [like("(?:background|bg|fill|shading)(?: colou?r)?:? #?([0-9a-f]{6})"), (m) => `fill ${m[1] ?? ""}`],
  [like("(?:text |font )?colou?r:? #?([0-9a-f]{6})"), (m) => `color ${m[1] ?? ""}`],
  [like("wrap text|text wrap"), "wrap"],
  [like("(?:not|without) (bold|italic|underlined?|wrap|border)"), (m) => `no ${m[1] ?? ""}`],
  [like("(fill|color|size|font|border|borders|indent|wrap)(?: colou?r)?:? none"), (m) => `no ${m[1] ?? ""}`],
];
/** Those that may as well be what cells say, `Center` or `0%`: a look in format.md alone. */
const LOOSE: readonly Form[] = [
  [like("strike|striked|struck"), "struck through"],
  [like("cent(?:er|re)(?:ed|d)?"), "align center"],
  [like("wrapped"), "wrap"],
  [like("italics"), "italic"],
  [like("normal|default"), "plain"],
  [like(String.raw`(\d+(?:\.\d+)?) ?pt`), (m) => `size ${m[1] ?? ""}`],
  [like("(percent|percentage|currency|money|accounting|date|time|text)(?: format)?"), (m) => `number ${m[1] ?? ""}`],
  [like("(?:currency|money|in):? ([$£€¥])|([$£€¥]) currency"), (m) => `number ${m[1] ?? m[2] ?? ""}#,##0.00`],
  [like("comma style"), "number #,##0.00"],
  [like("thousands separators?|commas?"), "number #,##0"],
  [like(String.raw`(?:number )?(\d) decimals?(?: places?)?`), (m) => `number ${(0).toFixed(Number(m[1]))}`],
  [like(`(?:date|time|number|currency|percent)(?: format)?:? (${DATE_CODE}|${NUMBER_CODE})`), (m) => `number ${m[1] ?? ""}`],
  [like(`${DATE_CODE}|${NUMBER_CODE}`), (m) => `number ${m[0]}`],
];

const INKED = /^(background|bg|fill|shading|text|font|(?:text |font )?colou?r)(?: colou?r)?:? ([a-z]+(?: [a-z]+)?)$/iu;
/** `white text` and `yellow background`, the colour first. */
const COLOURED = /^([a-z]+(?: [a-z]+)?) (text|font|background|bg|fill|shading)$/iu;
const inkOf = (part: string, name: string): string[] | null => {
  const colour = colourOf(name);
  return colour === undefined ? null : [`${/^(?:text|font)|colou?r$/iu.test(part) ? "color" : "fill"} ${colour}`];
};
/** `font Georgia 12`: a face and a size; or a face Office has, alone. */
const FACE = /^(?:font|typeface):? (\D[^·]*?)(?:,? (\d+(?:\.\d+)?)(?: ?pt)?)?$/iu;
const OFFICE =
  /^(Aptos|Arial|Calibri|Cambria|Consolas|Courier New|Garamond|Georgia|Helvetica|Segoe UI|Tahoma|Times New Roman|Trebuchet MS|Verdana)(?:,? (\d+(?:\.\d+)?)(?: ?pt)?)?$/iu;
const faced = (m: RegExpExecArray): string[] => [`font ${m[1] ?? ""}`, ...(m[2] === undefined ? [] : [`size ${m[2]}`])];
/** The words of format.md that stand as they are typed. */
const SHOWN =
  /^(?:bold|italic|underlined|struck through|wrap|plain|rotate -?\d+|align (?:left|center|right)|(?:color|fill) [0-9a-f]{6}|(?:size|indent) \d+(?:\.\d+)?|no \w+(?: \w+)?|.*\bborders?\b.*)$/iu;

const read = (forms: readonly Form[], word: string): string[] | null => {
  for (const [form, shown] of forms) {
    const m = form.exec(word);
    if (m !== null) return [typeof shown === "string" ? shown : shown(m)];
  }
  return null;
};

/** One word that is of a look and nothing else, typed another way, as the words it says; null where no form is its. */
function oneTyped(word: string): string[] | null {
  // `font red` is a colour: no face is called so.
  const inked = INKED.exec(word);
  const ink = inkOf(inked?.[1] ?? "", inked?.[2] ?? "");
  if (ink !== null) return ink;
  const face = FACE.exec(word);
  if (face !== null && !/^(?:size|colou?r)\b/iu.test(face[1] ?? "")) return faced(face);
  return read(SAME, word);
}

const looseTyped = (word: string): string[] | null => {
  const [face, coloured] = [OFFICE.exec(word), COLOURED.exec(word)];
  const one = oneTyped(word) ?? inkOf(coloured?.[2] ?? "", coloured?.[1] ?? "");
  return one ?? (face === null ? read(LOOSE, word) : faced(face));
};

/** Whether a word is one of a look and of nothing else, as the folder writes it or typed another way; a border's aside. */
export const isPlainLook = (word: string): boolean =>
  oneTyped(word) !== null || (SHOWN.test(word) && !/^no |\bborders?\b/iu.test(word));
/** Whether a word of format.md is one of a look, those that may as well be what cells say with them. */
export const isLook = (word: string): boolean => isPlainLook(word) || looseTyped(word) !== null;
/** Whether the words are a face Office has, with or without a size. */
export const isOfficeFace = (words: string): boolean => OFFICE.test(words);

/** The words a typed one says where a look may be meant or not; the word itself where it is none ao knows. */
export const plainlyTyped = (word: string): string[] => oneTyped(word) ?? borderTyped(word);

/** The words a typed one of format.md says; the word itself where it is one of the folder's or none ao knows. */
export function wordsTyped(word: string): string[] {
  const one = looseTyped(word);
  if (one !== null) return one;
  if (isPlainLook(word)) return [word.replace(/^[a-z ]+/iu, (w) => (/^(?:color|fill) /iu.test(w) ? w.slice(0, w.indexOf(" ")).toLowerCase() + w.slice(w.indexOf(" ")) : w.toLowerCase()))];
  const parts = word.split(/\s*[,;+&]\s+|\s+and\s+/iu);
  const all = parts.map((p) => looseTyped(p) ?? (SHOWN.test(p) ? borderTyped(p) : null));
  return parts.length > 1 && all.every((p) => p !== null) ? all.flat() : borderTyped(word);
}
