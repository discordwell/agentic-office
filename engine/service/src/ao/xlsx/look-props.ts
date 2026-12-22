// A format.md look line's words as the props of a sheet.format target: a word of a look sets its prop or takes it
// off, and a shown word that says its whole value, a size or an indent, is set as its line states it where no cell has
// it for a save to copy. A border's words come to its lines by side (borders.ts), a number format's code to one Excel
// reads (number-code.ts).
import type { FormatTargetInput } from "@agentic-office/contracts";
import { BORDER_FORM } from "./borders.ts";
import { PLAIN } from "./looks.ts";
import { numberCode } from "./number-code.ts";
import { kindOf } from "./shown.ts";

export type Props = { -readonly [K in keyof FormatTargetInput]?: FormatTargetInput[K] };

const HEX = /^[0-9A-Fa-f]{6}$/u;

/** The kinds of shown word that say their whole value, so a save writes one no cell has to copy. */
export const AS_WRITTEN: readonly string[] = ["size", "indent", "border", "underlined", "struck", "font"];

/** Every word a look line takes, as a refusal lists them. */
const WORDS =
  "number, bold, italic, underlined, struck through, color, fill, align, vertical, rotate, wrap, size, font, indent, border, top border, bottom border, plain, like, table";

const noIndent = (word: string): string =>
  `"${word}" is no indent Excel takes: an indent is a whole number of steps, as \`indent 2\``;
const noSize = (word: string): string =>
  `"${word}" is no size Excel takes: a size is from 1 to 409, as \`size 14\``;

/** A look with a test after it, as a rule is worded: "fill FFEE00 when B2>4", its words in quotes aside. */
const TESTED = /\swhen\s/iu;
const asRule = (word: string): string =>
  `"${word}" is a look by a test, which is a rule on a line of its own, with the cells it is for: write it as \`conditional B2:B9: ${word}\``;

/** `table` alone, or `table <name> [<style>]`. */
const tableOf = (rest: readonly string[]): NonNullable<Props["table"]> =>
  rest.join(" ") === ""
    ? true
    : { name: rest[0] ?? "", ...(rest[1] === undefined ? {} : { style: rest[1] }) };

/** A word's prop as set, or as taken off; a string says why the word sets none. Shown words are the caller's. */
export function propOf(word: string, on: boolean, props: Props): string | null {
  const [head = "", ...rest] = word.split(" ");
  const value = rest.join(" ");
  if (on && TESTED.test(word.replace(/"[^"]*"/gu, ""))) return asRule(word);
  if (word === PLAIN && on) {
    props.numberFormat ??= "General";
    for (const k of ["bold", "italic", "wrap"] as const) props[k] ??= false;
    for (const k of ["color", "fill"] as const) props[k] ??= null;
  } else if (word === PLAIN) return null;
  else if (word === "bold" || word === "italic" || word === "wrap") props[word] = on;
  else if (head === "number") {
    const made = on ? numberCode(value) : { code: "General" };
    if ("why" in made) return made.why;
    props.numberFormat = made.code;
  } else if (head === "vertical") {
    if (on && !/^(?:top|center|bottom)$/u.test(value)) return `"${word}" is no place in a row: write vertical top, center or bottom`;
    props.vertical = on ? (value as "top" | "center" | "bottom") : "bottom";
  }
  else if (head === "rotate") {
    if (on && !(/^-?\d+$/u.test(value) && Math.abs(Number(value)) <= 90)) return `"${word}" is no turn Excel gives a text: write rotate 90 for up, rotate -90 for down, or the degrees between`;
    props.rotate = on ? Number(value) : 0;
  } else if (head === "color" || head === "fill") {
    if (on && !HEX.test(value)) return `"${word}" needs a colour as six hex digits, ${head} RRGGBB`;
    props[head] = on ? value.toUpperCase() : null;
  } else if (head === "align") {
    if (!on)
      return "an alignment is changed to another (align left, center or right), not taken off";
    props.align = value as "left" | "center" | "right";
  } else if (head === "like" && on) props.like = value;
  else if (head === "table" && on) props.table = tableOf(rest);
  else if (head === "table")
    return `a save makes a table but neither removes nor moves one: write \`${word}\` back on its line`;
  else if (head === "indent") return noIndent(word);
  else if (head === "size") return noSize(word);
  else if (/\bborders?\b/iu.test(word)) return `"${word}" is no border a save draws: ${BORDER_FORM}`;
  else return `"${word}" is no word of a look: ${WORDS}`;
  return null;
}

/**
 * A size, an indent, a font or a line under or through that no cell has, set as its line states it; a string says why it sets none. `words`:
 * the line's, as an indent is from the side they align to.
 */
export function madeProp(word: string, words: readonly string[], props: Props): string | null {
  const n = Number(word.split(" ")[1]);
  if (kindOf(word) === "indent") {
    if (words.includes("align center"))
      return `"${word}" is from a side: write it with align left or align right, not align center`;
    if (!Number.isInteger(n) || n < 0 || n > 250) return noIndent(word);
    props.indent = n;
  } else if (kindOf(word) === "underlined") props.underline = true;
  else if (kindOf(word) === "struck") props.strike = true;
  else if (kindOf(word) === "font") {
    const face = word.slice("font ".length).trim();
    if (face.length > 31) return `"${word}" is longer than a font's name may be, 31 characters`;
    props.font = face;
  } else if (n >= 1 && n <= 409) props.size = n;
  else return noSize(word);
  return null;
}
