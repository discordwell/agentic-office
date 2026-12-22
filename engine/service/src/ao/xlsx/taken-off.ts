// The words of a look that a format.md line takes off its cells without stating them: `no size`, `no bold` and their
// like, each the words of one kind, and `plain`, which takes off every shown word of a kind the line does not state.
import { parseA1 } from "@agentic-office/types";
import { isBorder } from "./borders.ts";
import { byName, kindOf, type ShownLooks } from "./shown.ts";

/** What stands after `no`, by the kind of word it takes off. */
const NONE: { readonly [word: string]: string } = {
  size: "size",
  indent: "indent",
  align: "align",
  alignment: "align",
  font: "font",
  underline: "underlined",
  underlined: "underlined",
  strike: "struck",
  strikethrough: "struck",
  vertical: "vertical",
  rotate: "rotate",
  rotation: "rotate",
  "struck through": "struck",
  border: "border",
  borders: "border",
  bold: "bold",
  italic: "italic",
  wrap: "wrap",
  color: "color",
  colour: "color",
  fill: "fill",
  number: "number",
  "number format": "number",
};
/** The kinds a save takes off by the word alone, whatever the cells show. */
const BY_WORD: readonly string[] = ["border", "bold", "italic", "underlined", "struck", "wrap", "color", "fill", "number", "vertical", "rotate"];

/** A kind as the word a look line has for it. */
const wordOf = (kind: string): string => (kind === "struck" ? "struck through" : kind);

/** The kind of word `no size` takes off; null for a word that takes none off. */
export const noneOf = (word: string): string | null =>
  NONE[/^no (.+)$/iu.exec(word)?.[1]?.toLowerCase() ?? ""] ?? null;

const kindsOf = (none: readonly string[]): string[] => none.flatMap((w) => noneOf(w) ?? []);

/** `words` without those of the kinds the words `none` take off, a border's of one side too. */
export const without = (words: readonly string[], none: readonly string[]): string[] =>
  words.filter((w) => !kindsOf(none).some((k) => kindOf(w) === k || (k === "border" && isBorder(w))));

/** A look line as read, for what it takes off. */
interface Line {
  readonly sheet: string;
  readonly line: number;
  readonly range: string;
  readonly words: readonly string[];
  /** Its `no …` words. */
  readonly none: readonly string[];
}

/** Whether two ranges share a cell. */
function meet(one: string, other: string): boolean {
  const [a, b] = [parseA1(one), parseA1(other)];
  if (!a.ok || !b.ok) return false;
  const [x, y] = [a.range, b.range];
  return x.left <= y.right && y.left <= x.right && x.top <= y.bottom && y.top <= x.bottom;
}

/**
 * The words the line takes off beside those it was laid out with: of the kinds its `no …` words name and, where it is
 * new to say `plain`, of every kind it does not state, those its cells show and those an earlier line gives any of them.
 */
export function takenOff(r: Line, plain: boolean, reads: readonly Line[], shown: ShownLooks): string[] {
  if (!plain && r.none.length === 0) return [];
  const under = reads.filter((o) => o.sheet === r.sheet && o.line < r.line && meet(r.range, o.range));
  const words = [...shown.words(r.sheet, r.range), ...under.flatMap((o) => o.words)];
  const [stated, none] = [r.words.map(kindOf), kindsOf(r.none)];
  const all = plain ? words.filter((w) => byName(w) && !stated.includes(kindOf(w))) : [];
  const named = words.filter((w) => none.includes(kindOf(w)));
  return [...new Set([...all, ...named, ...none.filter((k) => BY_WORD.includes(k)).map(wordOf)])];
}
