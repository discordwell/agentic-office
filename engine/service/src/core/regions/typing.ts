// The kind a cell has for typing a column. Statistical tables mark a suppressed or missing value with a symbol, and often
// store numbers as text, so for typing a mark counts as no value and a number's text as a number (inferred from published
// government tables).
import type { CellModel, StyleTable } from "../sml/model.ts";
import { kindOf, numericText, textOf, type CellKind } from "./grid.ts";

export type TypingKind = CellKind | "missing";

// Marks published government tables use, among them x and – (Canada), - and NIL (Queensland), n/a (CRTC).
const MISSING = /^(?:x|X|–|—|-|\.\.|\.\.\.|…|n\/a|N\/A|n\.a\.|NA|na|NIL|nil|np|nd|\*)$/u;
export function typingKind(c: CellModel, styles: StyleTable): TypingKind {
  const text = textOf(c);
  if (text === null) return kindOf(c, styles);
  return textKind(text);
}
/** A letter begins no number, and a mark has four characters at most: so much of most texts tells what they are. */
const LONGEST_MARK = 4;
const isLetter = (c: number): boolean => (c >= 0x41 && c <= 0x5a) || (c >= 0x61 && c <= 0x7a);

/** The kind of a text that is trimmed and not empty. */
export function textKind(text: string): TypingKind {
  if (text.length > LONGEST_MARK && isLetter(text.charCodeAt(0))) return "text";
  return MISSING.test(text) ? "missing" : numericText(text) ? "number" : "text";
}
