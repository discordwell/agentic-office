// Words typed as a new piece line's last clause, `… · words 7F7F7F on FFFFFF · Dogs`, with no colon before them. They
// read as a fact, and no piece has it, so the line is refused before anything is written, with the line to write.
import type { PieceHead } from "@agentic-office/service/ao/deck";
import { boxText } from "./refits.ts";

/** Every fact a folder shows on a piece's line or a save takes there, by how it starts. */
export const FACT: RegExp =
  /^(?:fits\b|(?:may need|needs) \d|autofit off$|shrinks text to fit\b|text (?:\d|under \d+ pt$|in its own fill colour$)|inset [lrtb\d]|languages? [a-z]{2,3}\b|fonts? |letter spacing |line spacing cut |\d+(?:\.\d+)? pt under |widths \d|cell (?:fills|text) |fill \S+$|words (?:drawn|over|under) |words .+ on |drawn |draws nothing\b|rows \d|table style |no table style$|no header\b|kept as is\b|builds |animated$|cropped to |linked, not embedded$|vertical text$|WordArt$|turned -?\d|hidden$|read only$|wholly off the slide\b)/u;

/** The words a line with no `: ` ends with, and the end of the line that gives them after one; null for a line whose last clause is a fact. */
export function lastWords(
  p: Pick<PieceHead, "label" | "box" | "facts" | "text">,
): { readonly words: string; readonly written: string } | null {
  if (p.text !== null) return null;
  const last = p.facts.findLastIndex((f) => FACT.test(f));
  const words = p.facts.slice(last + 1).join(" · ");
  if (words === "") return null;
  const before = p.facts[last] ?? (p.box === null ? null : boxText(p.box));
  return { words, written: `${before === null ? p.label : `… · ${before}`}: ${words}` };
}

/** Why a line that ends with words and no colon is not written; null where it does not. */
export function noColon(p: Pick<PieceHead, "label" | "box" | "facts" | "text">): string | null {
  const l = lastWords(p);
  return l === null
    ? null
    : `\`${l.words}\` is no fact of a piece: a piece's words go after a colon, as \`${l.written}\``;
}
