// Whether one hand wrote words in something, new ones and not only fewer. Such words stand where the other hand took out
// what they are in, whoever is preferred.
import type { CommentDiff } from "../deck-compare/comments.ts";
import { wordsIn, type PieceAt } from "../deck-compare/pair-pieces.ts";
import type { PieceDiff } from "../deck-compare/pieces.ts";
import type { SlideDiff } from "../deck-compare/slides.ts";
import type { BodyDiff, ParaPair } from "../deck-compare/text.ts";

export const wroteInLine = (k: ParaPair): boolean => k.regions.some((r) => r.text.trim() !== "");
const wordsOf = (text: string): string[] => text.split(/[\s↵]+/u).filter((w) => w !== "");
const lettersOf = (text: string): string => text.replace(/[^\p{L}\p{N}]+/gu, "");
/** Whether a line cut in pieces, or gone into others, has words there that it had not. */
export function wroteInPieces(whole: readonly string[], pieces: readonly string[]): boolean {
  if (lettersOf(whole.join("")) === lettersOf(pieces.join(""))) return false;
  const had = whole.flatMap(wordsOf);
  return pieces.flatMap(wordsOf).some((w) => {
    const at = had.indexOf(w);
    if (at >= 0) had.splice(at, 1);
    return at < 0;
  });
}
export const wroteInBody = (d: BodyDiff): boolean => d.added.length > 0 || d.pairs.some(wroteInLine);
export const hasWords = (p: PieceAt): boolean => wordsIn(p.piece).trim() !== "";

export const wroteInPiece = ({ body, table, alt, chart, diagram, b }: PieceDiff): boolean =>
  (body !== null && wroteInBody(body)) ||
  (table !== null && (table.rows.added.length + table.cols.added.length > 0 || table.cells.some((c) => wroteInBody(c.body)))) ||
  (alt && (b.piece.alt ?? "") !== "") ||
  (chart?.figures.length ?? 0) > 0 ||
  diagram !== null;

/** The words of the comments that one hand put in. */
export const newRemarks = (some: readonly CommentDiff[]): string[] => some.flatMap(({ a, b }) => (a === null && b !== null && b.text.trim() !== "" ? [b.text] : []));

export const wroteOnSlide = ({ sheet, notes }: SlideDiff): boolean =>
  sheet.pieces.some(wroteInPiece) || sheet.added.some(hasWords) || notes === "added" || (notes !== null && typeof notes !== "string" && wroteInBody(notes));
