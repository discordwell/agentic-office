// Fill translation: a formula written for one cell, read as the same offsets from another. Relative parts move by
// the distance between the cells and parts with "$" stay. A part moved off the sheet becomes #REF!, as Excel's copy
// gives. Another workbook's reference moves too: only a structural edit leaves it alone.
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { ordered, moveTarget, type AxisRule } from "./move.ts";
import { printWith, refText } from "./print.ts";
import type { Target, Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";

export interface CellPos {
  readonly row: number;
  readonly col: number;
}
export interface Translated {
  readonly text: string;
  /** References that moved off the sheet and became #REF!. */
  readonly offGrid: number;
}

export const BROKEN: Target = { kind: "error", raw: "#REF!" };

function rule(from: CellPos, to: CellPos): AxisRule {
  return (axis, a, b) => {
    const d = axis === "row" ? to.row - from.row : to.col - from.col;
    const max = axis === "row" ? MAX_ROWS : MAX_COLS;
    if (d === 0 || (a.abs && b.abs)) return "same";
    const na = a.abs ? a : { n: a.n + d, abs: false };
    const nb = b.abs ? b : { n: b.n + d, abs: false };
    if (na.n < 1 || nb.n < 1 || na.n > max || nb.n > max) return null;
    return ordered(na, nb);
  };
}

export function translateTokens(tokens: Tokens, from: CellPos, to: CellPos): Translated {
  const move = rule(from, to);
  let offGrid = 0;
  const text = printWith(tokens, (t) => {
    const moved = moveTarget(t.target, move);
    if (moved === "same") return null;
    if (moved === null) offGrid++;
    return refText(t.prefix, moved ?? BROKEN);
  });
  return { text, offGrid };
}

/** `stored` written for `from`, as the formula for `to`; null when the tokenizer cannot read it. */
export function translateFormula(stored: string, from: CellPos, to: CellPos): Translated | null {
  const t = tokenizeFormula(stored);
  return t.ok ? translateTokens(t.tokens, from, to) : null;
}
