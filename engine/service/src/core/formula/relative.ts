// The relative form: a formula in R1C1 notation as seen from its own cell, "=RC[-1]-RC[-2]". Formulas that read the
// same offsets have the same form, so it is the key of a formula group, whether Excel shared them or a person typed
// each one.
import { prefixText, targetText } from "./print.ts";
import type { Corner, Target, Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";
import type { CellPos } from "./translate.ts";

function part(letter: "R" | "C", c: Corner, from: number): string {
  if (c.abs) return `${letter}${c.n}`;
  const d = c.n - from;
  return d === 0 ? letter : `${letter}[${d}]`;
}

function lines(letter: "R" | "C", a: Corner, b: Corner, from: number): string {
  const x = part(letter, a, from);
  const y = part(letter, b, from);
  return x === y ? x : `${x}:${y}`;
}

function r1c1(t: Target, at: CellPos): string | null {
  switch (t.kind) {
    case "cell":
      return `${part("R", t.a.row, at.row)}${part("C", t.a.col, at.col)}`;
    case "area":
      return `${part("R", t.a.row, at.row)}${part("C", t.a.col, at.col)}:${part("R", t.b.row, at.row)}${part("C", t.b.col, at.col)}`;
    case "rows":
      return lines("R", t.a, t.b, at.row);
    case "cols":
      return lines("C", t.a, t.b, at.col);
    case "name":
    case "error":
    case "structured":
      return null;
  }
}

export function relativeTokens(tokens: Tokens, at: CellPos): string {
  let out = "=";
  for (const t of tokens.list) {
    if (t.kind !== "ref") out += tokens.text.slice(t.start, t.end);
    else
      out += `${t.prefix === null ? "" : prefixText(t.prefix)}${r1c1(t.target, at) ?? targetText(t.target)}`;
  }
  return out;
}

/** The relative form of `stored` in the cell `at`; null when the tokenizer cannot read it. */
export function relativeForm(stored: string, at: CellPos): string | null {
  const t = tokenizeFormula(stored);
  return t.ok ? relativeTokens(t.tokens, at) : null;
}
