// Printing tokens back to text. A rewrite prints a reference it moved from its fields and keeps every other byte.
// printTokens prints every reference from its fields, so a print equal to the source proves the fields lost nothing.
import { columnLetters } from "@agentic-office/types";
import type { CellText, Corner, Prefix, Target, Token, Tokens } from "./syntax.ts";

export type RefToken = Extract<Token, { readonly kind: "ref" }>;

export function prefixText(p: Prefix): string {
  const inner = `${p.book ?? ""}${p.first ?? ""}${p.last === null ? "" : `:${p.last}`}`;
  return p.quoted ? `'${inner.replaceAll("'", "''")}'!` : `${inner}!`;
}

export function rowText(c: Corner): string {
  return `${c.abs ? "$" : ""}${c.n}`;
}

export function colText(c: Corner): string {
  return `${c.abs ? "$" : ""}${columnLetters(c.n)}`;
}

function cellText(c: CellText): string {
  return `${colText(c.col)}${rowText(c.row)}`;
}

export function targetText(t: Target): string {
  switch (t.kind) {
    case "cell":
      return cellText(t.a);
    case "area":
      return `${cellText(t.a)}:${cellText(t.b)}`;
    case "rows":
      return `${rowText(t.a)}:${rowText(t.b)}`;
    case "cols":
      return `${colText(t.a)}:${colText(t.b)}`;
    case "name":
      return t.name;
    case "error":
      return t.raw;
    case "structured":
      return `${t.table}${t.body}`;
  }
}

export function refText(prefix: Prefix | null, target: Target): string {
  return `${prefix === null ? "" : prefixText(prefix)}${targetText(target)}`;
}

/**
 * The formula with each reference printed by `print`. A reference `print` gives null for, and every other token,
 * keeps its source characters, so a rewrite changes no byte of what it did not move.
 */
export function printWith(
  tokens: Tokens,
  print: (t: RefToken, index: number) => string | null,
): string {
  let out = "";
  tokens.list.forEach((t, i) => {
    out += (t.kind === "ref" ? print(t, i) : null) ?? tokens.text.slice(t.start, t.end);
  });
  return out;
}

/** The formula with every reference printed from its fields: the source again, when the fields lost nothing. */
export function printTokens(tokens: Tokens): string {
  return printWith(tokens, (t) => refText(t.prefix, t.target));
}
