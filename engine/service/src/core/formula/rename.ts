// Sheet rename: every reference that names the sheet, the ends of a 3D reference and a broken Lines!#REF! among
// them, names the new one, quoted as it needs. Sheet names compare without case, as Excel's do. Another workbook's
// sheet of the same name is a different sheet.
import { quoteSheet } from "@agentic-office/types";
import { printWith, refText } from "./print.ts";
import type { Prefix, Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";

const same = (a: string | null, b: string): boolean =>
  a !== null && a.toLowerCase() === b.toLowerCase();
const needsQuotes = (name: string | null): boolean => name !== null && quoteSheet(name) !== name;

export function renameTokens(
  tokens: Tokens,
  from: string,
  to: string,
): { readonly text: string; readonly changed: boolean } {
  let changed = false;
  const text = printWith(tokens, (t) => {
    const p = t.prefix;
    if (p === null || p.book !== null || !(same(p.first, from) || same(p.last, from))) return null;
    changed = true;
    const first = same(p.first, from) ? to : p.first;
    const last = same(p.last, from) ? to : p.last;
    const prefix: Prefix = {
      book: null,
      first,
      last,
      quoted: needsQuotes(first) || needsQuotes(last),
    };
    return refText(prefix, t.target);
  });
  return { text, changed };
}

/** `stored` with the sheet `from` renamed `to`; null when the tokenizer cannot read it. */
export function renameSheet(
  stored: string,
  from: string,
  to: string,
): { readonly text: string; readonly changed: boolean } | null {
  const t = tokenizeFormula(stored);
  return t.ok ? renameTokens(t.tokens, from, to) : null;
}
