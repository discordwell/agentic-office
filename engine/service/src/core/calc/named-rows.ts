// ROW or COLUMN of cells a text names, as in LARGE(B2:B9,ROW(INDIRECT("1:3"))), which gives 1, 2 and 3 to a function that
// takes several. IronCalc 0.9.1 gives the first alone, so the sum of the three largest was the largest. A text written out
// is handed to it as the cells it names, "1:"&B2 as the numbers from 1; any other put together leaves the value to Excel.
import { functionName, type FormulaNode } from "../formula/index.ts";
import { namesLines } from "./lift-engine.ts";
import type { Rewriting, Rule } from "./rewriting.ts";
import { inner, literalValue } from "./sources.ts";

const CELL = String.raw`\$?[A-Z]{1,3}\$?\d{1,7}`;
const LINES = String.raw`\$?\d{1,7}:\$?\d{1,7}|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|${CELL}:${CELL}`;
const NAMED = new RegExp(String.raw`\b(ROW|COLUMN)\s*\(\s*INDIRECT\s*\(\s*"(${LINES})"\s*\)\s*\)`, "giu");

/** The formula with the cells of each such text in its place, each with a $ as a text's cells stay where they are. */
export const withoutNamedRows = (stored: string): string =>
  stored.replace(NAMED, (_, fn: string, cells: string) => `${fn}(${cells})`);

/** The rows from 1 that ROW(INDIRECT("1:"&B2)) numbers, by how many they are; null for any other text put together. */
function counted(n: FormulaNode | null | undefined, r: Rewriting): string | null {
  const call = n == null ? null : inner(n);
  const of = call?.kind === "call" && call.args[0] != null ? inner(call.args[0]) : null;
  if (of?.kind !== "binary" || of.op !== "&") return null;
  const first = literalValue(of.left, r.t);
  return first?.kind === "text" && /^\$?1:\$?$/u.test(first.s) ? r.text(of.right) : null;
}

/** ROW or COLUMN of the cells a text put together names; null where its argument is anything else. */
export const ofNamedRows: Rule = (call, r) => {
  if (!namesLines(call.args[0], r.t)) return null;
  const rows = functionName(call.name) === "ROW" ? counted(call.args[0], r) : null;
  if (rows !== null) return `_xlfn.SEQUENCE(${rows})`;
  return r.refuse(`${functionName(call.name)} of the cells a text put together names, of which IronCalc takes the first: name them, as ROW($1:$3)`);
};
