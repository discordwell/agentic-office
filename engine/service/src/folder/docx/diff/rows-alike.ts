// The rows of a table typed again with a column more or less, or with a cell of most rows filled in or changed: no row's
// words are the same, but each still has the most of its cells, in their order.
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { Anchored } from "./base.ts";

/** A row's cells, each as its words. */
export const cellsOf = (line: Anchored): string[] =>
  line.kind === "row" ? line.cells.map((c) => c.map(tokensMatchText).join("\n").trim()) : [];

const filled = (cells: readonly string[]): string[] => cells.filter((c) => c !== "");

/** How many of `a`'s cells with words `b` has too, in their order. */
function shared(a: readonly string[], b: readonly string[]): number {
  let [from, n] = [0, 0];
  for (const c of filled(a)) {
    const k = b.indexOf(c, from);
    if (k < 0) continue;
    [from, n] = [k + 1, n + 1];
  }
  return n;
}

/** Whether two rows have half the cells with words of the one that has fewer in common, and one at least. */
export function rowsAlike(a: Anchored, b: Anchored): boolean {
  const [x, y] = [cellsOf(a), cellsOf(b)];
  const n = Math.max(shared(x, y), shared(y, x));
  return n > 0 && n * 2 >= Math.min(filled(x).length, filled(y).length);
}

/** The typed rows' places with those of the rows they are alike, both in order. */
export function alikeInOrder(typed: readonly Anchored[], had: readonly Anchored[]): Map<number, number> {
  const pairs = new Map<number, number>();
  let from = 0;
  typed.forEach((line, k) => {
    const j = had.findIndex((row, n) => n >= from && rowsAlike(line, row));
    if (j < 0) return;
    pairs.set(k, j);
    from = j + 1;
  });
  return pairs;
}
