// What the folder says of lists that stand side by side in one block's rows. A row line holds its whole sheet row, so a
// row put in or deleted moves the cells of each, and the longer list's rows go on under the shorter one's last.
import type { SideList } from "../../core/regions/index.ts";
import { columnLetters } from "@agentic-office/types";

const columns = (l: SideList): string => (l.left === l.right ? columnLetters(l.left) : `${columnLetters(l.left)} to ${columnLetters(l.right)}`);
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The line under the heading of a block that ends on row `bottom` that says which lists it holds; none for one. */
export function listsSaid(lists: readonly SideList[], bottom: number): string[] {
  const [, ...beside] = lists;
  const [first] = beside;
  if (first === undefined) return [];
  const one = beside.length === 1;
  const past = one ? `the empty column ${columnLetters(first.left - 1)}` : "an empty column each";
  const own = `${listed(beside.map(columns))}, past ${past}, ${one && first.left === first.right ? "is a list of its" : `are ${one ? "a list" : "lists"} of their`} own: a row put in or deleted moves ${one ? "its" : "their"} cells too, and a sort is of the list whose column it names`;
  const ends = lists
    .filter((l) => l.last < bottom && !l.totalled)
    .map((l) => `; ${columns(l)} ${l.left === l.right ? "ends" : "end"} on row ${l.last}, so their next row is written on row ${l.last + 1}'s line`);
  return [`# ${own}${ends.join("")}`];
}

/**
 * The list a row put in under row `after` with cells in `cols` would leave a gap in, as the rows between its last and
 * the new one hold only the list beside it; undefined where it leaves none.
 */
export function gapIn(lists: readonly SideList[], after: number, cols: readonly number[]): SideList | undefined {
  const own = lists.filter((l) => cols.some((col) => l.left <= col && col <= l.right));
  return own.every((l) => l.last < after && !l.totalled) ? own[0] : undefined;
}

/** "F to G", the columns of the lists beside `own`. */
export const besideIt = (lists: readonly SideList[], own: SideList): string =>
  listed(lists.filter((l) => l !== own).map(columns));
