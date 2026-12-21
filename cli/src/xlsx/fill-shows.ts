// What a fill's cells show once the save worked them out, in short, so a formula that marks nothing is seen at once:
// `all 6 show ""`, the count of each result when there are few, else the first cells' results in their order, each
// by its cell, and how many cells and other results there are after them.
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { shownText } from "@agentic-office/service/core/regions";
import { columnLetters, type Area } from "@agentic-office/types";

/** Results counted one by one up to this many; past it the first cells are quoted and the rest counted. */
const FEW = 3;
/** The most characters of a result quoted. */
const LONGEST = 30;

const quoted = (v: string): string =>
  `"${v.length > LONGEST ? `${v.slice(0, LONGEST - 1)}…` : v}"`;

/** A worked-out cell of a fill: its address and what it shows. */
interface Shown {
  readonly at: string;
  readonly v: string;
}

/**
 * ", and all 6 show """: what the cells of `area` on `sheet` show in the saved book, each a result the save worked
 * out; those left for Excel to work out are counted apart. "" when the sheet or every result is missing.
 */
export function fillShows(after: WorkbookModel, sheet: string, area: Area): string {
  const s = after.sheets.find((x) => x.name === sheet);
  if (s === undefined) return "";
  const counts = new Map<string, number>();
  const shown: Shown[] = [];
  let left = 0;
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const c = s.cells.get(row, col);
      if (c?.input.kind === "formula" && c.cached === null) left++;
      else {
        const v = c === undefined ? "" : shownText(c, after).shown;
        counts.set(v, (counts.get(v) ?? 0) + 1);
        shown.push({ at: `${columnLetters(col)}${row}`, v });
      }
    }
  if (shown.length === 0) return "";
  const results = [...counts].toSorted((a, b) => b[1] - a[1]);
  return `, and ${showsText(results, shown, left)}${left === 0 ? "" : `, ${left} left for Excel to work out`}`;
}

/**
 * "all 6 show """, "4 show "", 1 shows "Again"", "they show "6", "12" and "18"", or past three results the first cells
 * in their order, so none reads as the first: "H2 shows "$997", H3 "$822", H4 "$0" and 9 more cells show 7 other results".
 */
function showsText(results: readonly [string, number][], shown: readonly Shown[], left: number): string {
  const [one] = results;
  const worked = shown.length;
  if (results.length === 1 && one !== undefined)
    return `${worked === 1 ? "it shows" : `${left === 0 ? "all " : ""}${worked} show`} ${quoted(one[0])}`;
  if (results.length > FEW) return inOrder(shown);
  const first = results.map(([v]) => quoted(v));
  if (results.every(([, n]) => n === 1))
    return `they show ${first.slice(0, -1).join(", ")} and ${first.at(-1) ?? ""}`;
  return results.map(([v, n]) => `${n} ${n === 1 ? "shows" : "show"} ${quoted(v)}`).join(", ");
}

/** The first cells' results by cell, then the one cell after them, or how many cells and other results follow. */
function inOrder(shown: readonly Shown[]): string {
  const firsts = shown.slice(0, FEW);
  const said = firsts.map((x, k) => `${x.at}${k === 0 ? " shows" : ""} ${quoted(x.v)}`).join(", ");
  const rest = shown.slice(FEW);
  const [only] = rest;
  if (rest.length === 1 && only !== undefined) return `${said} and ${only.at} ${quoted(only.v)}`;
  const named = new Set(firsts.map((x) => x.v));
  const other = new Set(rest.map((x) => x.v).filter((v) => !named.has(v))).size;
  return `${said} and ${rest.length} more cells show ${other} other ${other === 1 ? "result" : "results"}`;
}
