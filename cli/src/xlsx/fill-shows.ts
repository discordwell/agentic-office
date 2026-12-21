// What a fill's cells show once the save worked them out, in short, so a formula that marks nothing is seen at once:
// `all 6 show ""`, the count of each result when there are few, else the first few and how many more there are.
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { shownText } from "@agentic-office/service/core/regions";
import type { Area } from "@agentic-office/types";

/** Results counted one by one up to this many; past it the first are quoted and the rest counted. */
const FEW = 3;
/** The most characters of a result quoted. */
const LONGEST = 30;

const quoted = (v: string): string =>
  `"${v.length > LONGEST ? `${v.slice(0, LONGEST - 1)}…` : v}"`;

/**
 * ", and all 6 show """: what the cells of `area` on `sheet` show in the saved book, each a result the save worked
 * out; those left for Excel to work out are counted apart. "" when the sheet or every result is missing.
 */
export function fillShows(after: WorkbookModel, sheet: string, area: Area): string {
  const s = after.sheets.find((x) => x.name === sheet);
  if (s === undefined) return "";
  const counts = new Map<string, number>();
  let [worked, left] = [0, 0];
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const c = s.cells.get(row, col);
      if (c?.input.kind === "formula" && c.cached === null) left++;
      else {
        const v = c === undefined ? "" : shownText(c, after).shown;
        counts.set(v, (counts.get(v) ?? 0) + 1);
        worked++;
      }
    }
  if (worked === 0) return "";
  const results = [...counts].toSorted((a, b) => b[1] - a[1]);
  return `, and ${showsText(results, worked, left)}${left === 0 ? "" : `, ${left} left for Excel to work out`}`;
}

/** "all 6 show """, "4 show "", 1 shows "Again"", "they show "6", "12" and "18"", or the first and how many more. */
function showsText(results: readonly [string, number][], worked: number, left: number): string {
  const [one] = results;
  if (results.length === 1 && one !== undefined)
    return `${worked === 1 ? "it shows" : `${left === 0 ? "all " : ""}${worked} show`} ${quoted(one[0])}`;
  const first = results.slice(0, FEW).map(([v]) => quoted(v));
  if (results.length > FEW) {
    const more = results.length - FEW;
    return `they show ${first.join(", ")} and ${more} other ${more === 1 ? "result" : "results"}`;
  }
  if (results.every(([, n]) => n === 1))
    return `they show ${first.slice(0, -1).join(", ")} and ${first.at(-1) ?? ""}`;
  return results.map(([v, n]) => `${n} ${n === 1 ? "shows" : "show"} ${quoted(v)}`).join(", ");
}
