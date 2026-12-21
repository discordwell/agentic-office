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
  const [one] = results;
  const shows =
    results.length === 1 && one !== undefined
      ? `${worked === 1 ? "it shows" : `${left === 0 ? "all " : ""}${worked} show`} ${quoted(one[0])}`
      : results.length <= FEW
        ? results.map(([v, n]) => `${n} show ${quoted(v)}`).join(", ")
        : `they show ${results
            .slice(0, FEW)
            .map(([v]) => quoted(v))
            .join(", ")} and ${results.length - FEW} other results`;
  return `, and ${shows}${left === 0 ? "" : `, ${left} left for Excel to work out`}`;
}
