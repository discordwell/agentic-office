// Which lines that name a row an insert adds are the row's the folder shows at that number: `A6: '3` with the
// folder's own `B6: Lay paths` beside it under the new row's `A6: '2` and `B6: Buy tools`, as the guide has a row that
// moves down written. They stand with a line of that row as the folder shows it, or right under the new row's own lines
// naming again a cell those name. A line alone, one for a cell neither shows, and the lines right under an insert line
// may be the new row's too, and stay unread (either-way.ts).
import type { Parsed } from "./parse.ts";
import { laidOut, lineKey } from "./new-lines.ts";
import { groupsOf, insertsOf, layoutWords, shared, type Insert, type RowLine } from "./row-groups.ts";
import type { SheetLayout } from "./sheet.ts";

/** The lines of `parsed`, none of `fills`, that are read as the row the folder shows at their number. */
export function ownRows(
  parsed: readonly Parsed[],
  base: SheetLayout,
  fills: ReadonlyMap<number, unknown>,
): ReadonlySet<number> {
  const own = new Set<number>();
  const inserts = insertsOf(parsed);
  if (inserts.size === 0) return own;
  const at = layoutWords(base);
  /** Whether a line stands for the row the folder shows at its number: word for word, or its row line by one word. */
  const shows = (p: RowLine): boolean =>
    laidOut(p, base) || (p.kind === "row" && shared(base, at, { row: p.row, lines: [p], under: null }, p.row, null) > 0);
  // The cells named under the insert line above, by row, none once the file has gone past the rows it adds.
  let [ins, filled]: [Insert | null, Map<number, Set<string>>] = [null, new Map()];
  let first = true;
  for (const g of groupsOf(parsed, base, inserts)) {
    if (g.under !== ins) [ins, filled, first] = [g.under, new Map(), true];
    if (ins !== null && g.row > ins.after + ins.count) filled = new Map();
    const rest = g.lines.filter((p) => !fills.has(p.line));
    const mixed = rest.length < g.lines.length;
    const again = mixed ? rest[0]?.kind === "row" : filled.has(g.row);
    // A group right under its insert line, with no new line before it, may be the new row's.
    const told = !mixed && !(first && ins !== null) && rest.some(shows);
    first = false;
    if (mixed) filled.set(g.row, new Set(g.lines.flatMap((p) => (fills.has(p.line) ? [lineKey(p)] : []))));
    const named = filled.get(g.row);
    if (again || told)
      for (const p of rest)
        if (p.kind === "row" || base.entries.has(lineKey(p)) || named?.has(lineKey(p)) === true) own.add(p.line);
  }
  return own;
}
