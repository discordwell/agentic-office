// Rows of a sheet whose labels stand at the top of their cells and whose figures at the foot, lines apart, since the
// change (core/sheet-ops/split-rows.ts): a line a sheet.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { rowsOfTwo, splitRows } from "@agentic-office/service/core/sheet-ops";
import type { CellModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Rows from which on it is the sheet's look and not one row's. */
const ROWS = 2;
/** Runs of rows named; past this many the rows are counted. */
const RUNS = 3;

const a1 = ({ at: { row, col } }: CellModel): string => formatA1({ top: row, bottom: row, left: col, right: col }, null);

/** "rows 6 to 11 and 16" of rows from the top. */
function named(rows: readonly number[]): string {
  const runs: { from: number; to: number }[] = [];
  for (const row of rows) {
    const last = runs.at(-1);
    if (last?.to === row - 1) last.to = row;
    else runs.push({ from: row, to: row });
  }
  const said = runs.slice(0, RUNS).map((r) => (r.from === r.to ? `${r.from}` : `${r.from} to ${r.to}`));
  const more = runs.slice(RUNS).reduce((n, r) => n + r.to - r.from + 1, 0);
  return `${rows.length === 1 ? "row" : "rows"} ${more > 0 ? `${said.join(", ")} and ${more} more` : listed(said)}`;
}

/** The sheets whose rows are split so now, and had none such before. */
export function splitLabels({ was, now }: BookLook): Finding[] {
  const old = was === null ? new Map<unknown, never>() : new Map([...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    if (sheet.state !== "visible") return [];
    const split = splitRows(now.model, sheet);
    const [first] = split;
    const before = old.get(sheet);
    if (first === undefined || split.length < ROWS || (was !== null && before !== undefined && splitRows(was.model, before).length > 0)) return [];
    const all = rowsOfTwo(now.model, sheet);
    const rest = all.filter((row) => !split.some((s) => s.row === row));
    return [
      {
        key: `split rows ${sheet.name}`,
        at: `sheet "${sheet.name}", ${named(split.map((s) => s.row))}`,
        seen: `what belongs together does not stand on one line: ${a1(first.top)} is at the top of its row and ${a1(first.foot)} at the foot, a line or more lower`,
        fix: `Give all cells of ${rest.length === 0 ? "these rows" : `${named(all)}`} the same vertical alignment, "top", and leave the rest of each cell's alignment as it is${rest.length === 0 ? "" : `: ${named(rest)} ${rest.length === 1 ? "comes" : "come"} apart too once a text there wraps`}`,
        rank: 3,
      },
    ];
  });
}
