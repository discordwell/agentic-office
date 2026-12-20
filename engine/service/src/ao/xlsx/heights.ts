// The rows a save made taller so their wrapped text shows whole, in the receipt's words: a line a height while they
// are few, else one line for the sheet with the heights' spread, as the receipt sums up its cell changes.

/** Heights a sheet's rows list a line each, at most, and runs of rows a line names. */
const FEW_HEIGHTS = 3;
const FEW_RUNS = 4;

/** Rows in order as runs: "2 to 5", "8", and two rows as "3, 4". */
function runsOf(rows: readonly number[]): string[] {
  const out: string[] = [];
  let start = rows[0];
  for (let k = 1; k <= rows.length; k++) {
    const prev = rows[k - 1];
    if (start === undefined || prev === undefined) break;
    if (rows[k] === prev + 1) continue;
    if (prev === start) out.push(`${start}`);
    else out.push(prev === start + 1 ? `${start}, ${prev}` : `${start} to ${prev}`);
    start = rows[k];
  }
  return out;
}

const SHOWN = "so their wrapped text shows whole";

/** One sheet's lines, from its rows' heights in points by row. */
export function heightLines(sheet: string, heights: ReadonlyMap<number, number>): string[] {
  const rows = [...heights.keys()].sort((a, b) => a - b);
  const byHeight = new Map<number, number[]>();
  for (const r of rows) {
    const to = heights.get(r) ?? 0;
    const at = byHeight.get(to);
    if (at === undefined) byHeight.set(to, [r]);
    else at.push(r);
  }
  const lines = [...byHeight].map(([to, at]) => ({ to, at, runs: runsOf(at) }));
  if (lines.length <= FEW_HEIGHTS && lines.every((l) => l.runs.length <= FEW_RUNS))
    return lines.map((l) => {
      const named = `${l.at.length === 1 ? "row" : "rows"} ${l.runs.join(", ")}`;
      return `${sheet} ${named} made ${l.to} pt tall, ${SHOWN}`;
    });
  const all = runsOf(rows);
  const first = rows[0];
  const last = rows.at(-1);
  const where =
    all.length === 1 ? `rows ${all[0]}` : `${rows.length} rows between rows ${first} and ${last}`;
  const low = Math.min(...byHeight.keys());
  const high = Math.max(...byHeight.keys());
  const spread = low === high ? `${low}` : `${low} to ${high}`;
  return [`${sheet} ${where} made ${spread} pt tall, ${SHOWN}`];
}
