// What is wrong with a chart, as ao check says it, and which of it the change brought: a fault that stood in the file as
// it was, on the same chart, is no fault of the change unless it reaches further now.
import type { Finding } from "@agentic-office/service/ao/check";

export interface ChartFault extends Omit<Finding, "key"> {
  /** The kind of fault, the same whatever chart it is on. */
  readonly what: string;
  /** What the chart is known by in both files: its title, the cells or the figures it draws. Any one is enough. */
  readonly signs: readonly string[];
  /** How far it reaches, a count of cells or points; 1 where it has no size. */
  readonly reach: number;
}

/** The faults the change brought; `was`: those of the file as it was, none where it is not known. */
export function brought(was: readonly ChartFault[], now: readonly ChartFault[]): Finding[] {
  const stood = (f: ChartFault): boolean => was.some((o) => o.what === f.what && o.reach >= f.reach && o.signs.some((s) => f.signs.includes(s)));
  return now
    .filter((f) => !stood(f))
    .map(({ what, signs, at, seen, fix, rank }) => ({ key: `chart ${what} ${signs[0] ?? at}`, at, seen, fix, rank }));
}
