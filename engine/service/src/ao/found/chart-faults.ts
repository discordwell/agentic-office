// What is wrong with a chart, as a save says it, and which of it the change brought: a fault that stood in the file as
// it was, on the same chart, is no fault of the change unless it reaches further now.
export interface ChartFault {
  /** The kind of fault, the same whatever chart it is on. */
  readonly what: string;
  readonly at: string;
  readonly seen: string;
  /** What to write; "" where the line says all. */
  readonly fix: string;
  /** 0 for what keeps the file from opening as it should, which is said before all else. */
  readonly rank: 0 | 1 | 2 | 3;
  /** What the chart is known by in both files: its title, the cells or the figures it draws. Any one is enough. */
  readonly signs: readonly string[];
  /** How far it reaches, a count of cells or points; 1 where it has no size. */
  readonly reach: number;
}
