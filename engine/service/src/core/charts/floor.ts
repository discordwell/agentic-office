// Where a chart's value scale begins at the most, told or by the rule both Excel and LibreOffice keep: at 0, unless every
// value is so near the greatest that the scale is cut below the least.
import type { ChartAxis } from "./model.ts";

/** Values whose least is above this share of their greatest have their scale cut. */
const CUT = 5 / 6;

export function floorOf(axis: ChartAxis | undefined, values: readonly number[]): number {
  const [low, high] = [Math.min(...values), Math.max(...values)];
  return axis?.min ?? (low < 0 || low > CUT * high ? low : 0);
}
