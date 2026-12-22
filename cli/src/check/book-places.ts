// Cells and rows of a sheet as a person names them in one line: the first few, a run as its two ends, the rest counted.
import { areasOf } from "@agentic-office/service/ao/xlsx";
import { formatA1 } from "@agentic-office/types";

/** Places named one by one; past this many they are counted. */
const NAMED = 3;

export const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);

/** `sheet "Costs", C3 to C9 and D4`. */
export function cellsOn(sheet: string, cells: Iterable<{ readonly row: number; readonly col: number }>): string {
  const areas = areasOf(cells).map((a) => formatA1(a, null).replace(":", " to "));
  const more = areas.length - NAMED;
  return `sheet "${sheet}", ${more > 0 ? `${areas.slice(0, NAMED).join(", ")} and ${more} more` : listed(areas)}`;
}
