// Cells and rows of a sheet as a person names them in one line: the first few, a run as its two ends, the rest counted.
import { areasOf } from "@agentic-office/service/ao/xlsx";
import { formatA1 } from "@agentic-office/types";

/** Places named one by one; past this many they are counted. */
const NAMED = 3;

export const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);

/** "C3 to C9 and D4"; past `most` places the other cells are counted, as a person counts them, and not their runs. */
export function placesOf(cells: Iterable<{ readonly row: number; readonly col: number }>, most: number = NAMED): string {
  const areas = areasOf(cells);
  const more = areas.slice(most).reduce((n, a) => n + (a.bottom - a.top + 1) * (a.right - a.left + 1), 0);
  const named = areas.slice(0, most).map((a) => formatA1(a, null).replace(":", " to "));
  return more > 0 ? `${named.join(", ")} and ${more} more` : listed(named);
}

/** `sheet "Costs", C3 to C9 and D4`. */
export const cellsOn = (sheet: string, cells: Iterable<{ readonly row: number; readonly col: number }>, most: number = NAMED): string => `sheet "${sheet}", ${placesOf(cells, most)}`;
