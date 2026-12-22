// The formula cells a workbook holds no stored value for, as areas: a viewer that does not recalculate shows each
// of them empty, so a save's receipt names every one it left so.
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1 } from "@agentic-office/types";
import { areasOf } from "./areas.ts";

export interface Unvalued {
  readonly count: number;
  /** Every formula cell of the workbook, those with a value too. */
  readonly of: number;
  /** "Items!J413:S1641", in sheet order, then by row and column. */
  readonly areas: readonly string[];
}

/** `isMeant`: which of them to name, all where it is not given. */
export function unvalued(model: WorkbookModel, isMeant: (c: CellModel, s: SheetModel) => boolean = () => true): Unvalued {
  const areas: string[] = [];
  let [count, of] = [0, 0];
  for (const s of model.sheets) {
    if (s.kind !== "worksheet") continue;
    const formulas = s.cells.rowNumbers().flatMap((row) => s.cells.row(row).filter((c) => c.formula !== null));
    const cells = formulas.filter((c) => c.cached === null && isMeant(c, s));
    of += formulas.length;
    count += cells.length;
    for (const a of areasOf(cells.map((c) => c.at))) areas.push(formatA1(a, s.name));
  }
  return { count, of, areas };
}
