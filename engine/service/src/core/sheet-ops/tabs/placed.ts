// The formulas whose value can follow a sheet's name or place, which no reference of theirs says.
import type { CellModel } from "../../sml/index.ts";

const PLACED: ReadonlySet<string> = new Set(["CELL", "INDIRECT", "INFO", "SHEET", "SHEETS"]);

export const followsPlace = (c: CellModel): boolean =>
  (c.formula?.functions ?? []).some((f) => PLACED.has(f));
