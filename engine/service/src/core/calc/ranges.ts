// The cells a reference names: an area, whole columns or rows, a table's column, or a defined name of one of these.
import { MAX_COLS, MAX_ROWS, type CellAt, type RangeAt } from "@agentic-office/types";
import { readFormula, type FormulaRef, type SheetNames } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { tableCells } from "./ref-cells.ts";
import { nameOf } from "./named.ts";

/** The one range a reference at `at` names; null for several, another workbook's, or a name of anything else. */
export function rangeOf(
  model: WorkbookModel,
  sheets: SheetNames,
  ref: FormulaRef,
  at: CellAt,
): RangeAt | null {
  switch (ref.kind) {
    case "cell":
    case "range":
      return { ...ref.range, sheet: ref.sheet ?? at.sheet };
    case "whole_cols":
      return {
        sheet: ref.sheet ?? at.sheet,
        top: 1,
        bottom: MAX_ROWS,
        left: ref.first,
        right: ref.last,
      };
    case "whole_rows":
      return {
        sheet: ref.sheet ?? at.sheet,
        top: ref.first,
        bottom: ref.last,
        left: 1,
        right: MAX_COLS,
      };
    case "structured": {
      const parts = tableCells(model, ref, at);
      return parts?.length === 1 ? (parts[0] ?? null) : null;
    }
    case "name": {
      const n = nameOf(model, ref.name, ref.sheet ?? at.sheet);
      const [only, ...more] = n === undefined ? [] : readFormula(n.formula, sheets).refs;
      const whole = only?.span[0] === 0 && only.span[1] === n?.formula.length;
      if (only === undefined || !whole || more.length > 0 || only.kind === "name") return null;
      // A name's relative reference moves with the cell that reads it.
      const fixed = only.kind !== "cell" && only.kind !== "range" ? true : !only.absolute.includes(false);
      return fixed ? rangeOf(model, sheets, only, { ...at, sheet: n?.scope ?? at.sheet }) : null;
    }
    case "three_d":
    case "external":
      return null;
  }
}
