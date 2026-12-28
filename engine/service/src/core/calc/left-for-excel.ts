// The cells whose worked-out value is the error LEFT (rewriting.ts), which stands for one the engine works out otherwise
// than Excel, as the values the formula reads tell.
import type { CalcOutcome } from "@agentic-office/contracts";
import type { WorkbookModel } from "../sml/index.ts";
import { formulaCells, keyOf } from "./cells.ts";
import { WHY_UNWRITTEN } from "./number-text.ts";
import { LEFT } from "./rewriting.ts";

/** Each such cell, and why; one that only reads such a cell hangs on it, and is not among them. */
export function leftForExcel(
  model: WorkbookModel,
  { values }: Extract<CalcOutcome, { ok: true }>,
  leaves: ReadonlyMap<string, string>,
): ReadonlyMap<string, string> {
  const holds = (key: string): boolean => {
    const v = values.get(key);
    return v?.kind === "error" && v.e === LEFT;
  };
  const out = new Map<string, string>();
  for (const c of formulaCells(model)) {
    const key = keyOf(c.at);
    if (c.formula === null || c.formula.stored.includes(LEFT) || !holds(key)) continue;
    const read = c.formula.refs.some((r) => {
      if (r.kind !== "cell") return false;
      return holds(keyOf({ sheet: r.sheet ?? c.at.sheet, row: r.range.top, col: r.range.left }));
    });
    if (!read) out.set(key, leaves.get(key) ?? WHY_UNWRITTEN);
  }
  return out;
}
