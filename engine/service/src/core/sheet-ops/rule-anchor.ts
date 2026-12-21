// A rule's formulas are written for one cell, the top-left one of its first range, and read from every other cell as
// a fill would move them. A rule given ranges that start at another cell has its formulas moved to that cell, so each
// cell it had is tested as before and each new one by its own cells: `when D2>0` on D2:D21 is `when A2>0` on A2:D21.
import type { RangeAt } from "@agentic-office/types";
import { translateFormula, type CellPos } from "../formula/index.ts";

const first = (areas: readonly RangeAt[]): CellPos | null => {
  const a = areas[0];
  return a === undefined ? null : { row: a.top, col: a.left };
};

/**
 * The ranges with the one that starts at the top row and left column of them all first, as some readers take that cell
 * for the formulas' own and others the first range's; as given where none starts there.
 */
export function anchoredFirst(areas: readonly RangeAt[]): readonly RangeAt[] {
  const [top, left] = [Math.min(...areas.map((a) => a.top)), Math.min(...areas.map((a) => a.left))];
  const k = areas.findIndex((a) => a.top === top && a.left === left);
  const at = areas[k];
  return k <= 0 || at === undefined ? areas : [at, ...areas.filter((_, i) => i !== k)];
}

/** A rule's formula as the cell its new ranges start at holds it; as it is where that is off the sheet. */
export function ruleFormulaAt(
  stored: string,
  from: readonly RangeAt[],
  to: readonly RangeAt[],
): string {
  const [was, now] = [first(from), first(anchoredFirst(to))];
  if (was === null || now === null || (was.row === now.row && was.col === now.col)) return stored;
  const moved = translateFormula(stored, was, now);
  return moved === null || moved.offGrid > 0 ? stored : moved.text;
}
