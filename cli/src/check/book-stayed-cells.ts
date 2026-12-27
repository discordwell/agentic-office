// Cells of a list that kept what they held while the rows they belonged to moved: a sheet written again row by row, its
// empty cells passed over, leaves the old marks of a column where they stood, beside other lines.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Lines that say what they never said, from which on the cells were passed over and not filled in. */
const WRONG = 5;

const valueOf = (c: CellModel | undefined): string | null =>
  c === undefined || c.formula !== null || !isFilled(c) ? null : c.input.kind === "text" ? c.input.s.trim() : c.input.kind === "number" ? String(c.input.n) : null;

/** Whether they part the rows into groups of one size, "Table 1" to "Table 6" over four seats each, where whoever is put in moves the others on. */
function partsRows(held: readonly { readonly row: number; readonly value: string }[]): boolean {
  const steps = new Set(held.slice(1).map(({ row }, k) => row - (held[k]?.row ?? 0)));
  return steps.size === 1 && !steps.has(1) && new Set(held.map((h) => h.value)).size === held.length;
}

interface Stayed {
  readonly col: number;
  /** Lines that had nothing in the column and hold now what stood on their row before. */
  readonly wrong: readonly { readonly row: number; readonly value: string }[];
}

/** The columns of a sheet whose rows moved, but not what their typed cells held. */
function stayedIn(old: SheetModel, sheet: SheetModel): Stayed[] {
  const rows = rowsNow(old, sheet);
  if (!rows.moved || rows.resorted) return [];
  const cols = colsNow(old, sheet, rows);
  if (cols.moved) return [];
  const from = new Map([...rows.now].map(([a, b]) => [b, a] as const));
  return [...cols.now.keys()].flatMap((col): Stayed[] => {
    const held = [...rows.now].flatMap(([r, to]) => {
      const value = r === to ? null : valueOf(old.cells.get(r, col));
      return value === null ? [] : [{ row: r, value }];
    });
    if (held.length < WRONG || partsRows(held) || held.some(({ row, value }) => valueOf(sheet.cells.get(row, col)) !== value)) return [];
    const wrong = held.filter(({ row }) => {
      const line = from.get(row);
      return line !== undefined && line !== row && !isFilled(old.cells.get(line, col));
    });
    return wrong.length < WRONG ? [] : [{ col, wrong }];
  });
}

function finding(sheet: SheetModel, { col, wrong }: Stayed): Finding {
  const values = [...new Set(wrong.map((w) => w.value))];
  const [name, one] = [columnLetters(col), values[0] ?? ""];
  return {
    key: `stayedcells ${sheet.name} ${name}`,
    at: cellsOn(sheet.name, wrong.map((w) => ({ row: w.row, col }))),
    seen: `the rows moved and what column ${name} held did not: ${wrong.length} lines that had nothing there now say ${values.length === 1 ? `"${one}"` : `what other lines did ("${one}" in ${name}${wrong[0]?.row ?? 0})`}`,
    fix: `Empty column ${name} of the list first, then write each line's own value`,
    rank: 1,
  };
}

export function stayedCells({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => stayedIn(old, sheet).map((s) => finding(sheet, s)));
}
