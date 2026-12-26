// A sheet that a change put into a workbook, whose totals are numbers typed under the rows they add up: right today,
// and wrong once a row is corrected, with nothing to show it. A person whose own sheets hold such totals is told nothing.
import { isTotal, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { CellAt } from "@agentic-office/types";
import { formatA1 } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import { givenBooks } from "./given.ts";
import type { BookLook } from "./parts.ts";

/** Rows that a number adds up, from which on it is their total and no chance. */
const ROWS = 3;
/** How far a typed total may be from the sum of its rows: what is left of adding cents. */
const NEAR = 0.005;

/** A number typed as a total, and the first and the last of the rows right above it that it is the sum of. */
interface Typed {
  readonly at: CellAt;
  readonly from: number;
  readonly to: number;
}

const amount = (c: CellModel | undefined): number | null => {
  if (c?.input.kind === "number") return c.input.n;
  return c?.cached?.kind === "number" ? c.cached.n : null;
};

function typedIn(sheet: SheetModel): Typed[] {
  if (sheet.kind !== "worksheet" || sheet.state !== "visible") return [];
  return sheet.cells.rowNumbers().flatMap((row) => {
    if (row <= ROWS || !isTotal(sheet, row)) return [];
    // An empty row often parts a list and its total.
    const end = sheet.cells.row(row - 1).some(isFilled) ? row : row - 1;
    return sheet.cells.row(row).flatMap((c): Typed[] => {
      if (c.formula !== null || c.input.kind !== "number" || c.input.n === 0) return [];
      let [sum, from] = [0, end];
      for (let n = amount(sheet.cells.get(from - 1, c.at.col)); n !== null; n = amount(sheet.cells.get(from - 1, c.at.col))) {
        sum += n;
        from--;
      }
      return end - from >= ROWS && Math.abs(sum - c.input.n) <= NEAR ? [{ at: c.at, from, to: end - 1 }] : [];
    });
  });
}
const hasTyped = (m: WorkbookModel): boolean => m.sheets.some((s) => typedIn(s).length > 0);

export function typedTotals({ was, now, env }: BookLook): Finding[] {
  if (was === null) return [];
  const stood = new Set(sheetsNow(was.model, now.model).values());
  const found = now.model.sheets.filter((s) => !stood.has(s)).flatMap((sheet) => {
    const typed = typedIn(sheet);
    return typed.length === 0 ? [] : [{ sheet, typed }];
  });
  if (found.length === 0 || hasTyped(was.model) || givenBooks(env).some(hasTyped)) return [];
  return found.flatMap(({ sheet, typed }): Finding[] => {
    const [first] = typed;
    if (first === undefined) return [];
    const { row, col } = first.at;
    const a1 = (top: number, bottom: number): string => formatA1({ top, bottom, left: col, right: col }, null);
    const one = typed.length === 1;
    return [
      {
        key: `typed totals ${sheet.name}`,
        at: cellsOn(sheet.name, typed.map((t) => t.at)),
        seen: `${one ? "the total is a typed number: it stays as it is" : "the totals are typed numbers: they stay as they are"} when one of the rows above is corrected`,
        fix: `Have ${one ? "a formula add them" : "formulas add them"} up, \`=SUM(${a1(first.from, first.to)})\` in ${a1(row, row)}, then run ao check on it with --values, which stores what ${one ? "it comes" : "they come"} to`,
        rank: 2,
      },
    ];
  });
}
