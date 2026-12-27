// A total written as a sum of single cells, "=D13+D14", that a change made to leave one of them out or to take one twice.
import { cut, rowsNow, saysTotal, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { formatA1, type CellAt } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import { once, type BookLook } from "./parts.ts";

/** Single cells of its own sheet with a plus between them, and nothing else. */
const PLUS = /^\s*\+?\s*\$?[A-Z]{1,3}\$?\d+(?:\s*\+\s*\$?[A-Z]{1,3}\$?\d+)*\s*$/u;
const a1 = ({ row, col }: Pick<CellAt, "row" | "col">): string => formatA1({ top: row, bottom: row, left: col, right: col }, null);

/** The cells such a sum adds, in its order; null for another formula. */
function addedIn(c: CellModel | undefined): Pick<CellAt, "row" | "col">[] | null {
  if (c?.formula == null || !PLUS.test(c.formula.stored)) return null;
  return c.formula.refs.flatMap((r) => (r.kind === "cell" && r.sheet === null ? [{ row: r.range.top, col: r.range.left }] : []));
}
const labelOf = (sheet: SheetModel, row: number): string => {
  const first = sheet.cells.row(row).find(isFilled);
  return first?.input.kind === "text" ? first.input.s.trim() : "";
};
const called = (sheet: SheetModel, at: Pick<CellAt, "row" | "col">): string => {
  const label = labelOf(sheet, at.row);
  return `${a1(at)}${label === "" ? "" : ` ("${cut(label, 40)}")`}`;
};

export function plusTotals({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => {
    const rows = once(() => rowsNow(old, sheet).now);
    return old.cells.rowNumbers().flatMap((r) => old.cells.row(r)).flatMap((c): Finding[] => {
      const had = addedIn(c);
      const row = had === null || had.length < 2 || !saysTotal(labelOf(old, c.at.row)) ? undefined : rows().get(c.at.row);
      const cell = row === undefined ? undefined : sheet.cells.get(row, c.at.col);
      const has = addedIn(cell);
      if (had === null || has === null || cell === undefined || labelOf(sheet, cell.at.row) !== labelOf(old, c.at.row)) return [];
      const added = new Set(has.map(a1));
      const kept = had.flatMap((x) => { const to = rows().get(x.row); return to === undefined ? [] : [{ row: to, col: x.col }]; });
      const known = new Set(kept.map(a1));
      const out = kept.filter((x) => !added.has(a1(x)) && isFilled(sheet.cells.get(x.row, x.col)));
      const twice = has.filter((x, i) => has.findIndex((y) => a1(y) === a1(x)) < i);
      const all = `\`=${cell.formula?.stored ?? ""}\``;
      const at = cellsOn(sheet.name, [cell.at]);
      const [gone, second] = [out[0], twice[0]];
      if (second !== undefined && new Set(had.map(a1)).size === had.length)
        return [{ key: `plus twice ${at}`, at, seen: `${all} adds ${called(sheet, second)} twice`, fix: "Take it once", rank: 1 }];
      // Where it adds another cell in its place, as a subtotal of both, nothing is left out.
      if (gone === undefined || has.some((x) => !known.has(a1(x)))) return [];
      return [{ key: `plus less ${at}`, at, seen: `${all} leaves out ${out.map((x) => called(sheet, x)).join(" and ")}, which it counted before`, fix: "Add it too, or say in your reply why it is not counted", rank: 1 }];
    });
  });
}
