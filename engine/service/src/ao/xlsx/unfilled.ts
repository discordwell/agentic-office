// Rows a workbook save wrote that leave a cell empty where every other data row of their table fills that column: a
// figure whose factor or rate cell is empty does not multiply out on the sheet's face. Rows the save wrote are those
// it set cells in, inserted with values, or filled along; a fill down a column is a formula column, not a row. Rows of
// one filled cell are headings, and a region's header and totals are not data rows. A row that shares its label's
// column alone with them and fills one none of them fills is of another kind, as a form's label and figure under its
// table, and is not held to them. Of two tables side by side each has its own rows.
import { isFilled, regionsOf } from "../../core/regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, parseA1 } from "@agentic-office/types";
import { anchored, placed } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";
import { tablesIn } from "./side-lists.ts";

/** The rows of one sheet the save wrote, as the save leaves the sheet. `edits` are that sheet's. */
function rowsWritten(edits: readonly SheetEdit[]): Set<number> {
  const lines = edits.filter((e) => e.kind === "insert" || e.kind === "delete");
  const out = new Set<number>();
  for (const e of edits) {
    if (e.kind === "insert" && e.axis === "rows") {
      const top = anchored(e.after, "rows", lines);
      e.values?.forEach((v, k) => {
        if (Object.keys(v).length > 0) out.add(top + k + 1);
      });
    }
    // A cell of a new column is that column's, not a row the save wrote.
    const at = e.kind === "set" && e.under?.axis !== "cols" ? e.at : e.kind === "fill" ? e.range : null;
    const p = at === null ? null : parseA1(at);
    if (p?.ok !== true || (e.kind === "fill" && p.range.top !== p.range.bottom)) continue;
    for (let row = p.range.top; row <= p.range.bottom; row++) {
      const to = placed(row, "rows", e, lines);
      if (to !== null) out.add(to);
    }
  }
  return out;
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The lines of the table in columns `cols` of the region. */
function tableLines(s: SheetModel, r: Region, cols: readonly number[], written: ReadonlySet<number>): string[] {
  const { left } = r.range;
  const has = (row: number, col: number): boolean => isFilled(s.cells.get(row, col));
  const entries: number[] = [];
  for (let row = r.data.first; row <= r.data.last; row++)
    if (cols.filter((col) => has(row, col)).length >= 2) entries.push(row);
  const others = entries.filter((row) => !written.has(row));
  if (others.length < 2) return [];
  const full = cols.filter((col) => others.every((row) => has(row, col)));
  const used = cols.filter((col) => others.some((row) => has(row, col)));
  const mine = entries.filter((row) => written.has(row));
  let { top, bottom } = r.range;
  while (top < bottom && !cols.some((col) => has(top, col))) top++;
  while (bottom > top && !cols.some((col) => has(bottom, col))) bottom--;
  const range = { top, bottom, left: cols[0] ?? left, right: cols.at(-1) ?? r.range.right };
  const another = (row: number): boolean =>
    !full.slice(1).some((col) => has(row, col)) && cols.some((col) => has(row, col) && !used.includes(col));
  return mine
    .filter((row) => !another(row))
    .flatMap((row) => {
      const empty = full.filter((col) => !has(row, col));
      if (empty.length === 0) return [];
      const alone = mine.every((x) => x === row || empty.every((col) => has(x, col)));
      const cells = empty.map((col) => {
        const head = r.columns[col - left]?.header ?? null;
        return `${columnLetters(col)}${row}${head === null ? "" : ` ("${head}")`}`;
      });
      const them = empty.length === 1 ? "its column" : "their columns";
      const every = alone ? "every other data row" : "every data row this save did not write";
      return [
        `${s.name} row ${row}, which this save wrote, leaves ${listed(cells)} empty, where ${every} of ${formatA1(range, null)} fills ${them}`,
      ];
    });
}

/** Each row the save wrote that leaves empty a cell every other data row of its table fills, one line a row. */
export function unfilledLines(after: WorkbookModel, edits: readonly SheetEdit[]): string[] {
  return after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [];
    const rows = rowsWritten(edits.filter((e) => "sheet" in e && e.sheet === s.name));
    if (rows.size === 0) return [];
    return regionsOf(s, after).flatMap((r) =>
      r.source === "form" ? [] : tablesIn(s, { ...r.range, data: r.data }).flatMap((cols) => tableLines(s, r, cols, rows)),
    );
  });
}
