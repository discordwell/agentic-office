// Rows a workbook save wrote that leave a cell empty where every other data row of their table fills that column: a
// figure whose factor or rate cell is empty does not multiply out on the sheet's face. Rows the save wrote are those
// it set cells in, inserted with values, or filled along; a fill down a column is a formula column, not a row. Rows of
// one filled cell are headings, and a region's header and totals are not data rows.
import { isFilled, regionsOf } from "../../core/regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, parseA1 } from "@agentic-office/types";
import { anchored, placed } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";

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
    const at = e.kind === "set" ? e.at : e.kind === "fill" ? e.range : null;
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

function regionLines(s: SheetModel, r: Region, written: ReadonlySet<number>): string[] {
  const { left, right } = r.range;
  const has = (row: number, col: number): boolean => isFilled(s.cells.get(row, col));
  const entries: number[] = [];
  for (let row = r.data.first; row <= r.data.last; row++) {
    let n = 0;
    for (let col = left; col <= right; col++) if (has(row, col)) n++;
    if (n >= 2) entries.push(row);
  }
  const others = entries.filter((row) => !written.has(row));
  if (others.length < 2) return [];
  const full: number[] = [];
  for (let col = left; col <= right; col++)
    if (others.every((row) => has(row, col))) full.push(col);
  return entries
    .filter((row) => written.has(row))
    .flatMap((row) => {
      const empty = full.filter((col) => !has(row, col));
      if (empty.length === 0) return [];
      const cells = empty.map((col) => {
        const head = r.columns[col - left]?.header ?? null;
        return `${columnLetters(col)}${row}${head === null ? "" : ` ("${head}")`}`;
      });
      const them = empty.length === 1 ? "its column" : "their columns";
      return [
        `${s.name} row ${row}, which this save wrote, leaves ${listed(cells)} empty, where every other data row of ${formatA1(r.range, null)} fills ${them}`,
      ];
    });
}

/** Each row the save wrote that leaves empty a cell every other data row of its table fills, one line a row. */
export function unfilledLines(after: WorkbookModel, edits: readonly SheetEdit[]): string[] {
  return after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [];
    const rows = rowsWritten(edits.filter((e) => "sheet" in e && e.sheet === s.name));
    if (rows.size === 0) return [];
    return regionsOf(s, after).flatMap((r) => (r.source === "form" ? [] : regionLines(s, r, rows)));
  });
}
