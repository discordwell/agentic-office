// What a workbook call targets, as its refusals name it (ledger): "Lines!D6" for each cell, up to a bound, "Lines!row
// 187" for a line, "sheet Lines" for a sheet. An open refusal closes when a later applied call of the same tool
// targets one of the names it gave.
import {
  columnLetters,
  quoteSheet,
  type DeleteLines,
  type InsertLines,
  type RangeAt,
  type SheetKey,
  type SheetOp,
} from "@agentic-office/types";
import type { SheetCall, SheetView } from "./types.ts";

const MAX = 500;

function cellsOf(name: string, r: RangeAt, out: string[]): void {
  for (let row = r.top; row <= r.bottom && out.length < MAX; row++)
    for (let col = r.left; col <= r.right && out.length < MAX; col++)
      out.push(`${name}!${columnLetters(col)}${row}`);
}

function lineTargets(name: string, op: InsertLines | DeleteLines, out: string[]): void {
  const line = op.axis === "rows" ? "row" : "column";
  if (op.op === "insert") out.push(`${name}!${line} ${op.before}`);
  else
    for (const s of op.spans)
      for (let n = s.first; n <= s.last && out.length < MAX; n++) out.push(`${name}!${line} ${n}`);
}

function opTargets(nameOf: (k: SheetKey) => string, op: SheetOp, out: string[]): void {
  switch (op.op) {
    case "set_cells":
      for (const i of op.items) cellsOf(nameOf(i.at.sheet), i.at, out);
      return;
    case "fill":
      for (const f of op.fills) cellsOf(nameOf(f.range.sheet), f.range, out);
      return;
    case "format":
      for (const t of op.targets) cellsOf(nameOf(t.range.sheet), t.range, out);
      return;
    case "insert":
    case "delete":
      lineTargets(nameOf(op.sheet), op, out);
      return;
    case "join_rows":
      for (let n = 1; n <= op.count && out.length < MAX; n++) out.push(`${nameOf(op.sheet)}!row ${op.list.bottom + n}`);
      return;
    case "add_sheet":
      out.push(`sheet ${op.name}`);
      return;
    case "sort_rows": {
      const [[top, bottom], [left, right]] = [op.rows, op.cols];
      cellsOf(nameOf(op.sheet), { sheet: op.sheet, top, bottom, left, right }, out);
      return;
    }
    case "rename_sheet":
    case "move_sheet":
    case "delete_sheet":
    case "hide_sheet":
    case "unhide_sheet":
    case "open_sheet":
      out.push(`sheet ${nameOf(op.sheet)}`);
      return;
    case "add_chart":
    case "edit_chart":
    case "delete_chart":
    case "set_notes":
      drawnTargets(nameOf, op, out);
  }
}

/** A chart, "Summary!chart 2" or "Summary!new chart", or each note's cell, "Summary!note B4". */
function drawnTargets(
  nameOf: (k: SheetKey) => string,
  op: Extract<SheetOp, { op: "add_chart" | "edit_chart" | "delete_chart" | "set_notes" }>,
  out: string[],
): void {
  if (op.op !== "set_notes") {
    out.push(`${nameOf(op.sheet)}!${op.op === "add_chart" ? "new chart" : `chart ${op.chart}`}`);
    return;
  }
  for (const n of op.items)
    out.push(`${nameOf(n.at.sheet)}!note ${columnLetters(n.at.col)}${n.at.row}`);
}

export function landedOf(view: SheetView, call: SheetCall): string[] {
  if (call.revert !== null) return call.revert.map((n) => `op:${n}`);
  const names = new Map(view.state.model.sheets.map((s) => [s.key, quoteSheet(s.name)]));
  const nameOf = (k: SheetKey): string => names.get(k) ?? String(k);
  const out: string[] = [];
  for (const op of call.batch.ops) opTargets(nameOf, op, out);
  return out;
}
