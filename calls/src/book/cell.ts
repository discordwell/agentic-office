// A cell of a workbook as the calls give it: its value as data, what a reader sees, its formula and its comments.
import { formatKind, renderNumber, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { cellKey, isoOf } from "@agentic-office/service/ao/xlsx";
import type { BookCell, CellValue } from "./types.ts";

type Stored = CellModel["cached"];

function valueOf(v: Stored, code: string, date1904: boolean): CellValue {
  if (v === null) return null;
  if (v.kind === "error") return { error: v.e };
  if (v.kind === "bool") return v.b;
  if (v.kind === "text") return v.s;
  // Hours alone are a figure: 0.5 for 12:00, as a day has none to be a date of.
  return formatKind(code) === "date" && v.n >= 1 ? { date: isoOf(v.n, date1904, false).replace(" ", "T") } : v.n;
}

function shownOf(v: Stored, code: string, date1904: boolean): string {
  if (v === null) return "";
  if (v.kind === "text") return v.s;
  if (v.kind === "bool") return v.b ? "TRUE" : "FALSE";
  if (v.kind === "error") return v.e;
  const r = renderNumber(v, code, date1904);
  return "shown" in r ? r.shown : String(v.n);
}

export function bookCell(m: WorkbookModel, s: SheetModel, c: CellModel): BookCell {
  const code = m.styles.xf(c.xf)?.code ?? "General";
  return {
    sheet: s.name,
    cell: cellKey(c.at.row, c.at.col),
    value: valueOf(c.cached, code, m.date1904),
    shown: shownOf(c.cached, code, m.date1904),
    formula: c.input.kind === "formula" ? c.input.text : null,
    comments: s.notes.filter((n) => n.at.row === c.at.row && n.at.col === c.at.col).map(({ author, text }) => ({ author, date: "", text })),
  };
}
