// A workbook name that reads a table, Lengths for Boats[Length], as the engine's package holds it: IronCalc reads no
// table in a name and gives #NAME? for it, so there the name reads the cells the table's columns stand in.
import { columnLetters, quoteSheet, type CellAt } from "@agentic-office/types";
import { printWith, tokenizeFormula, type RefToken, type StructuredRef } from "../formula/index.ts";
import { refOf } from "../formula/read.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { sheetNamesOf, tableCells } from "./ref-cells.ts";

/** What a reference reads of a table: its columns, or for the table's name alone its data. */
function tableRead(k: RefToken, model: WorkbookModel): StructuredRef | null {
  const ref = refOf(k, sheetNamesOf(model));
  if (ref === null || ref === "unread") return null;
  if (ref.kind === "structured") return ref.table === null || ref.item === "this_row" ? null : ref;
  if (ref.kind !== "name" || ref.sheet !== null) return null;
  return { kind: "structured", table: ref.name, column: null, toColumn: null, item: "data", span: ref.span };
}

/** The formula of a name with the cells of each table it reads; one that reads no table stays as it is. */
export function inCells(model: WorkbookModel, formula: string): string {
  const [first] = model.sheets;
  const read = tokenizeFormula(formula);
  if (first === undefined || !read.ok) return formula;
  const nowhere: CellAt = { sheet: first.key, row: 1, col: 1 };
  return printWith(read.tokens, (k) => {
    const ref = tableRead(k, model);
    const r = ref === null ? undefined : tableCells(model, ref, nowhere)?.[0];
    const sheet = model.sheets.find((s) => s.key === r?.sheet);
    if (r === undefined || sheet === undefined) return null;
    const cell = (col: number, row: number): string => `$${columnLetters(col)}$${row}`;
    return `${quoteSheet(sheet.name)}!${cell(r.left, r.top)}:${cell(r.right, r.bottom)}`;
  });
}
