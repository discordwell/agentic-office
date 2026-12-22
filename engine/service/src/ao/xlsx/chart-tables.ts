// The lists of a sheet a chart may draw, by their columns: each column's heading and its data cells, and whether they
// hold numbers. A chart line that names no cells, or names a column by its heading, is answered with these, so that the
// line it is told to write is one that stands for this sheet.
import { columnLetters } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import { blocksOf, type Block } from "./blocks.ts";

export interface ChartColumn {
  /** Its heading, and the cell it stands in; null for a list with none. */
  readonly name: { readonly text: string; readonly cell: string } | null;
  readonly values: string;
  readonly numbers: boolean;
}
export interface ChartTable {
  readonly columns: readonly ChartColumn[];
}

/** The number formats that show a day or a time: what a chart is drawn along, and no amount. */
const TIMES: ReadonlySet<string> = new Set(["date", "time", "datetime", "duration"]);

function columnOf(model: WorkbookModel, sheet: SheetModel, b: Block, col: number): ChartColumn {
  const at = columnLetters(col);
  const head = b.header === null ? undefined : sheet.cells.get(b.header, col);
  const v = head === undefined ? null : valueOf(head);
  let [numbers, held] = [0, 0];
  for (let row = b.data.first; row <= b.data.last; row++) {
    const c = sheet.cells.get(row, col);
    const value = c === undefined ? null : valueOf(c);
    if (c === undefined || value === null) continue;
    held++;
    if (value.kind === "number" && !TIMES.has(model.styles.classOf(c.xf)?.numberFormat.kind ?? "general")) numbers++;
  }
  return {
    name: v?.kind === "text" && b.header !== null ? { text: v.s.trim(), cell: `${at}${b.header}` } : null,
    values: `${at}${b.data.first}:${at}${b.data.last}`,
    numbers: numbers > 0 && numbers * 2 > held,
  };
}

export const chartTables = (model: WorkbookModel, sheet: SheetModel): ChartTable[] =>
  blocksOf(sheet, model).map((b) => ({
    columns: Array.from({ length: b.right - b.left + 1 }, (_, k) => columnOf(model, sheet, b, b.left + k)),
  }));
