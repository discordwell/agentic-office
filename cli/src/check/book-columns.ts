// What the cells of a column hold together, for the finders that judge a cell by the others of its column.
import { colsNow, rowsNow } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import type { BookLook } from "./parts.ts";

export const codeOf = (model: WorkbookModel, c: CellModel): string => model.styles.xf(c.xf)?.code ?? "General";
export const plain = (code: string): boolean => ["general", "text"].includes(formatKind(code));
/** A number, or a formula in a form that comes to one or whose value the file does not hold; a plain total tells no form. */
export const numeric = (model: WorkbookModel, c: CellModel): boolean =>
  c.input.kind === "number" || (c.formula !== null && !plain(codeOf(model, c)) && (c.cached === null || c.cached.kind === "number"));

export type Block = readonly [first: number, last: number];
/** The rows around each filled row down to the next blank one on either side. */
export function blocksOf(sheet: SheetModel): (row: number) => Block {
  const of = new Map<number, Block>();
  const rows = sheet.cells.rowNumbers().filter((r) => sheet.cells.row(r).some(isFilled));
  for (let k = 0; k < rows.length; ) {
    let end = k;
    while (rows[end + 1] === (rows[end] ?? 0) + 1) end++;
    const run = rows.slice(k, end + 1);
    const block: Block = [run[0] ?? 0, run.at(-1) ?? 0];
    for (const r of run) of.set(r, block);
    k = end + 1;
  }
  return (row) => of.get(row) ?? [row, row];
}

/** The cell of the old sheet that each cell of the new one was. */
export function oldOf(old: SheetModel, sheet: SheetModel): (c: CellModel) => CellModel | undefined {
  const rows = rowsNow(old, sheet);
  const [byRow, byCol] = [rows.now, colsNow(old, sheet, rows).now].map((m) => new Map([...m].map(([from, to]) => [to, from] as const)));
  return (c) => {
    const row = rows.sorted.get(c.at.row) ?? byRow?.get(c.at.row);
    return row === undefined ? undefined : old.cells.get(row, byCol?.get(c.at.col) ?? c.at.col);
  };
}

/** What its formulas come to where the file holds no value of theirs or a stale one, by their cell. */
export async function workedValues({ now, worked }: BookLook): Promise<ReadonlyMap<CellModel, CellValue>> {
  const sheets = new Map(now.model.sheets.map((s) => [s.key, s.cells] as const));
  return new Map(
    (await worked()).written.flatMap((w) => {
      const cell = sheets.get(w.at.sheet)?.get(w.at.row, w.at.col);
      return cell === undefined ? [] : [[cell, w.now] as const];
    }),
  );
}
