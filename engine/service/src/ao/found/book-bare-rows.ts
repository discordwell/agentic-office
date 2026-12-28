// Rows put under a list that do not look as its other rows do, as a script leaves them that writes values into empty
// cells: 1500 under 9,900.00, 0.1 under 15%, no lines and no fill where every row above has them. The figures are
// right, and anybody sees where the old list ended. Said once for a run of rows, whatever they lack.
import type { Finding } from "../check/index.ts";
import { isFilled, shownText } from "../../core/regions/index.ts";
import { cellWith } from "../../core/sml/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters } from "@agentic-office/types";
import { codeOf, numeric, plain } from "./book-columns.ts";
import { listed, placesOf } from "./book-places.ts";
import { putRows, rowsSaid, type PutRows } from "./book-put-rows.ts";
import type { BookLook } from "./look.ts";

export interface Pair {
  readonly cell: CellModel;
  /** The cells it should look like: of a new row's, those of its column in the list's last rows. */
  readonly above: readonly CellModel[];
}

/** What all of `cells` have alike; null where they differ. */
export function shared<T extends string | boolean | number | null>(cells: readonly CellModel[], of: (c: CellModel) => T): T | null {
  const all = new Set(cells.map(of));
  const [one = null] = all;
  return all.size === 1 ? one : null;
}

const pairsOf = ({ sheet, first, last, like }: PutRows): Pair[] =>
  Array.from({ length: last - first + 1 }, (_, k) => first + k).flatMap((row) =>
    sheet.cells.row(row).filter(isFilled).flatMap((cell): Pair[] => {
      const above = like.flatMap((r) => sheet.cells.get(r, cell.at.col) ?? []);
      return above.length < like.length ? [] : [{ cell, above }];
    }),
  );

const at = ({ at: { row, col } }: CellModel): string => `${columnLetters(col)}${row}`;

/** The first figure that shows otherwise than its column's do, `C10 shows 1500 and not 1,500.00`. */
function unformatted(model: WorkbookModel, pairs: readonly Pair[]): string | null {
  for (const { cell, above } of pairs) {
    const code = shared(above, (c) => codeOf(model, c));
    if (code === null || plain(code) || !plain(codeOf(model, cell)) || !numeric(model, cell)) continue;
    const [is, would] = [cell, cellWith(cell, { xf: above[0]?.xf ?? cell.xf })].map((c) => shownText(c, model).shown);
    if (is !== would) return `${at(cell)} shows "${is}" and would show "${would}" in the format of its column`;
  }
  return null;
}

/** What most of the new cells lack and all of those above, or beside them, have. */
export function lacks(model: WorkbookModel, pairs: readonly Pair[]): string[] {
  const xf = (c: CellModel) => model.styles.classOf(c.xf);
  const most = (is: (p: Pair) => boolean): boolean => pairs.filter(is).length * 2 > pairs.length;
  const face = (c: CellModel): string => `${xf(c)?.font.name ?? ""} ${xf(c)?.font.size ?? ""}`.trim();
  const other = pairs.filter(({ cell, above }) => ![null, "", face(cell)].includes(shared(above, face)));
  const [odd] = other;
  const [lined, filled] = [(c: CellModel) => xf(c)?.border ?? false, (c: CellModel) => xf(c)?.fill ?? null];
  return [
    ...(most(({ cell, above }) => shared(above, lined) === true && !lined(cell)) ? ["have no lines round them"] : []),
    ...(most(({ cell, above }) => shared(above, filled) !== null && filled(cell) === null) ? ["have no fill"] : []),
    ...(odd !== undefined && other.length * 2 > pairs.length ? [`are in ${face(odd.cell)}, not ${shared(odd.above, face) ?? ""}`] : []),
  ];
}

/** The cells of new rows that are locked on a protected sheet, where those of their column in the list's last rows are open. */
function locked(model: WorkbookModel, { sheet, first, last, like, cols: [left, right] }: PutRows): { readonly row: number; readonly col: number }[] {
  if (!sheet.protected) return [];
  const isOpen = (row: number, col: number): boolean => {
    const xf = sheet.cells.get(row, col)?.xf ?? sheet.rows.get(row)?.xf ?? sheet.cols.get(col)?.xf ?? null;
    return xf !== null && model.styles.xf(xf)?.protection.locked === false;
  };
  const cols = Array.from({ length: right - left + 1 }, (_, k) => left + k).filter((col) => like.every((row) => isOpen(row, col)));
  return Array.from({ length: last - first + 1 }, (_, k) => first + k).flatMap((row) => cols.filter((col) => !isOpen(row, col)).map((col) => ({ row, col })));
}

function finding(model: WorkbookModel, rows: PutRows): Finding[] {
  const pairs = pairsOf(rows);
  const shut = locked(model, rows);
  const [figure, without] = [unformatted(model, pairs), lacks(model, pairs)];
  if (pairs.length === 0 || (figure === null && without.length === 0 && shut.length === 0)) return [];
  const [end = 0] = rows.like;
  const one = rows.first === rows.last;
  const looks = [...(without.length === 0 ? [] : [`${one ? "its cells" : "their cells"} ${listed(without)}`]), ...(figure === null ? [] : [figure])];
  const seen = [
    ...(looks.length === 0 ? [] : [`new in the list and not in the look of its other rows: ${looks.join("; ")}`]),
    ...(shut.length === 0 ? [] : [`nobody can type in ${placesOf(shut)}: the sheet is protected, and ${shut.length === 1 ? "that cell is" : "those cells are"} locked, where the list's other rows are open there`]),
  ];
  return [{
    key: `barerows ${rows.sheet.name} ${rows.first}`,
    at: `sheet "${rows.sheet.name}", ${rowsSaid(rows)}`,
    seen: seen.join("; and "),
    fix: `Give ${one ? "its cells" : "their cells"} the ${looks.length === 0 ? "style" : "look"} of those of row ${end}, column by column (openpyxl: new._style = copy(old._style))`,
    rank: 2,
  }];
}

const said = (look: BookLook): (readonly [PutRows, Finding])[] =>
  putRows(look).filter((r) => r.where !== "under total").flatMap((r) => finding(look.now.model, r).map((f) => [r, f] as const));

export const bareRows = (look: BookLook): Finding[] => said(look).map(([, f]) => f);

/** The rows so named, whose days without a date's format are a part of it. */
export function inBareRows(look: BookLook): (sheet: SheetModel, row: number) => boolean {
  const rows = said(look).map(([r]) => r);
  return (sheet, row) => rows.some((r) => r.sheet === sheet && row >= r.first && row <= r.last);
}
