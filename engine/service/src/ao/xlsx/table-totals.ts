// A total that stands among the rows of a table, where a formula over the column, =SUM(Harvest[Kilos]), counts it with
// the rows it adds: what is wrong, and the line that puts it right. A save makes a last row of texts and formulas the
// table's totals row (core/sheet-ops/totals-row.ts); left here are one with a figure typed in it, one between the
// rows, and one the file came with, which is named only where a formula counts it.
import { columnRead, lastRowTotals, oneFigure, totalsFrom, type OneFigure } from "../../core/sheet-ops/index.ts";
import { printStructured } from "../../core/formula/structured.ts";
import type { CellModel, SheetModel, TableModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, quoteSheet } from "@agentic-office/types";
import { labelsTotal } from "./joins-why.ts";

export interface TableTotal {
  readonly sheet: SheetModel;
  readonly table: TableModel;
  readonly row: number;
  /** The total's cells, "D6". */
  readonly cells: readonly string[];
  /** The cells that count it with the rows it adds, "Sums!B2". */
  readonly readers: readonly string[];
  readonly seen: string;
  readonly how: string;
}

/** SUBTOTAL's number for each function: it leaves out the cells of its range that are SUBTOTALs. */
const CODE: Readonly<Record<string, number>> = { AVERAGE: 1, COUNT: 2, COUNTA: 3, MAX: 4, MIN: 5, SUM: 9 };
/** Readers named one by one; past this many they are counted. */
const NAMED = 3;

const a1 = (c: CellModel): string =>
  formatA1({ top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col }, null);
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
const firstRow = (t: TableModel): number => t.range.top + (t.header ? 1 : 0);
const within = (t: TableModel, c: CellModel): boolean => c.at.col >= t.range.left && c.at.col <= t.range.right;
const cents = (n: number): number => Math.round(n * 100);
const valueOf = (c: CellModel | undefined): number =>
  c?.input.kind === "number" ? c.input.n : c?.cached?.kind === "number" ? c.cached.n : 0;

interface Reader {
  readonly cell: CellModel;
  readonly at: string;
  readonly figure: OneFigure;
}

/** The formulas of the workbook that make one figure of a table's column, each with that column's place. */
function readersOf(model: WorkbookModel, t: TableModel, on: SheetModel): (Reader & { readonly k: number })[] {
  return model.sheets.flatMap((s) =>
    [...s.cells.rowNumbers()].flatMap((row) =>
      s.cells.row(row).flatMap((cell) => {
        const [ref] = cell.formula?.refs ?? [];
        const k = ref === undefined ? null : columnRead(t, ref, cell.at);
        const figure = k === null || cell.formula === null ? null : oneFigure(cell.formula);
        const at = s.key === on.key ? a1(cell) : `${quoteSheet(s.name)}!${a1(cell)}`;
        return k === null || figure === null ? [] : [{ cell, at, figure, k }];
      }),
    ),
  );
}

/** The figures typed in the table's last row that are the sums of the rows above, where its label says a total. */
function typedSums(s: SheetModel, t: TableModel): CellModel[] {
  const { bottom } = t.range;
  const first = firstRow(t);
  if (t.totals || bottom - first < 2 || !labelsTotal(s, bottom, t.range)) return [];
  return s.cells.row(bottom).filter((c) => {
    if (!within(t, c) || c.input.kind !== "number" || c.input.n === 0) return false;
    let sum = 0;
    for (let row = first; row < bottom; row++) sum += valueOf(s.cells.get(row, c.at.col));
    return cents(sum) === cents(c.input.n);
  });
}

/** `=SUM(Harvest[Kilos])` for the total in the cell, over the rows' range where it names the column already. */
function byName(t: TableModel, c: CellModel): string {
  const column = t.columns[c.at.col - t.range.left]?.name ?? "";
  const named = `${t.name}${printStructured({ item: "data", column, toColumn: null })}`;
  const [ref] = c.formula?.refs ?? [];
  if (c.formula === null || ref === undefined) return `=SUM(${named})`;
  const rows = { top: firstRow(t), bottom: c.at.row - 1, left: c.at.col, right: c.at.col };
  const { stored } = c.formula;
  return `=${stored.slice(0, ref.span[0])}${ref.kind === "structured" ? formatA1(rows, null) : named}${stored.slice(ref.span[1])}`;
}

/** What makes the table's last row its totals row: its figures written as formulas, or, with none, one of its totals. */
function asTotalsRow(t: TableModel, sums: readonly CellModel[], typed: readonly CellModel[]): string {
  const added = typed.length === 0 ? sums.slice(0, 1) : sums.filter((c) => typed.includes(c));
  const other = typed.filter((c) => !sums.includes(c)).map(a1);
  const lines = [
    ...added.map((c) => `${a1(c)} as ${byName(t, c)}`),
    ...(other.length === 0 ? [] : [`${listed(other)} as ${other.length === 1 ? "a formula" : "formulas"}, or empty`]),
  ];
  return `write ${listed(lines)}, and the save makes the row the table's totals row`;
}

/** What keeps a total between the rows out of the formulas that count it. */
function asSubtotals(sums: readonly CellModel[], readers: readonly Reader[], row: number): string {
  const lines = [...sums.map((cell) => ({ cell, at: a1(cell) })), ...readers].flatMap(({ cell, at }) => {
    const f = cell.formula;
    const figure = f === null ? null : oneFigure(f);
    if (f === null || figure === null || figure.passesOver) return [];
    const code = CODE[figure.name];
    return [code === undefined ? null : `${at} as =SUBTOTAL(${code},${f.stored.slice(...figure.of.span)})`];
  });
  return lines.includes(null) || lines.length > NAMED * 2
    ? `move row ${row} out of the table's rows`
    : `write ${listed(lines.flatMap((l) => l ?? []))}, which leaves out the rows that are SUBTOTALs themselves`;
}

type Counting = Reader & { readonly k: number };

/** Whether the formula counts the total in the cell: it reads its column, and one of the two is no SUBTOTAL. */
const counts = (t: TableModel, r: Counting, c: CellModel): boolean =>
  r.k === c.at.col - t.range.left &&
  r.cell !== c &&
  !(r.figure.passesOver && c.formula !== null && oneFigure(c.formula)?.passesOver === true);

function whoCounts(ats: readonly string[]): string {
  if (ats.length === 0) return "a formula over its columns counts";
  if (ats.length > NAMED) return `${ats[0] ?? ""} and ${ats.length - 1} more formulas count`;
  return `${listed(ats)} ${ats.length === 1 ? "counts" : "count"}`;
}

/** Each data row of the table with totals in it, and those cells. */
function totalRows(s: SheetModel, t: TableModel, typed: readonly CellModel[]): (readonly [number, CellModel[]])[] {
  const out: (readonly [number, CellModel[]])[] = [];
  for (let row = firstRow(t) + 1; row <= t.range.bottom - (t.totals ? 1 : 0); row++) {
    const sums = s.cells
      .row(row)
      .filter((c) => within(t, c) && (typed.includes(c) || totalsFrom(s, t, c) !== null));
    if (sums.length > 0) out.push([row, sums]);
  }
  return out;
}

function totalsOf(model: WorkbookModel, s: SheetModel, t: TableModel): TableTotal[] {
  const typed = typedSums(s, t);
  const rows = totalRows(s, t, typed);
  if (rows.length === 0) return [];
  const readers = readersOf(model, t, s);
  return rows.flatMap(([row, sums]): TableTotal[] => {
    const by = readers.filter((r) => sums.some((c) => counts(t, r, c)));
    const whole = row === t.range.bottom && (typed.length > 0 || lastRowTotals(s, t) !== null);
    if (by.length === 0 && !whole) return [];
    const read = by.length === 0 ? sums : sums.filter((c) => by.some((r) => counts(t, r, c)));
    const ats = by.map((r) => r.at);
    const figures = s.cells
      .row(row)
      .filter((c) => within(t, c) && c.formula === null && c.input.kind !== "text" && c.input.kind !== "empty");
    return [
      {
        ...{ sheet: s, table: t, row, cells: read.map(a1), readers: ats },
        seen: `row ${row} is a total inside table ${t.name}, so ${whoCounts(ats)} it with the rows it adds`,
        how: whole ? asTotalsRow(t, sums, figures) : asSubtotals(read, by, row),
      },
    ];
  });
}

/** The totals inside the workbook's tables: those a formula counts, and a table's last row that is one. */
export function tableTotals(model: WorkbookModel): TableTotal[] {
  return model.sheets.flatMap((s) => s.tables.flatMap((t) => totalsOf(model, s, t)));
}

/** Those a save brought: in a table that had none, or counted by more formulas than before. */
export function newTableTotals(before: WorkbookModel, after: WorkbookModel): TableTotal[] {
  const had = new Map(tableTotals(before).map((x) => [x.table.part, x.readers.length] as const));
  return tableTotals(after).filter((x) => x.readers.length > (had.get(x.table.part) ?? -1));
}

/** The receipt's line on one. */
export const totalLine = (x: TableTotal): string => `${x.sheet.name} ${x.seen}: ${x.how}`;

/** The sheet file's line on each that a formula counts. */
export function countedLines(model: WorkbookModel, s: SheetModel): string[] {
  const counted = s.tables.flatMap((t) => totalsOf(model, s, t)).filter((x) => x.readers.length > 0);
  return counted.map((x) => `# ${x.seen}: ${x.how}`);
}
