// The rows of a new table that total the rows above them are set apart as a reader expects: bold, under a rule of their
// own. So is a total among the rows, "Total income" under the figures it adds up, and the row that names what it adds
// up, "Income" with no figure beside it, is bold. In a table made like one of the document's, a total row looks as that
// table's does; where it has none, it is bold where its header row is, and has the rule where its lines are those a
// table of ao's own has.
import type { CellFinish } from "../revisions/write/index.ts";
import type { wAt } from "../revisions/write/xml.ts";
import { amountOf, isTotalled, saysTotal, sums } from "../totals.ts";
import { figureColumns } from "./table-finish.ts";

type W = ReturnType<typeof wAt>;
type Rows = readonly (readonly string[])[];

const labelOf = (row: readonly string[]): string => (row[0] ?? "").trim();

/** Whether `row` adds up one of the columns of the rows of `part`, two amounts or more of it. */
const adds = (part: Rows, row: readonly string[]): boolean =>
  row.some((cell, k) => k > 0 && sums(part.map((r) => amountOf(r[k] ?? "")), amountOf(cell), cell.includes("%")));

export interface Totalled {
  /** The rows, from 0, that total others. */
  readonly totals: readonly number[];
  /** Those that name what a total under them adds up, with no words but their label. */
  readonly names: readonly number[];
}

/**
 * The rows that total others: one that says so by its label and adds up the rows since the total before it; and the
 * last, by its label over a column of figures or by its figures alone (totals.ts).
 */
export function totalRows(rows: Rows, header: boolean): Totalled {
  const first = header ? 1 : 0;
  const totals: number[] = [];
  const names: number[] = [];
  let from = first;
  rows.forEach((row, i) => {
    if (i < first + 2) return;
    const adding = adds(rows.slice(from, i), row);
    if (!(adding && saysTotal(labelOf(row))) && !(i === rows.length - 1 && lastTotals(rows, header))) return;
    const [name, ...rest] = rows[from] ?? [];
    if (adding && rest.length > 1 && name?.trim() !== "" && rest.every((t) => t.trim() === "")) names.push(from);
    totals.push(i);
    from = i + 1;
  });
  return { totals, names };
}

function lastTotals(rows: Rows, header: boolean): boolean {
  const last = rows.at(-1) ?? [];
  const figures = figureColumns(rows, header).some((a, k) => a === "right" && amountOf(last[k] ?? "") !== null && (last[k] ?? "").trim() !== "");
  return figures && isTotalled(rows, header);
}

/** How a total row looks: bold or not, and each cell's borders, "" for none of its own. */
export interface TotalLook {
  readonly bold: boolean;
  readonly borders: string;
}

/** The rule over a total row, 1 pt, darker than the light lines of a new table. */
export const totalRule = (w: W): string =>
  `<${w.el("tcBorders")}><${w.el("top")} ${w.el("val")}="single" ${w.el("sz")}="8" ${w.el("space")}="0" ${w.el("color")}="7F7F7F"/></${w.el("tcBorders")}>`;

/** `cells` with the total rows in the look of a total, but a cell's own borders, and the rows that name them bold. */
export function withTotals(
  cells: readonly (readonly CellFinish[])[],
  { totals, names }: Totalled,
  look: TotalLook,
): CellFinish[][] {
  const bold = look.bold ? { bold: true as const } : {};
  return cells.map((row, i) => {
    if (names.includes(i)) return row.map((c) => ({ ...c, ...bold }));
    if (!totals.includes(i)) return [...row];
    return row.map((c) => ({ ...c, borders: c.borders === "" ? look.borders : c.borders, ...bold }));
  });
}
