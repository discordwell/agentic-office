// Totals that leave out a row of their own list: one a change made to count fewer rows than it did, one that counts fewer
// than the others of its row, and one a save would name (ao/xlsx/part-totals.ts), as where a script wrote a row under
// what it added up first. The figure looks right, and nothing on the sheet shows that it is not.
import { rowsNow, saysBalance, saysTotal, sheetsNow, stuckCells, wordsBeside, type Finding } from "@agentic-office/service/ao/check";
import { leavesFigures, shortTotals } from "@agentic-office/service/ao/xlsx";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import { cellsOn, placesOf } from "./book-places.ts";
import { once, type BookLook } from "./parts.ts";

/** The functions that make one figure of a list. */
const TOTALS = new Set(["SUM", "SUBTOTAL", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN"]);

type Rows = Pick<Area, "top" | "bottom">;
/** How it is known that the rows are of the list. */
type Why = "before" | "beside" | "above" | "begins";

interface Short {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  /** The range it takes, on the sheet of the list, and the rows of the whole list. */
  readonly on: SheetModel;
  readonly takes: Area;
  readonly rows: Rows;
  readonly why: Why;
  /** Whether it had another label when it took more rows: "Total" then, and "Best five" now. */
  readonly renamed?: boolean;
}
export interface Total {
  readonly cell: CellModel;
  readonly name: string;
  readonly on: SheetModel;
  readonly takes: Area;
}

/** What a cell adds up, where it is one function over one range. */
export function totalIn(model: WorkbookModel, sheet: SheetModel, cell: CellModel | undefined): Total | null {
  const { functions = [], refs = [] } = cell?.formula ?? {};
  const [[name = "", second], [ref, more]] = [functions, refs];
  if (cell === undefined || second !== undefined || more !== undefined || !TOTALS.has(name) || ref?.kind !== "range") return null;
  const on = ref.sheet === null ? sheet : model.sheets.find((s) => s.key === ref.sheet);
  return on === undefined ? null : { cell, name, on, takes: ref.range };
}

/** Whether a total takes a part of the rows, from their first or to their last. */
const partOf = (t: Rows, rows: Rows): boolean =>
  t.top >= rows.top && t.bottom <= rows.bottom && (t.top === rows.top) !== (t.bottom === rows.bottom);

/** The first word of a column above a row: what the column is. */
function headOf(sheet: SheetModel, { row, col }: CellModel["at"]): string {
  for (const r of sheet.cells.rowNumbers()) {
    const input = r < row ? sheet.cells.get(r, col)?.input : undefined;
    if (input?.kind === "text") return input.s;
  }
  return "";
}

const cellsOf = (sheet: SheetModel): CellModel[] => sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter((c) => c.formula !== null));

/** The totals that took rows in the old file which still stand and which they take no more. */
function fewerThanBefore(was: WorkbookModel, now: WorkbookModel, sheets: ReadonlyMap<SheetModel, SheetModel>, rowIn: (old: SheetModel, row: number) => number | undefined): Short[] {
  return [...sheets].flatMap(([old, sheet]) =>
    cellsOf(old).flatMap((c): Short[] => {
      const had = totalIn(was, old, c);
      const row = had === null ? undefined : rowIn(old, c.at.row);
      const has = had === null || row === undefined ? null : totalIn(now, sheet, sheet.cells.get(row, c.at.col));
      if (had === null || has === null || had.name !== has.name || sheets.get(had.on) !== has.on || had.takes.left !== has.takes.left || had.takes.right !== has.takes.right) return [];
      const [top, bottom] = [rowIn(had.on, had.takes.top), rowIn(had.on, had.takes.bottom)];
      if (top === undefined || bottom === undefined || !partOf(has.takes, { top, bottom }) || headOf(old, c.at) !== headOf(sheet, has.cell.at)) return [];
      return [{ sheet, cell: has.cell, on: has.on, takes: has.takes, rows: { top, bottom }, why: "before", renamed: wordsBeside(old, c.at) !== wordsBeside(sheet, has.cell.at) }];
    }),
  );
}

/** The totals that take fewer rows of their column than most others of their row do. */
function fewerThanBeside(model: WorkbookModel): Short[] {
  return model.sheets.flatMap((sheet) => {
    const own = cellsOf(sheet).flatMap((c) => totalIn(model, sheet, c) ?? []).filter((t) => t.on === sheet && t.takes.left === t.cell.at.col && t.takes.right === t.cell.at.col && t.takes.bottom < t.cell.at.row);
    return [...Map.groupBy(own, (t) => `${t.cell.at.row} ${t.name}`).values()].flatMap((of) => {
      const [most = []] = [...Map.groupBy(of, (t) => `${t.takes.top}:${t.takes.bottom}`).values()].toSorted((a, b) => b.length - a.length);
      const [rows] = most.map((t) => t.takes);
      if (rows === undefined || most.length < 2 || most.length * 2 <= of.length) return [];
      return of.filter((t) => partOf(t.takes, rows)).map((t): Short => ({ sheet, cell: t.cell, on: sheet, takes: t.takes, rows, why: "beside" }));
    });
  });
}

/** Those a save would name, where the rows are in one place: the last of the list, or the first. */
function fewerThanList(model: WorkbookModel): Short[] {
  return shortTotals(model).flatMap(({ sheet, row, cols, takes, rows }) =>
    partOf(takes, rows)
      ? cols.flatMap((col): Short[] => {
          const t = totalIn(model, sheet, sheet.cells.get(row, col));
          return t === null || t.on !== sheet ? [] : [{ sheet, cell: t.cell, on: sheet, takes: t.takes, rows, why: takes.top === rows.top ? "above" : "begins" }];
        })
      : [],
  );
}

/** A label of what a total takes on purpose, and what it does not: "Total without the barn", "Total, first 4". */
const CHOSEN = /\d|(?<!\p{L})(?:excl\p{L}*|without|before|except|less|net|of|for|from|to|ohne|vor|sans|hors|avant|sin|antes|senza|prima|first|last|top|only|other|others)(?!\p{L})/iu;

/** Whether a row goes on with the list whose last counted row is `like`: a name where that has one, and in the total's columns what that holds there. */
function goesOn(sheet: SheetModel, row: number, like: number, cols: readonly number[]): boolean {
  const name = sheet.cells.row(like).find(isFilled);
  const own = name === undefined ? undefined : sheet.cells.get(row, name.at.col);
  if (name === undefined || own?.input.kind !== name.input.kind || !isFilled(own) || sheet.cells.row(row).find(isFilled) !== own) return false;
  if (own.input.kind === "text" && saysTotal(own.input.s)) return false;
  return cols.every((col) => {
    const [a, b] = [sheet.cells.get(like, col), sheet.cells.get(row, col)];
    return a !== undefined && b !== undefined && (a.formula === null ? b.formula === null && a.input.kind === "number" && b.input.kind === "number" : a.formula.relative === b.formula?.relative);
  });
}

/**
 * The totals of a row named for a total that end above the last rows of the list right over them. Under them may stand
 * more rows named so, "Still owed" and "Paid so far", where the table's reader takes one of those for its total.
 */
function endsAbove(model: WorkbookModel): Short[] {
  return model.sheets.flatMap((sheet) => {
    const own = cellsOf(sheet).flatMap((c) => totalIn(model, sheet, c) ?? []).filter((t) => t.on === sheet && t.takes.left === t.cell.at.col && t.takes.right === t.cell.at.col && t.takes.bottom < t.cell.at.row - 1);
    return [...Map.groupBy(own, (t) => `${t.cell.at.row} ${t.takes.top}:${t.takes.bottom}`).values()].flatMap((of): Short[] => {
      const [t] = of;
      if (t === undefined) return [];
      const { row } = t.cell.at;
      const label = sheet.cells.row(row).find(isFilled);
      const words = label?.input.kind === "text" ? label.input.s : "";
      const out = Array.from({ length: row - 1 - t.takes.bottom }, (_, k) => t.takes.bottom + 1 + k);
      const cols = of.map((x) => x.cell.at.col);
      const like = of.length > 1 || sheet.cells.get(t.takes.bottom, t.takes.left)?.formula != null;
      if (!like || !saysTotal(words) || CHOSEN.test(words) || out.length > t.takes.bottom - t.takes.top || !out.every((r) => goesOn(sheet, r, t.takes.bottom, cols))) return [];
      return of.map((x) => ({ sheet, cell: x.cell, on: sheet, takes: x.takes, rows: { top: x.takes.top, bottom: row - 1 }, why: "above" }));
    });
  });
}

/** The other formulas that take the same rows of the list, as a sum of those marked "Yes" does. */
const endTheSame = (model: WorkbookModel, { on, takes }: Short, said: ReadonlySet<CellModel>): CellModel[] =>
  cellsOf(on).filter((c) => {
    const ranges = (c.formula?.refs ?? []).flatMap((r) => (r.kind === "range" ? [r] : []));
    return !said.has(c) && ranges.length > 0 && ranges.every((r) => (r.sheet === null || model.sheets.find((s) => s.key === r.sheet) === on) && r.range.top === takes.top && r.range.bottom === takes.bottom);
  });

const leftOut = ({ takes, rows }: Short): Rows => (takes.top === rows.top ? { top: takes.bottom + 1, bottom: rows.bottom } : { top: rows.top, bottom: takes.top - 1 });

/** Whether a sum begins after the balance that its list opens with, and is by its own label none: "Change since 1 January". */
const afterBalance = (t: Short): boolean =>
  t.on.cells.row(leftOut(t).top).some(({ input }) => input.kind === "text" && saysBalance(input.s)) && !saysBalance(wordsBeside(t.sheet, t.cell.at));

/** The formula with its range over the whole list. */
function mended({ cell, rows }: Short): string {
  const { stored = "", refs = [] } = cell.formula ?? {};
  const [start, end] = refs[0]?.span ?? [0, 0];
  const [from = "", to = ""] = stored.slice(start, end).split(":");
  return `=${stored.slice(0, start)}${from.replace(/\d+$/u, String(rows.top))}:${to.replace(/\d+$/u, String(rows.bottom))}${stored.slice(end)}`;
}

function finding(model: WorkbookModel, of: readonly Short[]): Finding[] {
  const [t] = of;
  if (t === undefined) return [];
  const { sheet, cell, on, takes, why } = t;
  const many = of.length > 1;
  const out = leftOut(t);
  const row = out.top === out.bottom ? `row ${out.top}` : `rows ${out.top} to ${out.bottom}`;
  const at = `${columnLetters(cell.at.col)}${cell.at.row}`;
  const known: Readonly<Record<Why, string>> = {
    before: `which ${many ? "they" : "it"} counted before`,
    beside: `which the other totals of ${many ? "their" : "its"} row count`,
    above: `right above ${many ? "them" : "it"}`,
    begins: "where the list begins",
  };
  const too = why === "above" ? endTheSame(model, t, new Set(of.map((x) => x.cell))).map((c) => c.at) : [];
  const range = many ? `rows ${takes.top} to ${takes.bottom}${on === sheet ? "" : ` of ${on.name}`}` : formatA1(takes, on === sheet ? null : on.name);
  return [{
    key: `shorttotal ${sheet.name} ${at}`,
    at: cellsOn(sheet.name, of.map((x) => x.cell.at)),
    seen: `${many ? "total" : "totals"} ${range} and ${many ? "leave" : "leaves"} out ${row}, ${known[why]}${too.length === 0 ? "" : `; ${placesOf(too)} ${too.length === 1 ? "ends" : "end"} there too`}`,
    fix: `Make ${many ? `${at} \`${mended(t)}\`, and the others so` : `it \`${mended(t)}\``}, or say in your reply why ${row} ${out.top === out.bottom ? "is" : "are"} not counted`,
    rank: 1,
  }];
}

/** Those of a workbook by itself, a cell once. */
const alone = (model: WorkbookModel): Short[] => [...fewerThanBeside(model), ...fewerThanList(model), ...endsAbove(model)].filter((t) => leavesFigures(t.on, t.takes, t.rows));

/**
 * The totals that leave out rows of their list and did not in the old file. Rows the change put in, and formulas left
 * behind by rows that moved, are named as such.
 */
export function shortSums({ was, now }: BookLook): Finding[] {
  const sheets = was === null ? new Map<SheetModel, SheetModel>() : sheetsNow(was.model, now.model);
  const maps = new Map([...sheets].map(([old, sheet]) => [old, once(() => rowsNow(old, sheet).now)] as const));
  const rowIn = (old: SheetModel, row: number): number | undefined => maps.get(old)?.().get(row);
  const before = was === null ? [] : fewerThanBefore(was.model, now.model, sheets, rowIn).filter((t) => leavesFigures(t.on, t.takes, t.rows));
  // A list may well begin with lines that are no part of its total. A sum begun too late, beside a file as it was, leaves out one.
  const late = (t: Short): boolean => was !== null && leftOut(t).top === leftOut(t).bottom;
  const found = alone(now.model).filter((t) => t.why !== "begins" || (late(t) && !afterBalance(t)));
  if (before.length + found.length === 0) return [];
  const renamed = new Set(before.filter((t) => t.renamed).map((t) => t.cell));
  const had = was === null || found.length === 0 ? [] : alone(was.model);
  const stuck = was === null ? new Set<CellModel>() : stuckCells(was, now);
  const olds = new Map([...sheets].map(([old, sheet]) => [sheet, old] as const));
  const fresh = found.filter((t) => {
    const old = olds.get(t.sheet);
    if (old === undefined) return true;
    const stood = new Set(maps.get(old)?.().values());
    const { top, bottom } = leftOut(t);
    const put = Array.from({ length: bottom - top + 1 }, (_, k) => top + k).some((r) => !stood.has(r));
    return !put && !had.some((h) => h.sheet === old && h.cell.at.col === t.cell.at.col && (rowIn(old, h.cell.at.row) ?? t.cell.at.row) === t.cell.at.row);
  });
  const each = [...new Map([...fresh.toReversed(), ...before.toReversed()].map((t) => [t.cell, t] as const)).values()].filter((t) => !stuck.has(t.cell) && !renamed.has(t.cell));
  return [...Map.groupBy(each.toSorted((a, b) => a.cell.at.row - b.cell.at.row || a.cell.at.col - b.cell.at.col), (t) =>
    [t.sheet.key, t.cell.at.row, t.on.key, t.takes.top, t.takes.bottom, t.rows.top, t.rows.bottom, t.why].join("|"),
  ).values()].flatMap((of) => finding(now.model, of));
}
