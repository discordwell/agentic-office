// The columns that a sheet's values may come from, as they are written there: those of the lists (.csv, .tsv) that were
// given with the workbook, and those of the workbook as it was. Each under its heading, with
// what its values mean: a list tells by the rest of a column whether 04/12 is in April or in December.
import { readColumn, readList, type DayOrder, type ListCell, type ListRead, type ListSettings } from "../from-list/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { dateOfSerial } from "../../workbook/index.ts";
import type { Beside } from "./look.ts";
import { codeOf } from "./book-columns.ts";
import { once } from "./look.ts";

type List = ReturnType<Beside["lists"]>[number];
interface Days {
  readonly each: readonly (string | null)[];
  /** What comes first in them, the day or the month; null where each tells it itself, "unknown" where nothing does. */
  readonly order: DayOrder | "unknown" | null;
}
export interface GivenColumn {
  /** The list's file name; null for the workbook as it was. */
  readonly list: string | null;
  /** Its values as they are written, "" for none. */
  readonly raws: () => readonly string[];
  /** The number each stands for by the list's decimal mark, and the day, "2026-10-04"; null for none. */
  readonly numbers: () => readonly (number | null)[];
  readonly days: () => Days;
}
/** Each heading's columns, by its letters and digits alone: "acct_no" is "Acct No". */
export type Given = ReadonlyMap<string, readonly GivenColumn[]>;

export const headingKey = (heading: string): string => heading.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, "");

const PLAIN: ListSettings = { separator: null, order: null, decimal: null, header: true };

const isDay = (c: ListCell | null): boolean => c !== null && /yy/u.test(c.format ?? "");
const dayIn = (c: ListCell | null): string | null => (isDay(c) && typeof c?.value === "number" ? dateOfSerial(c.value, false) : null);
/** The days of a column, read again by the one order that all of them fit. */
function daysOf(cells: readonly (ListCell | null)[], notes: ListRead["columns"][number]["notes"], again: (order: DayOrder) => readonly (ListCell | null)[]): Days {
  const note = notes.find((n) => n.kind === "days");
  if (note === undefined) return { each: cells.map(dayIn), order: null };
  const [order, other] = note.reads;
  return order === undefined || other !== undefined ? { each: [], order: "unknown" } : { each: again(order).map(dayIn), order };
}

/** The columns of a list with headings; none for a file that is no such list. */
function ofList({ name: list, bytes }: List): (readonly [string, GivenColumn])[] {
  const usual = /\.csv$/iu.test(list) ? "comma" : "tab";
  const read = readList(bytes, usual, PLAIN);
  if (read === null || read.header === null) return [];
  const [from, by] = [read.header + 1, new Map<DayOrder, ListRead | null>()];
  const columnIn = (r: ListRead | null, k: number): readonly (ListCell | null)[] => (r?.rows ?? []).slice(from).map((row) => row[k] ?? null);
  const inOrder = (order: DayOrder): ListRead | null => {
    if (!by.has(order)) by.set(order, readList(bytes, usual, { ...PLAIN, order }));
    return by.get(order) ?? null;
  };
  return read.columns.flatMap(({ name, notes }, k) => {
    if (name === null) return [];
    const cells = columnIn(read, k);
    const column: GivenColumn = {
      list,
      raws: once(() => cells.map((c) => c?.raw.trim() ?? "")),
      numbers: once(() => cells.map((c) => (typeof c?.value === "number" && !isDay(c) ? c.value : null))),
      days: once(() => daysOf(cells, notes, (order) => columnIn(inOrder(order), k))),
    };
    return [[headingKey(name), column] as const];
  });
}

/** What a cell holds, as a list would write it. */
export function written(model: WorkbookModel, c: CellModel | null): string {
  if (c === null) return "";
  const v = c.formula === null ? c.input : c.cached;
  if (v?.kind === "text") return v.s.trim();
  if (v?.kind !== "number") return "";
  return formatKind(codeOf(model, c)) === "date" ? dateOfSerial(v.n, model.date1904) : String(v.n);
}

/** A column of a table: its heading, and its cells from the row `top` down, null for one that the sheet does not hold. */
export interface TableColumn {
  readonly sheet: SheetModel;
  readonly heading: string;
  readonly col: number;
  readonly top: number;
  readonly cells: () => readonly (CellModel | null)[];
}
/** Rows from the first of a run on in which the one that names its columns stands: a title or two may be above it. */
const LOOKED = 4;
/** The runs of filled rows of a sheet that have a row of headings, half its cells words or more, with that row and the last. */
function tablesIn(sheet: SheetModel): { readonly head: readonly CellModel[]; readonly top: number; readonly bottom: number }[] {
  const rows = sheet.cells.rowNumbers().filter((r) => sheet.cells.row(r).some(isFilled));
  const ends = rows.flatMap((r, k) => (rows[k + 1] === r + 1 ? [] : [k]));
  return ends.flatMap((end, n) => {
    const run = rows.slice((ends[n - 1] ?? -1) + 1, end + 1);
    for (const row of run.slice(0, Math.min(LOOKED, run.length - 1))) {
      const head = sheet.cells.row(row).filter(isFilled);
      if (head.length > 1 && head.filter((c) => c.input.kind === "text" && /\p{L}/u.test(c.input.s)).length * 2 >= head.length) return [{ head, top: row + 1, bottom: run.at(-1) ?? row }];
    }
    return [];
  });
}
export const tableColumns = (model: WorkbookModel): TableColumn[] =>
  model.sheets.flatMap((sheet) =>
    tablesIn(sheet).flatMap(({ head, top, bottom }) =>
      head.flatMap((h) => (h.input.kind !== "text" ? [] : [{
        ...{ sheet, heading: h.input.s.replace(/\s+/gu, " ").trim(), col: h.at.col, top },
        cells: once(() => Array.from({ length: bottom - top + 1 }, (_, k) => sheet.cells.get(top + k, h.at.col) ?? null)),
      }])),
    ),
  );

function ofBook(model: WorkbookModel): (readonly [string, GivenColumn])[] {
  return tableColumns(model).map(({ heading, cells }) => {
    const raws = once(() => cells().map((c) => written(model, c)));
    const read = (order: DayOrder | null): ReturnType<typeof readColumn> => readColumn(raws(), "point", { ...PLAIN, order });
    const plain = once(() => read(null));
    const column: GivenColumn = { list: null, raws, numbers: () => [], days: once(() => daysOf(plain().cells, plain().notes, (order) => read(order).cells)) };
    return [headingKey(heading), column] as const;
  });
}

/** The columns of the lists and of the workbook as it was, by heading. */
export function givenColumns(lists: readonly List[], was: WorkbookModel | null): Given {
  const all = [...lists.flatMap(ofList), ...(was === null ? [] : ofBook(was))];
  return new Map([...Map.groupBy(all, ([key]) => key)].map(([key, cs]) => [key, cs.map(([, c]) => c)] as const));
}
