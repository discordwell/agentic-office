// A column put beside a list or into it that does not look as its other columns do, as a script leaves one that writes a
// heading and values into empty cells: plain words at the end of a row of white headings on a dark fill, and figures with
// no lines beside cells that all have them. Said once for a run of columns.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, regionsOf } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { lacks, shared, type Pair } from "./book-bare-rows.ts";
import { codeOf, plain } from "./book-columns.ts";
import { nextKey, nextPeriods } from "./book-next-period.ts";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Headings of the list, and cells of a row of it, from which on the look they all share is the list's. */
const HEADINGS = 3;
const BESIDE = 2;

interface PutCols {
  readonly sheet: SheetModel;
  readonly first: number;
  readonly last: number;
  /** The columns of the list that were there before, the nearest first. */
  readonly like: readonly number[];
  readonly heading: number;
  readonly data: readonly number[];
  /** The last row of the list, its total's where it has one. */
  readonly foot: number;
}

function putOn(was: WorkbookModel, old: SheetModel, now: WorkbookModel, sheet: SheetModel): PutCols[] {
  if (sheet.kind !== "worksheet") return [];
  const rows = rowsNow(old, sheet);
  const cols = colsNow(old, sheet, rows).now;
  const from = new Map([...cols].map(([o, n]) => [n, o] as const));
  return regionsOf(old, was).flatMap((r): PutCols[] => {
    const heading = r.source === "form" || r.headerRow === null ? undefined : rows.now.get(r.headerRow);
    const stand = Array.from({ length: r.data.last - r.data.first + 1 }, (_, k) => rows.now.get(r.data.first + k)).flatMap((x) => x ?? []);
    // A list that was to be filled in has its rows now.
    const filled = stand.length < BESIDE && heading !== undefined ? regionsOf(sheet, now).find((n) => n.headerRow === heading)?.data : undefined;
    const data = filled === undefined ? stand : Array.from({ length: filled.last - filled.first + 1 }, (_, k) => filled.first + k);
    const own = Array.from({ length: r.range.right - r.range.left + 1 }, (_, k) => cols.get(r.range.left + k)).flatMap((x) => x ?? []);
    if (heading === undefined || own.length < HEADINGS || data.length < BESIDE) return [];
    const holds = (row: number, col: number): boolean => { const c = sheet.cells.get(row, col); return c !== undefined && isFilled(c); };
    /** Whether the list had something in this column: another one below it may have. */
    const stood = (col: number | undefined): boolean => col !== undefined && Array.from({ length: r.range.bottom - r.range.top + 1 }, (_, k) => old.cells.get(r.range.top + k, col)).some((c) => c !== undefined && isFilled(c));
    const isNew = (col: number): boolean => !stood(from.get(col)) && sheet.cols.get(col)?.hidden !== true && sheet.cells.get(heading, col)?.input.kind === "text" && data.filter((row) => holds(row, col)).length * 2 >= data.length;
    return own.flatMap((col): PutCols[] => {
      let last = col;
      while (isNew(last + 1)) last++;
      const like = own.toSorted((a, b) => Math.abs(a - col) - Math.abs(b - col) || a - b);
      const foot = Math.max(...data, ...(r.totalRow === null ? [] : [rows.now.get(r.totalRow) ?? 0]));
      return last === col ? [] : [{ sheet, first: col + 1, last, like, heading, data, foot }];
    });
  });
}

/** What the heading lacks that every other heading of the list has. */
function headingLacks(model: WorkbookModel, { sheet, first, heading, like }: PutCols): string[] {
  const cell = sheet.cells.get(heading, first);
  const others = like.flatMap((col) => sheet.cells.get(heading, col) ?? []);
  const xf = (c: CellModel) => model.styles.classOf(c.xf);
  if (cell === undefined || others.length < HEADINGS) return [];
  const [fill, bold] = [shared(others, (c) => xf(c)?.fill ?? null), shared(others, (c) => xf(c)?.font.bold ?? false)];
  return [...(fill !== null && (xf(cell)?.fill ?? null) === null ? ["has no fill"] : []), ...(bold === true && xf(cell)?.font.bold !== true ? ["is not bold"] : [])];
}

/** What most cells of a column hold; a formula whose value the file has not is taken for a figure. */
function holdsMostly(cells: readonly CellModel[]): "figures" | "words" {
  const figures = cells.filter((c) => (c.formula === null ? c.input.kind === "number" : c.cached === null || c.cached.kind === "number"));
  return figures.length * 2 > cells.length ? "figures" : "words";
}

function finding(model: WorkbookModel, put: PutCols): Finding[] {
  const { sheet, first, last, like, heading, data, foot } = put;
  const at = (row: number, col: number): CellModel | undefined => sheet.cells.get(row, col);
  const pairs = data.flatMap((row): Pair[] => {
    // All of the row's other cells: a fill that some of them have marks what is typed in, or a column of its own.
    const [cell, above] = [at(row, first), like.flatMap((col) => at(row, col) ?? [])];
    return cell === undefined || !isFilled(cell) || above.length < BESIDE ? [] : [{ cell, above }];
  });
  const [head, cells] = [headingLacks(model, put), lacks(model, pairs)];
  if (head.length + cells.length === 0) return [];
  const one = first === last;
  const cols = Array.from({ length: last - first + 1 }, (_, k) => first + k);
  const holds = (col: number): string => holdsMostly(data.flatMap((row) => at(row, col) ?? []));
  const cellsOf = (col: number): string => formatA1({ top: heading, bottom: foot, left: col, right: col }, null).replace(":", " to ");
  // A column of the same kind has the alignment; its number format is its own, as a share's 0% would make a price 2050%.
  const from = cols.map((col, k) => `${cellsOf(col)} ${k === 0 ? "the font, fill, lines and alignment" : "those"} of ${cellsOf(like.find((x) => holds(x) === holds(col)) ?? like[0] ?? col)}`);
  const isLong = (c: CellModel): boolean => plain(codeOf(model, c)) && (c.formula === null ? c.input.kind === "number" && !Number.isInteger(c.input.n) : c.cached?.kind !== "number" || !Number.isInteger(c.cached.n));
  const unformatted = cols.some((col) => holds(col) === "figures" && data.some((row) => { const c = at(row, col); return c !== undefined && isLong(c); }));
  return [
    {
      ...{ key: `barecols ${sheet.name} ${first}`, at: `sheet "${sheet.name}", ${one ? `column ${columnLetters(first)}` : `columns ${columnLetters(first)} to ${columnLetters(last)}`}`, rank: 2 },
      seen: `new beside the list and not in the look of its other columns: ${[...(head.length === 0 ? [] : [`${one ? "its heading" : "the first heading"} ${listed(head)}`]), ...(cells.length === 0 ? [] : [`${one ? "its cells" : "their cells"} ${listed(cells)}`])].join("; ")}`,
      fix: `Give ${listed(from)}, row by row (openpyxl: copy(old.font) and so on)${unformatted ? ", and a number format that fits what stands there" : ""}`,
    },
  ];
}

/** The new columns without the look of those beside them; one that is a sheet's next month is named as that alone. */
export function bareCols(look: BookLook): Finding[] {
  const { was, now } = look;
  if (was === null) return [];
  const next = nextPeriods(look);
  const isNext = ({ sheet, first }: PutCols): boolean => next.some((f) => f.key === nextKey(sheet.name, first));
  return [...next, ...[...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => putOn(was.model, old, now.model, sheet).filter((p) => !isNext(p)).flatMap((p) => finding(now.model, p)))];
}
