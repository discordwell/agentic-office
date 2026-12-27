// A new count, sum or lookup that reads a list from its first row and stops short of its last: `SUMIF(C2:C8, …)` over a
// list that goes on to row 11. The rows under it are in none of the figures. Where other formulas read those rows, the
// list is read in parts on purpose, and a range that holds one end and moves the other on with its row counts what there
// is so far, or what is still to come. A last row of another kind, with a remark where the others have a figure, and one
// that a formula of the old file stopped above too, are left out on purpose, and so are the rows after the "First ten"
// and those of a ledger's next year. A plain total under its own list is said by book-short-totals.ts.
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { inner, Places } from "../../core/calc/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { isTotal } from "./book-list-rows.ts";
import { callsIn, type Call } from "./book-lookups.ts";
import { saysPart, wordsBeside, wordsOver, yearsOf } from "./label-says.ts";
import type { Finding } from "./things.ts";

/** By which argument each function is given the column it goes through. */
const COLUMN: Readonly<Record<string, number>> = { SUMIF: 0, COUNTIF: 0, AVERAGEIF: 0, SUMIFS: 1, AVERAGEIFS: 1, COUNTIFS: 0, MAXIFS: 1, MINIFS: 1, VLOOKUP: 1, MATCH: 1, XLOOKUP: 1 };
const LOOKS = /(?:LOOKUP|MATCH|IFS?)\(/iu;
/** Rows read at least. */
const LEAST = 3;

/** The last row of the list that goes on under `bottom` in the same column, with cells of the same kind; `bottom` where it ends there. */
function endOf(s: SheetModel, { top, bottom, left }: RangeAt): number {
  const kind = (row: number): string | null => {
    const c = s.cells.get(row, left);
    return c === undefined || !isFilled(c) || isTotal(s, row) ? null : c.formula !== null ? "formula" : c.input.kind;
  };
  const own = kind(bottom);
  // The list's columns are those filled beside it: other lists may stand on the same rows, and a note under it has one cell.
  let [from, to] = [left, left];
  const holds = (row: number, col: number): boolean => {
    const c = s.cells.get(row, col);
    return c !== undefined && isFilled(c);
  };
  while (from > 1 && holds(bottom, from - 1)) from--;
  while (holds(bottom, to + 1)) to++;
  const full = (row: number): number => s.cells.row(row).filter((c) => c.at.col >= from && c.at.col <= to && isFilled(c)).length;
  const usual = full(bottom);
  // A row with a remark in a column where the rows read have figures is of another kind.
  const typed = (row: number, col: number): boolean => s.cells.get(row, col)?.input.kind === "text" && s.cells.get(row, col)?.formula === null;
  const figures = (col: number): boolean => {
    const filled = Array.from({ length: bottom - top + 1 }, (_, k) => top + k).filter((row) => holds(row, col));
    return filled.length > 1 && !filled.some((row) => typed(row, col));
  };
  const isApart = (row: number): boolean => s.cells.row(row).some(({ at: { col } }) => col >= from && col <= to && typed(row, col) && figures(col));
  let end = bottom;
  while (own !== null && kind(end + 1) === own && full(end + 1) * 2 > usual && !isApart(end + 1)) end++;
  return end;
}
/** Whether a range begins where its list does: under a heading, or under nothing. */
function beginsList(s: SheetModel, { top, left }: RangeAt): boolean {
  const [first, over] = [s.cells.get(top, left), top < 2 ? undefined : s.cells.get(top - 1, left)];
  if (over === undefined || !isFilled(over)) return true;
  const head = s.cells.row(top - 1).filter(isFilled);
  return head.every((c) => c.input.kind === "text" && c.formula === null) && (first?.input.kind !== "text" || s.cells.row(top).some((c) => isFilled(c) && c.input.kind !== "text"));
}

type SheetsByKey = ReadonlyMap<SheetModel["key"], SheetModel>;

interface Read {
  readonly c: Call;
  readonly line: RangeAt;
}
/** What tells whether a read is one of a run, each a row longer or shorter than the one beside it: by its $, or by the others that a script wrote without any. */
function runsOf(all: readonly Read[]): (r: Read) => boolean {
  const likeKey = ({ c, line }: Read): string => `${c.cell.at.sheet} ${c.name} ${line.sheet} ${line.left}`;
  const alike = Map.groupBy(all, likeKey);
  const held = ({ c, line }: Read): boolean =>
    c.cell.formula?.refs.some((ref) => ref.kind === "range" && ref.range.left === line.left && ref.range.top === line.top && ref.range.bottom === line.bottom && ref.absolute[0] !== ref.absolute[2]) === true;
  const steps = (a: Read, b: Read): boolean => {
    const [rows, columns] = [b.c.cell.at.row - a.c.cell.at.row, b.c.cell.at.col - a.c.cell.at.col];
    const by = rows === 0 ? columns : columns === 0 ? rows : 0;
    const [top, bottom] = [b.line.top - a.line.top, b.line.bottom - a.line.bottom];
    return by !== 0 && ((top === 0 && bottom === by) || (bottom === 0 && top === by));
  };
  return (r) => held(r) || alike.get(likeKey(r))?.some((o) => steps(r, o)) === true;
}

/** Every read of one column of a list. */
function readsOf(model: WorkbookModel): Read[] {
  const places = new Places(model);
  const lineOf = (c: Call): RangeAt | null => {
    const arg = c.args[COLUMN[c.name] ?? -1];
    const range = arg == null ? null : places.range(inner(arg), c.t, c.cell.at);
    return range === null || (range.left !== range.right && c.name !== "VLOOKUP") ? null : { ...range, right: range.left };
  };
  return callsIn(model, LOOKS).flatMap((c): Read[] => {
    const line = lineOf(c);
    return line === null ? [] : [{ c, line }];
  });
}

/** The function, the list and the words of the row that a read stops above; null where that row has none. */
function stopOf({ c, line }: Read, sheets: SheetsByKey): string | null {
  const list = sheets.get(line.sheet);
  const words = list?.cells.row(line.bottom + 1).find((x) => x.input.kind === "text" && x.formula === null)?.input;
  return list === undefined || words?.kind !== "text" ? null : JSON.stringify([c.name, list.name, words.s]);
}

/** `cellsOn` says cells as a person does; `was` is the old workbook, null for none. */
export function partsOfLists(model: WorkbookModel, was: WorkbookModel | null, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const sheetsIn = (m: WorkbookModel): SheetsByKey => new Map(m.sheets.map((s) => [s.key, s]));
  const sheets = sheetsIn(model);
  const every = readsOf(model);
  const fresh = every.filter(({ c, line }) => line.bottom - line.top + 1 >= LEAST && isNew(c.cell));
  const isRunning = fresh.length === 0 ? null : runsOf(every);
  const all = fresh.filter((r) => isRunning?.(r) !== true);
  if (all.length === 0) return [];
  const old = was === null ? null : sheetsIn(was);
  const stoppedAt = new Set(was === null || old === null ? [] : readsOf(was).map((r) => stopOf(r, old)));
  // The first row that any formula reads of a column's cells, for each range that begins there.
  const begins = new Map<string, Set<number>>();
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r))
        for (const ref of c.formula?.refs ?? [])
          if (ref.kind === "range" || ref.kind === "cell") {
            const key = ref.sheet ?? s.key;
            for (let col = ref.range.left; col <= Math.min(ref.range.right, ref.range.left + 50); col++) {
              const at = `${key} ${col}`;
              begins.set(at, (begins.get(at) ?? new Set()).add(ref.range.top));
            }
          }
  return [...Map.groupBy(all, ({ c, line }) => `${c.cell.at.sheet} ${line.sheet} ${line.left} ${line.top} ${line.bottom}`).values()].flatMap((own): Finding[] => {
    const [first] = own;
    const list = first === undefined ? undefined : sheets.get(first.line.sheet);
    if (first === undefined || list === undefined) return [];
    const { line, c } = first;
    const end = endOf(list, line);
    if (end === line.bottom || !beginsList(list, line)) return [];
    const here = sheets.get(c.cell.at.sheet);
    if (here !== undefined && [here.name, wordsBeside(here, c.cell.at), wordsOver(here, c.cell.at)].some(saysPart)) return [];
    const [read, out] = [yearsOf(model, list, line.bottom), yearsOf(model, list, line.bottom + 1)];
    if (read.length > 0 && out.length > 0 && !read.some((y) => out.includes(y))) return [];
    const stop = stopOf(first, sheets);
    if (stop !== null && stoppedAt.has(stop)) return [];
    // Another formula that begins further down reads the rest, as one in each row that reads its own row does.
    if ([...(begins.get(`${line.sheet} ${line.left}`) ?? [])].some((top) => top > line.bottom && top <= end)) return [];
    const on = here?.name ?? "";
    const cells = [...new Set(own.map((x) => x.c.cell.at))];
    const rows = end === line.bottom + 1 ? `row ${end} is` : `rows ${line.bottom + 1} to ${end} are`;
    const where = line.sheet === c.cell.at.sheet ? "" : ` of "${list.name}"`;
    return [
      {
        ...{ key: `part of list ${on} ${list.name} ${line.left} ${line.bottom}`, at: cellsOn(on, cells), rank: 1 as const },
        seen: `${cells.length === 1 ? "it goes" : "they go"} through ${formatA1(line, null)}${where}, and that list goes on to row ${end}: ${rows} in ${cells.length === 1 ? "no figure of it" : "none of their figures"}`,
        fix: `Have each range end at row ${end}`,
      },
    ];
  });
}
