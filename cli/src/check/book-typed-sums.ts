// A column of numbers that a change typed beside the names of a list, each of them the sum, or the count, of that name's
// rows in another table of the workbook: right today, and wrong once one of these rows is corrected. A person whose own
// workbook holds such a column is told nothing.
import { saysSet, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, regionsOf } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Rows, and different numbers in them, from which on it is no chance that each is its name's sum. */
const ROWS = 4;
const APART = 3;
/** The part of the names that have several rows there: with one each, the numbers are looked up and not added. */
const SEVERAL = 1 / 3;
/** By how much the sums are divided: kilograms to tonnes, minutes to hours. */
const SCALES = [1, 1000, 60];

interface Column {
  readonly sheet: SheetModel;
  readonly head: string;
  readonly col: number;
  readonly first: number;
  readonly last: number;
  readonly cells: ReadonlyMap<number, CellModel>;
}
interface Table {
  readonly words: readonly Column[];
  readonly numbers: readonly Column[];
}

const amount = (c: CellModel | undefined): number | null => (c?.input.kind === "number" ? c.input.n : c?.cached?.kind === "number" ? c.cached.n : null);
const nameOf = (c: CellModel | undefined): string => (c?.input.kind === "text" ? c.input.s : c?.cached?.kind === "text" ? c.cached.s : "").trim().toLowerCase();

function tablesOn(model: WorkbookModel, sheet: SheetModel): Table[] {
  if (sheet.kind !== "worksheet") return [];
  return regionsOf(sheet, model).flatMap(({ headerRow, range, data }): Table[] => {
    if (headerRow === null || data.last - data.first + 1 < ROWS) return [];
    const rows = sheet.cells.rowNumbers().filter((r) => r >= data.first && r <= data.last);
    const by = Map.groupBy(rows.flatMap((r) => sheet.cells.row(r)).filter((c) => c.at.col >= range.left && c.at.col <= range.right && isFilled(c)), (c) => c.at.col);
    const columns = [...by].map(([col, cells]): Column => {
      const head = sheet.cells.get(headerRow, col);
      return { sheet, col, head: head?.input.kind === "text" ? head.input.s.trim() : "", ...data, cells: new Map(cells.map((c) => [c.at.row, c])) };
    });
    const all = (c: Column, is: (x: CellModel) => boolean): boolean => c.cells.size >= ROWS && [...c.cells.values()].every(is);
    return [{ words: columns.filter((c) => all(c, (x) => nameOf(x) !== "")), numbers: columns.filter((c) => all(c, (x) => amount(x) !== null)) }];
  });
}

interface Summed {
  readonly typed: Column;
  readonly names: Column;
  readonly by: Column;
  /** What is added; null where the rows are counted. */
  readonly of: Column | null;
  readonly scale: number;
  readonly places: number;
}
const placesIn = (n: number): number => (String(n).split(".")[1] ?? "").length;

/** Whether each number is what its name's rows come to, and by which scale. */
function scaleOf(typed: Column, names: Column, by: Column, of: Column | null): number | undefined {
  const sums = new Map<string, number>();
  const rows = new Map<string, number>();
  for (const [r, c] of by.cells) {
    const name = nameOf(c);
    rows.set(name, (rows.get(name) ?? 0) + 1);
    sums.set(name, (sums.get(name) ?? 0) + (of === null ? 1 : (amount(of.cells.get(r)) ?? 0)));
  }
  const pairs = [...typed.cells].map(([r, c]) => ({ n: amount(c) ?? Number.NaN, name: nameOf(names.cells.get(r)) }));
  const found = pairs.filter(({ name }) => rows.has(name));
  if (found.length < pairs.length || found.filter(({ name }) => (rows.get(name) ?? 0) > 1).length < pairs.length * SEVERAL) return undefined;
  const near = 0.5001 / 10 ** Math.max(...pairs.map(({ n }) => placesIn(n)));
  return (of === null ? [1] : SCALES).find((s) => pairs.every(({ n, name }) => Math.abs((sums.get(name) ?? Number.NaN) / s - n) <= near));
}

type IsNew = (sheet: SheetModel, c: CellModel) => boolean;
/** Whether a column of the sheet has numbers enough that were typed anew. */
function isTypedOn(sheet: SheetModel, isNew: IsNew): boolean {
  const by = new Map<number, number>();
  for (const r of sheet.kind === "worksheet" ? sheet.cells.rowNumbers() : [])
    for (const c of sheet.cells.row(r)) if (c.formula === null && c.input.kind === "number" && isNew(sheet, c)) by.set(c.at.col, (by.get(c.at.col) ?? 0) + 1);
  return [...by.values()].some((n) => n >= ROWS);
}

/** The columns of typed numbers that `isNew` holds of, each with the rows it adds up. */
function summedIn(model: WorkbookModel, isNew: IsNew): Summed[] {
  const seen = model.sheets.filter((s) => s.state === "visible");
  const known = new Map<SheetModel, Table[]>();
  const tables = (sheet: SheetModel): Table[] => {
    const all = known.get(sheet) ?? tablesOn(model, sheet);
    known.set(sheet, all);
    return all;
  };
  return seen.filter((sheet) => isTypedOn(sheet, isNew)).flatMap((sheet) =>
    tables(sheet).flatMap((table) => {
      const names = table.words.find((w) => new Set([...w.cells.values()].map(nameOf)).size === w.cells.size);
      if (names === undefined) return [];
      const typed = table.numbers.filter((c) => [...c.cells].every(([r, x]) => x.formula === null && isNew(c.sheet, x) && names.cells.has(r)) && new Set([...c.cells.values()].map(amount)).size >= APART);
      return typed.flatMap((column): Summed[] => {
        for (const other of seen.flatMap(tables))
          for (const by of other === table ? [] : other.words)
            for (const of of [...other.numbers, null]) {
              const scale = scaleOf(column, names, by, of);
              if (scale !== undefined) return [{ typed: column, names, by, of, scale, places: Math.max(...[...column.cells.values()].map((c) => placesIn(amount(c) ?? 0))) }];
            }
        return [];
      });
    }),
  );
}

/** Whether a formula beside the numbers works them out too: they are there to be held against it. */
function isLiveBeside({ typed, by, of }: Summed): boolean {
  const reads = (c: CellModel, col: number): boolean => c.formula?.refs.some((r) => r.kind === "range" && (r.sheet ?? typed.sheet.key) === by.sheet.key && r.range.left === col) === true;
  return typed.sheet.cells.row(typed.first).some((c) => reads(c, by.col) && reads(c, (of ?? by).col));
}

export function typedSums({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const olds = new Map([...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old]));
  const isNew = (sheet: SheetModel, c: CellModel): boolean => {
    const old = olds.get(sheet)?.cells.get(c.at.row, c.at.col);
    return old === undefined || !isFilled(old);
  };
  const found = summedIn(now.model, isNew).filter((s) => !saysSet(s.typed.head) && !isLiveBeside(s));
  if (found.length === 0 || summedIn(was.model, () => true).length > 0) return [];
  return found.map(({ typed, names, by, of, scale, places }): Finding => {
    const [first] = [...typed.cells.values()];
    const row = first?.at.row ?? typed.first;
    const range = (c: Column): string => {
      const at = formatA1({ top: c.first, bottom: c.last, left: c.col, right: c.col }, null).replace(/([A-Z]+)(\d+)/gu, "$$$1$$$2");
      return c.sheet === typed.sheet ? at : `${/^[A-Za-z_]\w*$/u.test(c.sheet.name) ? c.sheet.name : `'${c.sheet.name.replaceAll("'", "''")}'`}!${at}`;
    };
    const cell = (c: Column): string => formatA1({ top: row, bottom: row, left: c.col, right: c.col }, null);
    const sum = of === null ? `COUNTIF(${range(by)},${cell(names)})` : `SUMIF(${range(by)},${cell(names)},${range(of)})${scale === 1 ? "" : `/${scale}`}`;
    return {
      key: `typed sums ${typed.sheet.name} ${typed.col}`,
      at: cellsOn(typed.sheet.name, [...typed.cells.values()].map((c) => c.at)),
      seen: `the ${typed.cells.size} numbers are typed, each ${of === null ? "the count of its rows" : `the sum of its rows under "${of.head}"`} on sheet "${by.sheet.name}"${scale === 1 ? "" : `, divided by ${scale}`}: they stay as they are when one of those is corrected`,
      fix: `Have formulas ${of === null ? "count" : "add"} them, \`=${scale === 1 || of === null ? sum : `ROUND(${sum},${places})`}\` in ${cell(typed)} and so on down, then run ao check on it with --values, which works them out and stores them`,
      rank: 3,
    };
  });
}
