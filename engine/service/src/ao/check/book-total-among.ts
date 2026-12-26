// A count, a largest value or a rank whose range reaches over a list's total as well: `COUNTIF(D4:D9, ">200")` counts
// the sum in D9 for one more boat, and the row of the largest is always the total's. The range is one a change typed,
// or one that a total came into.
import { columnLetters, formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { inner, literalValue, Places } from "../../core/calc/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { CellValue } from "@agentic-office/contracts";
import { callsIn, type Call } from "./book-lookups.ts";
import type { Finding } from "./things.ts";

/** By which argument each function is given its figures. */
const FIGURES: Readonly<Record<string, number>> = {
  ...{ AVERAGE: 0, MEDIAN: 0, MAX: 0, COUNT: 0, LARGE: 0, COUNTIF: 0, STDEV: 0, "STDEV.S": 0, "STDEV.P": 0, STDEVP: 0, PERCENTILE: 0, "PERCENTILE.INC": 0, "PERCENTILE.EXC": 0, QUARTILE: 0, "QUARTILE.INC": 0, "QUARTILE.EXC": 0 },
  ...{ RANK: 1, "RANK.EQ": 1, "RANK.AVG": 1 },
};
const LOOKS = /(?:AVERAGE|MEDIAN|MAX|COUNT|LARGE|COUNTIF|STDEV|PERCENTILE|QUARTILE|RANK)[.A-Z]*\(/iu;
/** What is a sum of cells and nothing more. */
const SUM = /^\s*(?:SUM\(|SUBTOTAL\(\s*(?:10)?9\s*,)[^(),]*\)\s*$/iu;
/** The rows a total adds at least. */
const LEAST = 2;

interface Total {
  readonly cell: CellModel;
  readonly of: RangeAt;
}
const isIn = (at: CellAt, r: RangeAt): boolean => at.sheet === r.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right;

/** The total among the cells of `range` that adds up others of them in its own column; null where none does. */
function totalIn(sheet: SheetModel, range: RangeAt): Total | null {
  for (const col of new Set([range.left, range.right]))
    for (const row of [range.bottom, range.bottom - 1]) {
      const cell = sheet.cells.get(row, col);
      const [ref, more] = cell?.formula?.refs ?? [];
      if (cell === undefined || row <= range.top || !SUM.test(cell.formula?.stored ?? "") || ref?.kind !== "range" || ref.sheet !== null || more !== undefined) continue;
      const of = { ...ref.range, sheet: sheet.key };
      if (of.left === col && of.right === col && of.bottom < row && of.top >= range.top && of.bottom - of.top + 1 >= LEAST) return { cell, of };
    }
  return null;
}

/** Whether COUNTIF's test takes the figure; false for one worked out or of words. */
function isCounted({ args, t }: Call, figure: number | null): boolean {
  const test = args[1] == null ? null : literalValue(args[1], t);
  const read = test?.kind === "number" ? ["", "=", String(test.n)] : /^\s*(>=|<=|<>|>|<|=)?\s*(-?\d+(?:\.\d+)?)\s*$/u.exec(test?.kind === "text" ? test.s : "");
  if (read === null || figure === null) return false;
  const n = Number(read[2]);
  const by: Readonly<Record<string, boolean>> = { ">=": figure >= n, "<=": figure <= n, "<>": figure !== n, ">": figure > n, "<": figure < n };
  return by[read[1] ?? "="] ?? figure === n;
}

const a1 = (r: RangeAt): string => formatA1(r, null);
const one = ({ at }: CellModel): string => formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);

/** A line for the calls that are written alike. `cellsOn` says cells as a person does; `worked`: what formulas without a value come to. */
export function totalsAmong(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const figureOf = (c: CellModel): number | null => { const v = worked.get(c) ?? valueOf(c); return v?.kind === "number" ? v.n : null; };
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const found = callsIn(model, LOOKS, isNew).flatMap((c) => {
    const figures = c.args[FIGURES[c.name] ?? -1];
    const range = figures == null ? null : places.range(inner(figures), c.t, c.cell.at);
    const sheet = range === null ? undefined : sheets.get(range.sheet);
    const total = sheet === undefined || range === null ? null : totalIn(sheet, range);
    if (sheet === undefined || range === null || total === null || isIn(c.cell.at, range)) return [];
    // One function over one range of its own sheet is said by the finder of sums counted twice.
    const alone = c.name !== "COUNTIF" && range.sheet === c.cell.at.sheet && /^\s*(?:AVERAGE|MEDIAN|MAX|COUNT)\([^(),]*\)\s*$/iu.test(c.cell.formula?.stored ?? "");
    return alone || (c.name === "COUNTIF" && !isCounted(c, figureOf(total.cell))) ? [] : [{ c, total, sheet }];
  });
  return [...Map.groupBy(found, ({ c, total }) => `${c.cell.at.sheet} ${c.name} ${total.cell.at.sheet} ${one(total.cell)}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { c, total, sheet } = first;
    const on = c.cell.at.sheet === total.cell.at.sheet ? "" : ` of "${sheet.name}"`;
    return [
      {
        ...{ key: `total among ${sheets.get(c.cell.at.sheet)?.name ?? ""} ${c.name} ${sheet.name} ${columnLetters(total.cell.at.col)}`, at: cellsOn(sheets.get(c.cell.at.sheet)?.name ?? "", [...new Set(all.flatMap((f) => f.c.cells.map((x) => x.at)))]), rank: 1 as const },
        seen: `\`=${c.cell.formula?.stored ?? ""}\` ${c.name.startsWith("COUNT") ? "counts" : "takes"} ${one(total.cell)}${on} ${c.name.startsWith("COUNT") ? "too" : "for one of the figures"}, which is the sum of ${a1(total.of)}`,
        fix: "Leave the total out of its range",
      },
    ];
  });
}
