// A range that moves down with its formula where the list it means stays: `=RANK(D2,D2:D11)` copied down ranks the last
// row in D11:D20, against itself alone, and `=VLOOKUP(B9,Boats!A9:F18,2,FALSE)` finds none of the rows above. The first
// row is right, and each one after it a little less. A window of a few rows moves on purpose, and is no whole list.
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { inner, Places } from "../../core/calc/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { isTotal } from "./book-list-rows.ts";
import { callsIn, type Call } from "./book-lookups.ts";
import type { Finding } from "./things.ts";

/** By which argument each function is given its list. */
const LIST: Readonly<Record<string, number>> = {
  ...{ RANK: 1, "RANK.EQ": 1, "RANK.AVG": 1, PERCENTRANK: 0, "PERCENTRANK.INC": 0, VLOOKUP: 1, MATCH: 1, XLOOKUP: 1, LOOKUP: 1 },
  ...{ SUMIF: 0, COUNTIF: 0, AVERAGEIF: 0, SUMIFS: 0, COUNTIFS: 0, AVERAGEIFS: 0, SUM: 0, MAX: 0, MIN: 0, AVERAGE: 0, LARGE: 0, SMALL: 0 },
};
const LOOKS = /(?:RANK(?:\.(?:EQ|AVG|INC))?|LOOKUP|MATCH|IFS?|SUM|MAX|MIN|AVERAGE|LARGE|SMALL)\(/iu;
/** Rows of the list, and formulas under one another, that make it one. */
const LEAST = 4;

const a1 = (r: RangeAt): string => formatA1(r, null);

/** Whether the range is the list from its first row to its last: over it a heading or nothing, under it nothing or its total. */
function isWhole(s: SheetModel, { top, bottom, left }: RangeAt): boolean {
  const at = (row: number): CellModel | undefined => (row < 1 ? undefined : s.cells.get(row, left));
  const [first, last, over, under] = [at(top), at(bottom), at(top - 1), at(bottom + 1)];
  if (!isFilled(first) || !isFilled(last)) return false;
  const isHead = over === undefined || !isFilled(over) || (over.input.kind === "text" && over.formula === null && (first?.input.kind !== "text" || s.cells.get(top - 2, left) === undefined || !isFilled(s.cells.get(top - 2, left))));
  return isHead && (!isFilled(under) || isTotal(s, bottom + 1));
}

/** `cellsOn` says cells as a person does. */
export function drifting(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const rangeOf = (c: Call): RangeAt | null => {
    const arg = c.args[LIST[c.name] ?? -1];
    return arg == null ? null : places.range(inner(arg), c.t, c.cell.at);
  };
  const all = callsIn(model, LOOKS).filter((c) => isNew(c.cell)).flatMap((c) => {
    const range = rangeOf(c);
    return range === null || range.bottom - range.top + 1 < LEAST ? [] : [{ c, range }];
  });
  const seen = new Set<string>();
  return [...Map.groupBy(all, ({ c, range }) => `${c.cell.at.sheet} ${c.cell.at.col} ${c.cell.formula?.relative ?? ""} ${c.name} ${range.sheet} ${range.left} ${range.bottom - range.top}`).values()].flatMap((own): Finding[] => {
    const rows = own.toSorted((a, b) => a.c.cell.at.row - b.c.cell.at.row);
    const [first, last] = [rows[0], rows.at(-1)];
    const list = first === undefined ? undefined : sheets.get(first.range.sheet);
    if (first === undefined || last === undefined || list === undefined || rows.length < LEAST) return [];
    // One in each row, one under the other: the totals of block after block read each its own rows.
    const by = last.range.top - first.range.top;
    if (by === 0 || by !== last.c.cell.at.row - first.c.cell.at.row || by !== rows.length - 1 || !isWhole(list, first.range)) return [];
    const key = `drifting ${first.c.cell.at.sheet} ${first.c.cell.at.col}`;
    if (seen.has(key)) return [];
    seen.add(key);
    const on = sheets.get(first.c.cell.at.sheet)?.name ?? "";
    const one = ({ at }: CellModel): string => formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);
    const fixed = a1(first.range).replace(/([A-Z]+)(\d+)/gu, "$1$$$2");
    return [
      {
        ...{ key, at: cellsOn(on, rows.map((r) => r.c.cell.at)), rank: 1 as const },
        seen: `their range moves down with the row: ${one(first.c.cell)} reads ${a1(first.range)}, the whole list, and ${one(last.c.cell)} reads ${a1(last.range)}, of which the list has ${Math.max(0, first.range.bottom - last.range.top + 1)} (\`=${first.c.cell.formula?.stored ?? ""}\`)`,
        fix: `Hold the rows with $, ${fixed}, in every one`,
      },
    ];
  });
}
