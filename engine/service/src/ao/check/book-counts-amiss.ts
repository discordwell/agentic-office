// Counts and sums that take in what they should not, or leave out what they should take, and show a figure like any
// other: COUNTA over formulas that show nothing, or from a list's heading on, and a sum over formulas that give text.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { inner, Places } from "../../core/calc/index.ts";
import { regionsOf, valueOf } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { figureIn } from "../xlsx/figure-in.ts";
import { callsIn } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

const WHOLE = /^\s*(?:COUNTA|SUM|AVERAGE)\([^()]*\)\s*$/iu;
/** Cells read of one range. */
const LONG = 20_000;

type Said = Pick<Finding, "seen" | "fix"> & { readonly why: string };

/** `worked`: what formulas without a value come to. `cellsOn` says cells as a person does. */
export function countsAmiss(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const heads = new Map<SheetModel, ReadonlySet<number>>();
  const isHead = (s: SheetModel, row: number, col: number): boolean => {
    const rows = heads.get(s) ?? new Set(regionsOf(s, model).flatMap((r) => (r.headerRow !== null && r.source !== "form" && col >= r.range.left && col <= r.range.right && r.data.last > r.headerRow ? [r.headerRow] : [])));
    return rows.has(row);
  };
  function* cellsOf(sheet: SheetModel, { top, bottom, left, right }: RangeAt): Generator<CellModel> {
    for (let row = top; row <= bottom; row++)
      for (let col = left; col <= right; col++) {
        const cell = sheet.cells.get(row, col);
        if (cell !== undefined) yield cell;
      }
  }
  const textOf = (c: CellModel): string | null => { const v = c.formula === null ? null : (worked.get(c) ?? c.cached); return v?.kind === "text" ? v.s : null; };
  const a1 = (r: RangeAt): string => formatA1(r, null);
  const one = ({ at }: CellModel): string => formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);

  function counted(sheet: SheetModel, range: RangeAt): Said | null {
    const cells = [...cellsOf(sheet, range)];
    const [first] = cells;
    const blank = cells.filter((c) => textOf(c)?.trim() === "");
    const full = cells.filter((c) => c.formula !== null || (c.input.kind !== "empty" && !(c.input.kind === "text" && c.input.s === "")));
    if (blank.length > 0 && blank.length < full.length)
      return { why: "blank", seen: `COUNTA counts ${blank.length === 1 ? "a cell" : `${blank.length} cells`} of ${a1(range)} whose formula shows nothing, ${one(blank[0] as CellModel)}${blank.length === 1 ? "" : " the first"}: ${full.length} where ${full.length - blank.length} show something`, fix: `Count what shows: \`COUNTIF(${a1(range)},"?*")\` for words, COUNT for figures` };
    if (first?.input.kind === "text" && first.formula === null && range.left === range.right && full.length > 2 && isHead(sheet, first.at.row, first.at.col) && !isHead(sheet, first.at.row + 1, first.at.col))
      return { why: "head", seen: `COUNTA counts the heading "${cut(first.input.s, 32)}" in ${one(first)} too, one more than the list has`, fix: "Begin the range in the row under the heading, or take 1 off" };
    return null;
  }
  function added(sheet: SheetModel, range: RangeAt): Said | null {
    const texts = [...cellsOf(sheet, range)].flatMap((c) => { const words = textOf(c); return words !== null && figureIn(words) === "number" ? [{ c, words }] : []; });
    const [first] = texts;
    if (first === undefined) return null;
    return { why: "text", seen: `${texts.length === 1 ? "a formula" : `${texts.length} formulas`} in ${a1(range)} ${texts.length === 1 ? "gives" : "give"} a text and no number, "${cut(first.words, 20)}" in ${one(first.c)}${texts.length === 1 ? "" : " the first"}, and a sum leaves texts out`, fix: "Have them give numbers, without TEXT(…) or &, and let a number format show them as they are to look" };
  }

  const found = callsIn(model, WHOLE, isNew).flatMap((c) => {
    const at = c.args.length !== 1 || c.args[0] == null ? null : places.range(inner(c.args[0]), c.t, c.cell.at);
    const list = at === null ? null : places.cut({ kind: "cells", range: at }, "down");
    const range = list?.kind === "cells" ? list.range : null;
    const sheet = range === null ? undefined : sheets.get(range.sheet);
    if (range === null || sheet === undefined || (range.bottom - range.top + 1) * (range.right - range.left + 1) > LONG) return [];
    const said = c.name === "COUNTA" ? counted(sheet, range) : added(sheet, range);
    return said === null ? [] : [{ c, said, sheet }];
  });
  return [...Map.groupBy(found, ({ c, said, sheet }) => `${c.cell.at.sheet} ${said.why} ${sheet.name} ${said.seen}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { c, said, sheet } = first;
    const on = sheets.get(c.cell.at.sheet)?.name ?? "";
    const from = sheet.key === c.cell.at.sheet ? "" : ` (on "${sheet.name}")`;
    return [{ key: `counts amiss ${said.why} ${on} ${one(c.cell)}`, at: cellsOn(on, [...new Set(all.map((x) => x.c.cell.at))]), seen: `${said.seen}${from}`, fix: said.fix, rank: 1 }];
  });
}
