// Percents that a script wrote as whole numbers into cells of a percent format: 10 for 10%, which Excel shows as 1000%
// and every formula takes for ten times the whole.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { shownText } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { blocksOf, codeOf, oldOf } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** 500% and more, among numbers that all are 100% or more in steps of a quarter, is a percent typed as a person says it. */
const MOST = 5;
const STEP = 0.25;
/** Cells of a column that make it sure, and of its others where only one was written. */
const CELLS = 2;
const OTHERS = 3;

const numberOf = (c: CellModel): number | null => (c.formula === null && c.input.kind === "number" ? c.input.n : null);

/** Whether two other figures of its row make it: sales of 200 on a cost of 40 are 500% of it. */
function isMade(sheet: SheetModel, c: CellModel): boolean {
  const others = sheet.cells.row(c.at.row).flatMap((x) => (x === c ? [] : (numberOf(x) ?? [])));
  return others.some((a) => others.some((b) => b !== 0 && Math.abs(a / b - (numberOf(c) ?? 0)) < 1e-9));
}

function wholeOn(model: WorkbookModel, sheet: SheetModel, old: SheetModel | undefined): CellModel[] {
  const cells = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter((c) => numberOf(c) !== null && formatKind(codeOf(model, c)) === "percent"));
  if (cells.length === 0) return [];
  const [block, was] = [blocksOf(sheet), old === undefined ? null : oldOf(old, sheet)];
  return [...Map.groupBy(cells, (c) => `${c.at.col} ${block(c.at.row)[0]}`).values()].flatMap((column) => {
    const stood = (c: CellModel): boolean => { const then = was?.(c); return then !== undefined && numberOf(then) === numberOf(c); };
    // A typed number where a formula was is said by itself (book-values.ts).
    const [others, fresh] = [column.filter(stood), column.filter((c) => !stood(c) && was?.(c)?.formula == null)];
    const amounts = fresh.map((c) => numberOf(c) ?? 0);
    const isWhole = amounts.every((n) => n >= 1 && Number.isInteger(n / STEP)) && Math.max(0, ...amounts) >= MOST;
    const enough = fresh.length >= CELLS || others.length >= OTHERS;
    return isWhole && enough && !fresh.every((c) => isMade(sheet, c)) && others.every((c) => Math.abs(numberOf(c) ?? 0) <= 1) ? fresh : [];
  });
}

export function wholePercents({ was, now }: BookLook): Finding[] {
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    const whole = wholeOn(now.model, sheet, olds.get(sheet));
    const [first] = whole;
    if (first === undefined) return [];
    const n = numberOf(first) ?? 0;
    return [
      {
        ...{ key: `whole percents ${sheet.name}`, at: cellsOn(sheet.name, whole.map((c) => c.at)), rank: 1 },
        seen: `${whole.length === 1 ? "it holds a percent" : "they hold percents"} typed as ${whole.length === 1 ? "a whole number" : "whole numbers"}: ${n} in a percent format shows as "${shownText(first, now.model).shown}"`,
        fix: `Write ${whole.length === 1 ? "it" : "each"} as its share of 1, ${Number((n / 100).toFixed(6))} for ${n}%`,
      },
    ];
  });
}
