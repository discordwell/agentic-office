// Figures that a change put into empty cells of a list, without the number format that the others of their column have:
// 385.2 among 385.20, 2423 among 2,423; and formulas that it filled down from the last row that had them, bare.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, shownText } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { blocksOf, codeOf, numeric, plain } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Figures of one form above and below it that make a cell one of their list, and no heading or count beside it. */
const ABOVE = 3;
const BELOW = 2;
/** Places named: which cells were empty is seen nowhere on the sheet. */
const PLACES = 12;

const figure = (c: CellModel): boolean => (c.formula === null ? c.input.kind === "number" : c.cached?.kind === "number");

/** The filled cells of the new sheet in rows that the old one had, at cells that were empty there. */
function filledIn(old: SheetModel, sheet: SheetModel): CellModel[] {
  const rows = rowsNow(old, sheet);
  const from = new Map([...colsNow(old, sheet, rows).now].map(([a, b]) => [b, a] as const));
  return [...rows.now].flatMap(([r, row]) => {
    if (!old.cells.row(r).some(isFilled)) return [];
    return sheet.cells.row(row).filter((c) => {
      const was = old.cells.get(r, from.get(c.at.col) ?? c.at.col);
      return isFilled(c) && (was === undefined || !isFilled(was));
    });
  });
}

interface Bare {
  readonly cell: CellModel;
  readonly shows: string;
  readonly would: string;
  readonly code: string;
}

function bareIn(model: WorkbookModel, sheet: SheetModel, filled: readonly CellModel[]): Bare[] {
  const block = blocksOf(sheet);
  const own = new Set(filled);
  return filled.flatMap((cell): Bare[] => {
    if (!plain(codeOf(model, cell))) return [];
    const { row, col } = cell.at;
    const [first, last] = block(row);
    const numbers = (from: number, to: number): CellModel[] =>
      sheet.cells.rowNumbers().flatMap((r) => {
        const c = r >= from && r <= to ? sheet.cells.get(r, col) : undefined;
        return c !== undefined && !own.has(c) && numeric(model, c) ? [c] : [];
      });
    const [above, below] = [numbers(first, row - 1), numbers(row + 1, last)];
    const code = codeOf(model, above.at(-1) ?? cell);
    if (above.length < ABOVE || below.length < BELOW || !["number", "currency"].includes(formatKind(code))) return [];
    const as = (c: CellModel): string => shownText({ ...cell, xf: c.xf }, model).shown;
    const [shows, would] = [as(cell), as(above.at(-1) ?? cell)];
    return shows === would || [...above, ...below].some((c) => as(c) !== would) ? [] : [{ cell, shows, would, code }];
  });
}

/** One line for a sheet, with the format of each column. */
function finding(sheet: SheetModel, all: readonly Bare[]): Finding[] {
  const [one] = all;
  if (one === undefined) return [];
  const many = all.length > 1;
  const codes = new Map(all.map((b) => [b.code, columnLetters(b.cell.at.col)] as const));
  const named = [...codes].map(([code, col]) => `\`${code}\`${codes.size > 1 ? ` in ${col}` : ""}`);
  return [{
    key: `filledform ${sheet.name} ${one.shows}`,
    at: cellsOn(sheet.name, all.map((b) => b.cell.at), PLACES),
    seen: `${many ? "figures put into empty cells without the number format of the others in their column" : "a figure put into an empty cell without the number format of the others in its column"}: ${columnLetters(one.cell.at.col)}${one.cell.at.row} shows "${one.shows}" and would show "${one.would}" with it`,
    fix: `Give ${many ? "them their" : "it its"} column's format, ${listed(named)}`,
    rank: 2,
  }];
}

/** Formulas that go on from the cell above the first of them, which has a number format and they have none. */
interface Run {
  readonly above: CellModel;
  readonly code: string;
  readonly cells: readonly CellModel[];
}

/** Whether a cell looks otherwise in the format `xf`; where the file holds no value of it, whether that writes more than whole digits. */
function otherIn(model: WorkbookModel, cell: CellModel, { xf }: CellModel, code: string): boolean {
  if (cell.cached === null) return formatKind(code) !== "number" || /[.,]/u.test(code);
  return figure(cell) && shownText(cell, model).shown !== shownText({ ...cell, xf }, model).shown;
}

function runsDown(model: WorkbookModel, sheet: SheetModel, filled: readonly CellModel[]): Run[] {
  const own = new Set(filled);
  const at = (row: number, col: number): CellModel | undefined => sheet.cells.get(row, col);
  return filled.flatMap((first): Run[] => {
    const { row, col } = first.at;
    const [form, above] = [first.formula?.relative, at(row - 1, col)];
    if (form == null || above === undefined || own.has(above) || above.formula?.relative !== form) return [];
    const code = codeOf(model, above);
    if (plain(code) || Array.from({ length: ABOVE }, (_, k) => at(row - 1 - k, col)).some((c) => c === undefined || codeOf(model, c) !== code)) return [];
    const cells: CellModel[] = [];
    for (let c = at(row, col); c !== undefined && own.has(c) && c.formula?.relative === form; c = at(c.at.row + 1, col)) cells.push(c);
    const bare = cells.filter((c) => plain(codeOf(model, c)));
    return bare.some((c) => otherIn(model, c, above, code)) ? [{ above, code, cells: bare }] : [];
  });
}

function downFinding(model: WorkbookModel, sheet: SheetModel, runs: readonly Run[]): Finding[] {
  const [run] = runs;
  const cell = run?.cells.find((c) => otherIn(model, c, run.above, run.code));
  if (run === undefined || cell === undefined) return [];
  const [name, from] = [(c: CellModel): string => `${columnLetters(c.at.col)}${c.at.row}`, run.above.at.row];
  const shows = cell.cached === null ? `${name(run.above)} has \`${run.code}\` and ${name(cell)} none` : `${name(cell)} shows "${shownText(cell, model).shown}" and would show "${shownText({ ...cell, xf: run.above.xf }, model).shown}" with it`;
  const isOne = runs.every((r) => r.above.at.row === from);
  return [{
    key: `filleddown ${sheet.name}`,
    at: cellsOn(sheet.name, runs.flatMap((r) => r.cells.map((c) => c.at))),
    seen: `formulas filled down without the number format of the same ones above them: ${shows}`,
    fix: isOne ? `Give each the format of row ${from} in its column (openpyxl: sheet.cell(r, c).number_format = sheet.cell(${from}, c).number_format)` : "Give each the format of the last cell above it that has one",
    rank: 2,
  }];
}

export function filledPlain({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => {
    const filled = filledIn(old, sheet);
    const runs = runsDown(now.model, sheet, filled);
    const down = new Set(runs.flatMap((r) => r.cells));
    return [...downFinding(now.model, sheet, runs), ...finding(sheet, bareIn(now.model, sheet, filled.filter((c) => figure(c) && !down.has(c))))];
  });
}
