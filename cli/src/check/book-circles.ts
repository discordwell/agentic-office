// Formulas that read their own cell, by themselves or through one another: a total under rows of which one went, whose
// range takes its own row in, or a whole column added up in that column. Excel warns as it opens the file and shows 0.
import { cut, stuckCells, type Finding } from "@agentic-office/service/ao/check";
import { circlesIn } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Formulas of one circle named; past this many they are not. */
const NAMED = 3;
/** Signs of a formula shown. */
const LONG = 80;
/** Functions that may not come to what they name: Excel follows the branch it takes, and a cell's place is no value. */
const DOUBT = new Set("IF IFS CHOOSE SWITCH OFFSET INDEX INDIRECT CELL ROW ROWS COLUMN COLUMNS AREAS ISREF FORMULATEXT ISFORMULA SHEET LET LAMBDA".split(" "));

interface Circle {
  readonly sheet: SheetModel;
  readonly cells: readonly CellModel[];
}

const inOrder = (cells: readonly CellModel[]): CellModel[] => cells.toSorted((a, b) => a.at.row - b.at.row || a.at.col - b.at.col);

/** The circles no function leaves open, each on the sheet of its first cell. */
function certain(model: WorkbookModel): Circle[] {
  const sheets = new Map(model.sheets.map((s) => [s.key, s] as const));
  return circlesIn(model).flatMap((circle): Circle[] => {
    const cells = inOrder(circle.flatMap((at) => sheets.get(at.sheet)?.cells.get(at.row, at.col) ?? []));
    const sheet = cells[0] === undefined ? undefined : sheets.get(cells[0].at.sheet);
    const open = cells.some((c) => c.formula === null || c.formula.functions.some((f) => DOUBT.has(f)));
    return sheet === undefined || open || cells.some((c) => c.at.sheet !== sheet.key) ? [] : [{ sheet, cells }];
  });
}

const a1 = ({ row, col }: { readonly row: number; readonly col: number }): string => formatA1({ top: row, bottom: row, left: col, right: col }, null);
const written = (c: CellModel): string => `\`=${cut(c.formula?.stored ?? "", LONG)}\` in ${a1(c.at)}`;

/** A total's formula with its range ending right before its own cell; null where its range is no run of cells up to it. */
function endedBefore({ at, formula }: CellModel): string | null {
  const own = (formula?.refs ?? []).filter((r) => r.kind === "range" && (r.sheet === null || r.sheet === at.sheet) && r.range.top <= at.row && r.range.bottom >= at.row && r.range.left <= at.col && r.range.right >= at.col);
  const [ref, more] = own;
  if (formula === null || ref?.kind !== "range" || more !== undefined) return null;
  const { top, bottom, left, right } = ref.range;
  const range = formula.stored.slice(...ref.span);
  const ends =
    left === right && top < at.row && bottom === at.row ? range.replace(/\d+$/u, String(at.row - 1))
    : top === bottom && left < at.col && right === at.col ? range.replace(/[A-Z]+(\$?\d+)$/u, `${columnLetters(at.col - 1)}$1`)
    : null;
  return ends === null ? null : `=${formula.stored.slice(0, ref.span[0])}${ends}${formula.stored.slice(ref.span[1])}`;
}

const EXCEL = "Excel warns of a circular reference as it opens the file and shows 0 there";

function selfFinding(sheet: SheetModel, cells: readonly CellModel[]): Finding[] {
  const [first] = cells;
  if (first === undefined) return [];
  const many = cells.length > 1;
  const mended = endedBefore(first);
  return [{
    key: `circle ${sheet.name} ${first.formula?.relative ?? ""}`,
    at: cellsOn(sheet.name, cells.map((c) => c.at)),
    seen: `${many ? "read their own cells" : "reads its own cell"}, ${written(first)}: ${EXCEL}`,
    fix: mended === null || mended.length > LONG ? `Let ${many ? "each" : "it"} read the cells it is to, its own not among them` : `Make ${many ? `${a1(first.at)} \`${mended}\`, and the others so` : `it \`${mended}\``}`,
    rank: 1,
  }];
}

function loopFinding(sheet: SheetModel, loops: readonly (readonly CellModel[])[]): Finding[] {
  const [first] = loops;
  if (first === undefined) return [];
  const cells = first.slice(0, NAMED).map(written);
  return [{
    key: `circle ${sheet.name} ${first.map((c) => c.formula?.relative).join(" ")}`,
    at: cellsOn(sheet.name, loops.flat().map((c) => c.at)),
    seen: `read one another in a circle, ${listed(cells)}${loops.length > 1 ? " to begin with" : ""}: ${EXCEL}`,
    fix: `Let one of ${loops.length > 1 ? "each circle" : "them"} read a cell that comes from none of the others`,
    rank: 1,
  }];
}

const signOf = (c: Circle): string => `${c.sheet.name} ${c.cells.map((x) => x.formula?.relative).join(" ")}`;

/** The circles of formulas the old file did not hold, but for formulas left behind by rows or columns that moved, which are named as such. */
export function circles({ was, now }: BookLook): Finding[] {
  const all = certain(now.model);
  if (all.length === 0) return [];
  const had = new Set(was === null ? [] : certain(was.model).map(signOf));
  const stuck = was === null ? new Set<CellModel>() : stuckCells(was, now);
  const mine = all.filter((c) => !had.has(signOf(c)) && !c.cells.some((x) => stuck.has(x)));
  return [...Map.groupBy(mine, (c) => c.sheet)].flatMap(([sheet, on]) => [
    ...selfFinding(sheet, inOrder(on.filter((c) => c.cells.length === 1).flatMap((c) => c.cells))),
    ...loopFinding(sheet, on.filter((c) => c.cells.length > 1).map((c) => c.cells)),
  ]);
}
