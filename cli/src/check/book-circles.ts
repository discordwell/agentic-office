// Formulas that read their own cell, by themselves or through one another, on one sheet or over several: a total under
// rows of which one went, whose range takes its own row in, a whole column added up in that column, or what is left of
// a sum that is shared out by what is left. Excel warns as it opens the file and shows 0.
import { cut, stuckCells, type Finding } from "@agentic-office/service/ao/check";
import { graphOf, keyOf } from "@agentic-office/service/core/calc";
import { circlesIn, readingOthers, wayRound } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Formulas of one circle named; past this many they are not, and the way round is. */
const NAMED = 3;
/** Cells of a way round named. */
const ROUND = 6;
/** Signs of a formula shown. */
const LONG = 80;
/** Functions that take a cell for its place, and may read no value of it. */
const PLACE = new Set("OFFSET CELL ROW ROWS COLUMN COLUMNS AREAS ISREF FORMULATEXT ISFORMULA SHEET LET LAMBDA".split(" "));
/** Functions that follow one branch or read one cell of what they name: whether a circle runs through it, the engine knows. */
const BRANCH = new Set("IF IFS IFERROR IFNA CHOOSE SWITCH INDEX INDIRECT".split(" "));

export interface Circle {
  /** Those of its first cell, and of the others. */
  readonly sheets: readonly SheetModel[];
  readonly cells: readonly CellModel[];
  /** Its sheets and formulas, however many rows hold them. */
  readonly sign: string;
}

const inOrder = (cells: readonly CellModel[]): CellModel[] => cells.toSorted((a, b) => a.at.row - b.at.row || a.at.col - b.at.col);
const calls = (cells: readonly CellModel[], those: ReadonlySet<string>): boolean => cells.some((c) => c.formula === null || c.formula.functions.some((f) => those.has(f)));

function all(model: WorkbookModel): Circle[] {
  return circlesIn(model).map((circle) => {
    const sheets = model.sheets.filter((s) => circle.some((at) => at.sheet === s.key));
    const cells = sheets.flatMap((s) => inOrder(circle.flatMap((at) => (at.sheet === s.key ? (s.cells.get(at.row, at.col) ?? []) : []))));
    return { sheets, cells, sign: sheets.map((s) => `${s.name} ${[...new Set(cells.flatMap((c) => (c.at.sheet === s.key ? (c.formula?.relative ?? "") : [])))].join(" ")}`).join(" ") };
  });
}

const placesOf = (cells: readonly CellModel[]): CellModel["at"][] => cells.map((c) => c.at);
/** The cells of a circle on one way round, each reading the one after it. */
const wayIn = (model: WorkbookModel, cells: readonly CellModel[]): CellModel[] => wayRound(model, placesOf(cells)).flatMap((at) => cells.find((c) => keyOf(c.at) === keyOf(at)) ?? []);

/** Of a circle that a function leaves open, what the engine runs in, `circular` its cells there: each cell that reads itself, or else one way round. */
function runIn(model: WorkbookModel, c: Circle, circular: ReadonlySet<string>): Circle[] {
  const cells = c.cells.filter((x) => circular.has(keyOf(x.at)));
  const own = cells.filter((x) => wayIn(model, [x]).length > 0);
  return (own.length > 0 ? own.map((x) => [x]) : [wayIn(model, cells)]).flatMap((on) => (on.length === 0 ? [] : [{ ...c, cells: on, sheets: c.sheets.filter((s) => on.some((x) => x.at.sheet === s.key)) }]));
}

/** The circles that no function leaves open, and of the others those that the engine runs in; not one that only reads another. */
export function circlesRun(model: WorkbookModel, circular: ReadonlySet<string>): Circle[] {
  const run = all(model).flatMap((c) => {
    if (c.cells.length === 0 || calls(c.cells, PLACE)) return [];
    const isOpen = calls(c.cells, BRANCH);
    const on = isOpen ? runIn(model, c, circular) : [c];
    return on.length === 0 ? [] : [{ on, isOpen, whole: placesOf(c.cells) }];
  });
  const others = run.some((c) => c.isOpen) ? readingOthers(model, run.map((c) => c.whole)) : new Set();
  return run.flatMap((c) => (c.isOpen && others.has(c.whole) ? [] : c.on));
}

/** The circles of the workbook as it is now, the engine asked only where a function leaves one open. */
export async function circlesNow({ now, worked }: BookLook): Promise<Circle[]> {
  const isOpen = all(now.model).some((c) => calls(c.cells, BRANCH) && !calls(c.cells, PLACE));
  return circlesRun(now.model, isOpen ? (await worked()).circular : new Set());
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

/** "Shares!C2 reads Pot!B4, which reads Pot!B3, which reads Shares!C2"; of a few cells on one sheet the formulas. */
function round(model: WorkbookModel, { cells, sheets }: Circle): string {
  const name = ({ at }: CellModel): string => (sheets.length === 1 ? a1(at) : formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, sheets.find((s) => s.key === at.sheet)?.name ?? null));
  const way = sheets.length === 1 && cells.length <= NAMED ? cells : wayIn(model, cells);
  if (way.length === 0) return `${listed(cells.slice(0, NAMED).map(name))} among them`;
  if (sheets.length === 1 && way.length <= NAMED) return listed(inOrder(way).map(written));
  const [first = "", ...rest] = way.map(name);
  const more = way.length - ROUND;
  return `${first} reads ${[...(more > 0 ? rest.slice(0, ROUND - 1) : rest), first].join(", which reads ")}${more > 0 ? ` by way of ${more} more` : ""}`;
}

function loopFinding(model: WorkbookModel, loops: readonly Circle[]): Finding[] {
  const [first] = loops;
  const [sheet, ...more] = first?.sheets ?? [];
  if (first === undefined || sheet === undefined) return [];
  const all = loops.flatMap((c) => c.cells);
  return [{
    key: `circle ${first.sign}`,
    at: more.length === 0 ? cellsOn(sheet.name, placesOf(all)) : `sheets ${listed(first.sheets.map((s) => `"${s.name}"`))}`,
    seen: `${more.length === 0 ? "" : "their formulas "}read one another in a circle, ${round(model, first)}${loops.length > 1 ? " to begin with" : ""}: ${EXCEL}`,
    fix: `Let one of ${loops.length > 1 ? "each circle" : "them"} read a cell that comes from none of the others`,
    rank: 1,
  }];
}

/** The cells of the circles and those that read them, at any depth (keyOf). */
export async function readInCircles(look: BookLook): Promise<ReadonlySet<string>> {
  const cells = (await circlesNow(look)).flatMap((c) => c.cells.map((x) => x.at));
  return new Set(cells.length === 0 ? [] : graphOf(look.now.model).closure(cells).map(keyOf));
}

/** The circles of formulas the old file did not hold, but for formulas left behind by rows or columns that moved, which are named as such. */
export async function circles(look: BookLook): Promise<Finding[]> {
  const { was, now } = look;
  const found = await circlesNow(look);
  if (found.length === 0) return [];
  const had = new Set(was === null ? [] : all(was.model).map((c) => c.sign));
  const stuck = was === null ? new Set<CellModel>() : stuckCells(was, now);
  const mine = found.filter((c) => !had.has(c.sign) && !c.cells.some((x) => stuck.has(x)));
  return [...Map.groupBy(mine, (c) => c.sheets.map((s) => s.name).join("\n")).values()].flatMap((on) => {
    const [sheet] = on[0]?.sheets ?? [];
    return [...(sheet === undefined ? [] : selfFinding(sheet, inOrder(on.filter((c) => c.cells.length === 1).flatMap((c) => c.cells)))), ...loopFinding(now.model, on.filter((c) => c.cells.length > 1))];
  });
}
