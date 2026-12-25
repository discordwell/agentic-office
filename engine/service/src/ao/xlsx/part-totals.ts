// A total that takes part of the rows above it. It is no cell unlike its column, which holds what it adds up: a row of
// totals is said once, with the rows its first total takes and leaves out. One over rows that hold one formula, which
// the rows it leaves out do not, as a saving a year under two blocks of costs, is the total of those rows: it is not
// said at all. Nor is one over the rows down to its own that are a part by themselves, under a blank row or a heading,
// or that part a line above them: 25 by post and 15 by phone, of the 40 that answered. Nor is one whose closing line
// takes it and a line above its rows apart: what was in hand, less what was paid out; nor one that takes what two lines
// above its rows differ by, or come to multiplied, as hours and their rate do: those are how its rows were worked out.
import { isFilled, regionsOf, valueOf } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { parseA1, type Area } from "@agentic-office/types";

const PART = /^(.+)!([A-Z]+)(\d+) covers (\S+), not (\S+)$/u;
const nameOf = (s: string): string =>
  s.startsWith("'") && s.endsWith("'") ? s.slice(1, -1).replaceAll("''", "'") : s;

const area = (a1: string): Area | null => {
  const p = parseA1(a1);
  return p.ok ? p.range : null;
};

/** Whether each row the total takes holds one formula, by the cells it names from its own, and no other row does. */
function ownRows(s: SheetModel, takes: Area, rows: Area): boolean {
  const form = (row: number): string | null => s.cells.get(row, takes.left)?.formula?.relative ?? null;
  const own = form(takes.top);
  if (own === null) return false;
  for (let row = rows.top; row <= rows.bottom; row++)
    if ((form(row) === own) !== (row >= takes.top && row <= takes.bottom)) return false;
  return true;
}

/** One number, the rounding of a sum aside. */
const same = (a: number, b: number): boolean => Math.abs(a - b) <= 1e-9 * Math.max(Math.abs(a), Math.abs(b));

function numberAt(s: SheetModel, row: number, col: number): number | null {
  const c = s.cells.get(row, col);
  const v = c === undefined ? null : valueOf(c);
  return v?.kind === "number" ? v.n : null;
}

/** Whether a row parts the rows under it from those above: a blank one, or one of a heading that looks unlike them. */
function parts(s: SheetModel, row: number): boolean {
  const [cell, more] = s.cells.row(row).filter(isFilled);
  if (cell === undefined) return true;
  return more === undefined && valueOf(cell)?.kind === "text" && cell.xf !== s.cells.get(row + 1, cell.at.col)?.xf;
}

/** The rows of `out` whose cell of the total's column a formula reads by itself. */
const readOf = (s: SheetModel, at: { readonly row: number; readonly col: number }, out: Area): number[] =>
  (s.cells.get(at.row, at.col)?.formula?.refs ?? []).flatMap((r) => {
    if ((r.kind !== "cell" && r.kind !== "range") || (r.sheet !== null && r.sheet !== s.key)) return [];
    const { top, bottom, left, right } = r.range;
    return top === bottom && left === out.left && right === out.left && top >= out.top && top <= out.bottom ? [top] : [];
  });

/** Whether a column gives each row the total takes as a share of one line it leaves out, `=B6/$B$4`. */
const sharesOf = (s: SheetModel, takes: Area, out: Area): boolean =>
  s.cells.row(takes.top).some(({ at }) => {
    let lines = readOf(s, at, out);
    for (let row = takes.top + 1; row <= takes.bottom; row++) {
      const read = readOf(s, { row, col: at.col }, out);
      lines = lines.filter((x) => read.includes(x));
    }
    return lines.length > 0;
  });

/** Whether a formula under a total reads it and a line it leaves out each by itself, `=B2-B8`: counted in it, that line would count twice. */
const closes = (s: SheetModel, total: number, takes: Area, out: Area): boolean =>
  s.cells.rowNumbers().some((row) => {
    const at = { row, col: takes.left };
    return row > total && readOf(s, at, { ...out, top: total, bottom: total }).length > 0 && readOf(s, at, out).length > 0;
  });

const QUOTED = /"[^"]*"|'[^']*'/gu;
const LESS = /[\w)]\s*-/u;
const TIMES = /[*/]/u;

/**
 * Whether a row the total takes is worked out from lines it leaves out: one less another, `=B4-B3`, or two of them
 * multiplied, `=B2*B3`. Counted too, such a line would count twice, or be no amount at all. A share of one line is a row
 * beside it: `=B2*0.1`.
 */
const worksOut = (s: SheetModel, takes: Area, out: Area): boolean => {
  for (let row = takes.top; row <= takes.bottom; row++) {
    const lines = new Set(readOf(s, { row, col: takes.left }, out)).size;
    const formula = (s.cells.get(row, takes.left)?.formula?.stored ?? "").replace(QUOTED, "x");
    if (lines > 0 && (LESS.test(formula) || (lines > 1 && TIMES.test(formula) && !formula.includes("+")))) return true;
  }
  return false;
};

/** Whether the rows a total takes, down to the last above it, are a part by themselves or part a line above them. */
function ownPart(s: SheetModel, total: number, takes: Area, rows: Area): boolean {
  if (takes.top <= rows.top || takes.bottom < rows.bottom) return false;
  const out = { ...rows, bottom: takes.top - 1 };
  if (parts(s, out.bottom) || sharesOf(s, takes, out) || closes(s, total, takes, out) || worksOut(s, takes, out)) return true;
  const sum = numberAt(s, total, takes.left);
  if (sum === null || sum === 0 || takes.top === takes.bottom) return false;
  const above: number[] = [];
  for (let row = out.top; row <= out.bottom; row++) above.push(numberAt(s, row, takes.left) ?? 0);
  const all = above.reduce((x, y) => x + y, 0);
  // The first row it takes is itself what those above come to, as where a list goes on from a sum.
  const begins = numberAt(s, takes.top, takes.left);
  return above.some((n) => same(n, sum)) || same(all, sum) || (all !== 0 && begins !== null && same(all, begins));
}

/** Whether a row the total leaves out holds a figure for it, or a formula whose value is not known: a word there, as in a heading, is nothing to add. */
export function leavesFigures(s: SheetModel, takes: Area, rows: Pick<Area, "top" | "bottom">): boolean {
  for (let row = rows.top; row <= rows.bottom; row++) {
    if (row >= takes.top && row <= takes.bottom) continue;
    for (let col = takes.left; col <= takes.right; col++) {
      const cell = s.cells.get(row, col);
      if (numberAt(s, row, col) !== null || (cell?.formula != null && cell.cached === null)) return true;
    }
  }
  return false;
}

/** Whether a total of part of the rows above it is right as it stands. */
const rightSo = (s: SheetModel, total: number, takes: Area, rows: Area): boolean =>
  !leavesFigures(s, takes, rows) || ownRows(s, takes, rows) || ownPart(s, total, takes, rows);

/** A row of totals that take `takes` and leave out others of `rows`, the rows above it, each in its own column. */
interface ShortTotals {
  readonly sheet: SheetModel;
  readonly row: number;
  readonly cols: readonly number[];
  readonly takes: Area;
  readonly rows: Area;
}

/** The totals of a workbook that leave out rows above them, a row of totals once, as its first total takes them. */
export function shortTotals(model: WorkbookModel): ShortTotals[] {
  const all = model.sheets.flatMap((sheet) =>
    regionsOf(sheet, model).flatMap((r) =>
      r.columns.flatMap((p) =>
        p.departures.flatMap((d) => (d.kind === "total_partial" ? [{ sheet, row: d.at.row, col: d.at.col, takes: d.covers, rows: d.dataRows }] : [])),
      ),
    ),
  );
  const same = Map.groupBy(all, (t) => [String(t.sheet.key), t.row, t.takes.top, t.takes.bottom, t.rows.top, t.rows.bottom].join("|"));
  return [...same.values()].flatMap((of) => {
    const [first] = of;
    if (first === undefined || of.some((t) => rightSo(t.sheet, t.row, t.takes, t.rows))) return [];
    return [{ sheet: first.sheet, row: first.row, cols: of.map((t) => t.col), takes: first.takes, rows: first.rows }];
  });
}

interface Totals {
  readonly first: string;
  readonly more: readonly string[];
  /** One of the row's totals is right as it stands, and so are the others, which take the same rows. */
  readonly right: boolean;
}

/** The departures but for those of totals over part of their rows, and what is said of these, a row of totals once. */
export function partTotals(
  model: WorkbookModel,
  departs: readonly string[],
): { readonly rest: string[]; readonly said: string[] } {
  const rows = new Map<string, Totals>();
  const rest = departs.filter((d) => {
    const [, sheet = "", col = "", row = "", takes = "", all = ""] = PART.exec(d) ?? [];
    const s = model.sheets.find((x) => x.name === nameOf(sheet));
    const [t, a] = [area(takes), area(all)];
    if (s === undefined || t === null || a === null) return true;
    const key = [sheet, row, t.top, t.bottom, a.top, a.bottom].join("|");
    const known = rows.get(key);
    const right = known?.right === true || rightSo(s, Number(row), t, a);
    rows.set(key, known === undefined ? { first: d, more: [], right } : { ...known, more: [...known.more, `${col}${row}`], right });
    return false;
  });
  const said = [...rows.values()].flatMap(({ first, more, right }) => {
    const like = more.length === 0 ? "" : `, and ${more.join(", ")} likewise`;
    return right ? [] : [`a total leaves out rows above it: ${first}${like}`];
  });
  return { rest, said };
}
