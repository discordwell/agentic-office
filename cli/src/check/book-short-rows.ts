// Totals along a row that leave out a column of it: a month put in right before them, as a script that inserts a column
// leaves `=SUM(B2:E2)` beside the new F, and a column that one counted before the change. The figure looks right, and
// nothing on the sheet shows that it is not. A new column counts as one of theirs only where its heading goes on from
// those before it (book-next-period.ts) and the total's own heading names no set time: "Total", and not "Q1" or "Last
// 12 months". A chart that drew all of the months and ends before the new one is named likewise.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, parseA1, type Area } from "@agentic-office/types";
import { nextCols, type Next } from "./book-next-period.ts";
import { cellsOn } from "./book-places.ts";
import { totalIn } from "./book-short-totals.ts";
import type { BookLook } from "./parts.ts";

/** A heading over what all the columns come to. */
const WHOLE = /^(?:(?:grand|row|overall)\s+)?(?:totals?|sum|average|avg|mean|all|in all|ytd|year to date|to date|summe|gesamt|insgesamt|durchschnitt|somme|moyenne|suma|promedio|media|totale|totaal|gemiddelde)$/iu;
/** A title that names a set time. */
const TIMED = /\d|\p{L} (?:to|bis|à) \p{L}|\b(?:last|first|quarter|half)\b/iu;

type Cols = Pick<Area, "left" | "right">;
interface Short {
  readonly cell: CellModel;
  readonly takes: Area;
  /** The columns it leaves out, and what stands over the first and the last of them. */
  readonly out: Cols;
  readonly heads: readonly [string | null, string | null];
  readonly why: "new" | "before";
}

const wordsOf = (c: CellModel | undefined): string | null => (c?.input.kind === "text" && c.formula === null ? c.input.s.trim() : null);
const holdsFigure = (c: CellModel | undefined): boolean => c !== undefined && isFilled(c) && (c.formula === null ? c.input.kind === "number" : c.cached === null || c.cached.kind === "number");
const isAny = ({ left, right }: Cols, test: (col: number) => boolean): boolean => Array.from({ length: right - left + 1 }, (_, k) => left + k).some(test);
/** The first cell of a column above a row. */
const topOf = (sheet: SheetModel, col: number, under: number): CellModel | undefined =>
  sheet.cells.rowNumbers().filter((r) => r < under).flatMap((r) => sheet.cells.get(r, col) ?? []).find(isFilled);
const formulasOn = (sheet: SheetModel): CellModel[] => sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter((c) => c.formula !== null));

/** Months that were there, and those put in right after them. */
interface Run {
  readonly heading: number;
  readonly had: Cols;
  readonly put: Cols;
}
function runsOf(next: ReadonlyMap<number, Next>): Run[] {
  return [...next].flatMap(([col, { first, last, heading }]): Run[] => {
    if (col !== last + 1) return [];
    let right = col;
    while (next.get(right + 1)?.last === last) right++;
    return [{ heading: heading.at.row, had: { left: first, right: last }, put: { left: col, right } }];
  });
}
const headsOf = (sheet: SheetModel, row: number, { left, right }: Cols): Short["heads"] => [wordsOf(sheet.cells.get(row, left)), wordsOf(sheet.cells.get(row, right))];

/** The totals of the months that were there, in rows that have a figure for the new ones too. */
function besideNew(model: WorkbookModel, sheet: SheetModel, { heading, had, put }: Run): Short[] {
  return formulasOn(sheet).flatMap((cell): Short[] => {
    const { row, col } = cell.at;
    const t = row > heading && WHOLE.test(wordsOf(sheet.cells.get(heading, col)) ?? "") ? totalIn(model, sheet, cell) : null;
    if (t === null || t.on !== sheet || t.takes.top !== row || t.takes.bottom !== row || t.takes.left !== had.left || t.takes.right !== had.right) return [];
    return isAny(put, (c) => holdsFigure(sheet.cells.get(row, c))) ? [{ cell, takes: t.takes, out: put, heads: headsOf(sheet, heading, put), why: "new" }] : [];
  });
}

/** The totals that took columns in the old file which still stand under the same heading, and take them no more. */
function fewerThanBefore(was: WorkbookModel, old: SheetModel, now: WorkbookModel, sheet: SheetModel): Short[] {
  const own = formulasOn(old).flatMap((c) => totalIn(was, old, c) ?? []).filter((t) => t.on === old && t.takes.top === t.cell.at.row && t.takes.bottom === t.cell.at.row && t.takes.left < t.takes.right);
  if (own.length === 0) return [];
  const rows = rowsNow(old, sheet);
  const cols = colsNow(old, sheet, rows).now;
  return own.flatMap((had): Short[] => {
    const at = { row: rows.now.get(had.cell.at.row) ?? 0, col: cols.get(had.cell.at.col) ?? 0 };
    const has = totalIn(now, sheet, sheet.cells.get(at.row, at.col));
    const [left = 0, right = 0] = [cols.get(had.takes.left), cols.get(had.takes.right)];
    if (has === null || has.name !== had.name || has.on !== sheet || has.takes.top !== at.row || has.takes.bottom !== at.row || left === 0 || right === 0) return [];
    const { takes } = has;
    if (takes.left < left || takes.right > right || (takes.left === left) === (takes.right === right)) return [];
    const out = takes.left === left ? { left: takes.right + 1, right } : { left, right: takes.left - 1 };
    const from = new Map([...cols].map(([o, n]) => [n, o] as const));
    const [top, before] = [(c: number) => topOf(sheet, c, at.row), (c: number) => topOf(old, from.get(c) ?? 0, had.cell.at.row)];
    if (wordsOf(top(at.col)) !== wordsOf(before(at.col))) return [];
    if (!isAny(out, (c) => holdsFigure(sheet.cells.get(at.row, c))) || isAny(out, (c) => JSON.stringify(top(c)?.input) !== JSON.stringify(before(c)?.input))) return [];
    return [{ cell: has.cell, takes, out, heads: [wordsOf(top(out.left)), wordsOf(top(out.right))], why: "before" }];
  });
}

const spanSaid = ({ left, right }: Cols): string => (left === right ? `column ${columnLetters(left)}` : `columns ${columnLetters(left)} to ${columnLetters(right)}`);
const outSaid = (out: Cols, [first, last]: Short["heads"]): string =>
  `${spanSaid(out)}${first === null || last === null ? "" : out.left === out.right ? `, "${first}"` : `, "${first}" to "${last}"`}`;

/** The formula with its range over the columns it leaves out too. */
function mended({ cell, takes, out }: Short): string {
  const { stored = "", refs = [] } = cell.formula ?? {};
  const [start, end] = refs[0]?.span ?? [0, 0];
  const [from = "", to = ""] = stored.slice(start, end).split(":");
  const over = (ref: string, col: number): string => ref.replace(/[A-Z]+(?=\$?\d+$)/iu, columnLetters(col));
  return `=${stored.slice(0, start)}${over(from, Math.min(takes.left, out.left))}:${over(to, Math.max(takes.right, out.right))}${stored.slice(end)}`;
}

function finding(sheet: SheetModel, of: readonly Short[]): Finding[] {
  const [t] = of;
  if (t === undefined) return [];
  const { cell, takes, out, heads, why } = t;
  const many = of.length > 1;
  const at = `${columnLetters(cell.at.col)}${cell.at.row}`;
  return [{
    key: `shorttotal ${sheet.name} ${at}`,
    at: cellsOn(sheet.name, of.map((x) => x.cell.at)),
    seen: `${many ? "total" : "totals"} ${spanSaid(takes)} and ${many ? "leave" : "leaves"} out ${outSaid(out, heads)}, ${why === "new" ? "new beside them" : `which ${many ? "they" : "it"} counted before`}`,
    fix: `Make ${many ? `${at} \`${mended(t)}\`, and the others so` : `it \`${mended(t)}\``}, or say in your reply why ${spanSaid(out)} ${out.left === out.right ? "is" : "are"} not counted`,
    rank: 1,
  }];
}

/** The charts whose every series draws all the months that were there, a row each, and none of the new ones. */
function chartsBefore(model: WorkbookModel, sheet: SheetModel, { heading, had, put }: Run): Finding[] {
  const ends = (ref: string | null): boolean => {
    const read = ref === null || ref.startsWith('"') ? null : parseA1(ref);
    return read?.ok === true && read.whole === null && read.sheet === sheet.name && read.range.top === read.range.bottom && read.range.left === had.left && read.range.right === had.right;
  };
  return model.sheets.flatMap((on) =>
    on.charts.filter((c) => c.series.length > 0 && c.series.every((s) => ends(s.values)) && !TIMED.test(c.title ?? "")).map((c): Finding => ({
      key: `endsbeside ${on.name} ${c.n}`,
      at: `sheet "${on.name}", chart ${c.n}${c.title === null || c.title === "" ? "" : ` "${c.title}"`}`,
      seen: `draws ${spanSaid(had)}${on === sheet ? "" : ` of ${sheet.name}`} and leaves out ${outSaid(put, headsOf(sheet, heading, put))}, new beside them`,
      fix: `Have each of its series and their categories read on to column ${columnLetters(put.right)}, or say in your reply why it ends before`,
      rank: 1,
    })),
  );
}

export function shortRows(look: BookLook): Finding[] {
  const { was, now } = look;
  if (was === null) return [];
  const next = nextCols(look);
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => {
    if (sheet.kind !== "worksheet") return [];
    const runs = runsOf(next.get(sheet) ?? new Map<number, Next>());
    const all = new Map([...fewerThanBefore(was.model, old, now.model, sheet), ...runs.flatMap((r) => besideNew(now.model, sheet, r))].map((t) => [t.cell, t] as const));
    const groups = Map.groupBy(all.values(), (t) => [t.cell.at.col, t.takes.left, t.takes.right, t.out.left, t.out.right, t.why].join("|"));
    return [...[...groups.values()].flatMap((of) => finding(sheet, of)), ...runs.flatMap((r) => chartsBefore(now.model, sheet, r))];
  });
}
