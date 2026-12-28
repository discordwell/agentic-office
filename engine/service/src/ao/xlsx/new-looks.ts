// A look line new in format.md, in a save whose sheet file inserts rows or columns, names lines as the folder laid them
// out, as every line the folder shows does: its look goes before the inserts, so it grows with the lines inserted
// inside its range, each taking the look of the line before it. Only along an axis where a range can name no line the
// folder shows does it mean other lines: rows or columns wholly inside the lines the inserts add, by the numbers or
// letters the sheet file writes them with right under their insert line, as the guide says, whatever the save deletes
// or inserts above them; or lines wholly past the sheet's last, as the save leaves the sheet. Each axis is read so on
// its own, and such a look goes once the inserts are made, its range as the save leaves the sheet. A look line, new or
// changed, whose end runs past its rows as laid out by exactly the rows the save inserts among them, onto rows that
// hold nothing or a total, names the rows after the insert too: it never gives its look to the rows past a table.
import { wholeAxis } from "../../core/sheet-ops/format-lines.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, parseA1, type Area } from "@agentic-office/types";
import { anchored } from "./changed.ts";
import { newLine, type SheetEdit } from "./edits.ts";
import { reachOf, type Reach } from "./format-calls.ts";
import { linesMoved } from "./lines-moved.ts";

type Axis = "rows" | "cols";

/**
 * The lines an insert adds, by the numbers the sheet file writes them with: from the line after which they go, plus
 * one on, however the save's other inserts and deletes move that line; and how far those moves shift them.
 */
interface NewLines {
  readonly first: number;
  readonly last: number;
  readonly shift: number;
}

/** The lines each insert of `axis` adds; after a line the save deletes, they take its place. */
function newLines(moves: readonly SheetEdit[], axis: Axis): NewLines[] {
  return moves.flatMap((m): NewLines[] => {
    if (m.kind !== "insert" || m.axis !== axis) return [];
    const shift = anchored(m.after, axis, moves) - m.after;
    return [{ first: m.after + 1, last: m.after + m.count, shift }];
  });
}

/** The lines, first and last, each insert of `axis` adds, as the save's moves leave the sheet. */
const added = (moves: readonly SheetEdit[], axis: Axis): [number, number][] =>
  newLines(moves, axis).map((s) => [s.first + s.shift, s.last + s.shift]);

/** Whether every line from `a` to `z` is one the spans hold. */
function within(spans: readonly [number, number][], a: number, z: number): boolean {
  let next = a;
  for (const [first, last] of spans.toSorted(([x], [y]) => x - y))
    if (first <= next && next <= last) next = last + 1;
  return next > z;
}

/** The axis along which a range names only lines the save's inserts add, as the save leaves the sheet. */
function inserted(r: Area, moves: readonly SheetEdit[]): Axis | null {
  if (within(added(moves, "rows"), r.top, r.bottom)) return "rows";
  return within(added(moves, "cols"), r.left, r.right) ? "cols" : null;
}

/**
 * How a range names its lines along an axis: as the folder laid them out ("laid"), as lines the save's inserts add, by
 * the numbers the sheet file writes them with ("new"), or as lines wholly past the sheet's last, as the save leaves the
 * sheet ("past").
 */
type Reading = "laid" | "new" | "past";

type Readings = Readonly<Record<Axis, Reading>>;

const LAID: Readings = { rows: "laid", cols: "laid" };

/** Each axis of a range read on its own; "past" only along an axis the save inserts lines on. */
function readings(r: Area, moves: readonly SheetEdit[], reach: Reach): Readings {
  const along = (axis: Axis, a: number, z: number, last: number): Reading => {
    const lines = newLines(moves, axis);
    if (within(lines.map((s) => [s.first, s.last]), a, z)) return "new";
    return lines.length > 0 && a > last ? "past" : "laid";
  };
  return {
    rows: along("rows", r.top, r.bottom, reach.bottom),
    cols: along("cols", r.left, r.right, reach.right),
  };
}

/**
 * A look line's rows as the save leaves the sheet when the line is written in the numbers after the save's row inserts:
 * its end runs past its rows as laid out by exactly the rows the save inserts among them, onto rows whose cells hold
 * nothing or a formula of another form than the cell above them, as a total; the rows past it keep their look. Null
 * for any other line, one on columns yet empty that ends on a row of data among them.
 */
function pastRows(
  r: Area,
  e: SheetEdit,
  edits: readonly SheetEdit[],
  model: WorkbookModel,
): [number, number] | null {
  if (wholeAxis(r) !== null || !("sheet" in e)) return null;
  const all = linesMoved(edits, e.sheet);
  const moves = all.filter((m) => m.axis === "rows");
  // Its letters must name the columns as laid out, whose cells say where the rows end.
  const across = all.some(
    (m) =>
      (m.kind === "insert" && m.axis === "cols" && m.after < r.right) ||
      (m.kind === "delete" && m.axis === "cols" && m.first <= r.right),
  );
  if (across) return null;
  const among = moves.flatMap((m) =>
    m.kind === "insert" && m.after >= r.top - 1 && m.after < r.bottom ? [m] : [],
  );
  const last = r.bottom - among.reduce((n, m) => n + m.count, 0);
  if (among.length === 0 || last < r.top || among.some((m) => m.after > last)) return null;
  const cut = moves.some((m) => m.kind === "delete" && m.first <= r.bottom && m.last >= r.top);
  if (cut) return null;
  const sheet = model.sheets.find((x) => x.name === e.sheet);
  if (sheet !== undefined && emptyBesideData(sheet, r, last)) return null;
  for (let col = r.left; col <= r.right; col++) {
    const form = sheet?.cells.get(last, col)?.formula?.relative ?? null;
    for (let row = last + 1; row <= r.bottom; row++) {
      const c = sheet?.cells.get(row, col);
      const other = c?.formula != null && c.formula.relative !== form;
      if (c !== undefined && c.input.kind !== "empty" && !other) return null;
    }
  }
  const own = edits.filter((x) => x.kind !== "tab" && x.sheet === e.sheet && !newLine(x));
  if (writes(own, last + 1, r)) return null;
  return [shifted(r.top, r.top - 1, "rows", moves), shifted(last + 1, last + 1, "rows", moves) - 1];
}

/**
 * Whether a range whose columns hold nothing down to row `last` goes on over a row of data in other columns: its own
 * cells do not say where its rows end, and that row is one the folder shows.
 */
function emptyBesideData(s: SheetModel, r: Area, last: number): boolean {
  const filled = (row: number): CellModel[] => s.cells.row(row).filter(isFilled);
  const own = (c: CellModel): boolean => c.at.col >= r.left && c.at.col <= r.right;
  for (let row = r.top; row <= last; row++) if (filled(row).some(own)) return false;
  const totals = (c: CellModel): boolean =>
    c.formula != null && c.formula.relative !== s.cells.get(c.at.row - 1, c.at.col)?.formula?.relative;
  for (let row = last + 1; row <= r.bottom; row++) {
    const cells = filled(row);
    if (cells.length > 0 && !cells.some(totals)) return true;
  }
  return false;
}

/** Whether a cell or fill edit writes a cell of rows `from` to the area's last, in its columns. */
export function writes(edits: readonly SheetEdit[], from: number, r: Area): boolean {
  return edits.some((x) => {
    const p = x.kind === "set" ? parseA1(x.at) : x.kind === "fill" ? parseA1(x.range) : null;
    if (p?.ok !== true) return false;
    const a = p.range;
    return a.bottom >= from && a.top <= r.bottom && a.right >= r.left && a.left <= r.right;
  });
}

/** A look line format.md adds: a range given a look, not columns given a width. */
const newLook = (e: SheetEdit): e is Extract<SheetEdit, { kind: "look" }> =>
  e.kind === "look" &&
  e.from.file === "format.md" &&
  e.from.before === "" &&
  e.from.after !== "" &&
  e.target.width === undefined;

/**
 * The save's edits, each new look line whose range can name no line the folder shows along an axis marked to go after
 * the inserts: one wholly inside the lines they add, by the numbers the sheet file writes them with, or wholly past the
 * sheet's last row or column with the save's own cells and fills in, along an axis the save inserts lines on. Its range
 * then names lines as the save leaves the sheet, each axis as it is read, so a new column over the data rows reaches
 * a row inserted among them, and a new row is the one its cells are written on in the sheet file whatever the save
 * deletes or inserts above it. `asGiven`: every range names the lines that the workbook had, as the edits of a call do,
 * and a new line only where it had none of that number.
 */
export function lateLooks(edits: readonly SheetEdit[], model: WorkbookModel, asGiven = false): SheetEdit[] {
  const reaches = new Map<string, Reach>();
  const reachIn = (sheet: string): Reach => {
    const known = reaches.get(sheet);
    if (known !== undefined) return known;
    const own = edits.filter((x) => x.kind !== "tab" && x.sheet === sheet && !newLine(x));
    const reach = reachOf(model, sheet, own, false);
    reaches.set(sheet, reach);
    return reach;
  };
  return edits.map((e) => {
    if (e.kind !== "look" || e.from.after === "" || e.target.width !== undefined) return e;
    const p = parseA1(e.target.range);
    if (!p.ok) return e;
    const past = pastRows(p.range, e, edits, model);
    if (past !== null) {
      const range = formatA1({ ...p.range, top: past[0], bottom: past[1] }, null);
      const target = { ...e.target, range };
      return { ...e, late: true, past: true, named: e.target.range, target };
    }
    if (!newLook(e)) return e;
    const moves = linesMoved(edits, e.sheet);
    const { bottom = 0, right = 0 } = (asGiven ? model.sheets.find((s) => s.name === e.sheet)?.used : null) ?? {};
    if (p.range.top <= bottom && p.range.left <= right) return e;
    const read = readings(p.range, moves, reachIn(e.sheet));
    if (read.rows === "laid" && read.cols === "laid") return e;
    const now = grown(p.range, moves, read);
    // Lines the folder shows that the save deletes: the look goes on them before the deletes, so on no cell, and never
    // on the lines that take their numbers.
    if (now === null) return e;
    const range = formatA1(now, null);
    return { ...e, late: true, named: e.target.range, target: { ...e.target, range } };
  });
}

/** Line `n` of the folder as the save's moves leave it, less the lines its deletes take up to line `upTo`. */
function shifted(n: number, upTo: number, axis: Axis, moves: readonly SheetEdit[]): number {
  let to = n;
  for (const m of moves) {
    if (m.kind === "insert" && m.axis === axis && m.after < n) to += m.count;
    if (m.kind === "delete" && m.axis === axis)
      to -= Math.max(0, Math.min(m.last, upTo) - m.first + 1);
  }
  return to;
}

/** Lines `a` to `z` along `axis`, read as `how` says, as the save's moves leave them. */
function linesNow(
  a: number,
  z: number,
  axis: Axis,
  how: Reading,
  moves: readonly SheetEdit[],
): [number, number] {
  if (how === "past") return [a, z];
  if (how === "laid") return [shifted(a, a - 1, axis, moves), shifted(z, z, axis, moves)];
  const lines = newLines(moves, axis);
  const at = (n: number): number =>
    n + (lines.find((s) => s.first <= n && n <= s.last)?.shift ?? 0);
  return [at(a), at(z)];
}

/**
 * A range as the save's moves leave it, each axis read as `read` says: by default as the folder laid it out, grown by
 * the lines inserted inside it; null: gone. Whole columns keep every row, and whole rows every column.
 */
export function grown(r: Area, moves: readonly SheetEdit[], read: Readings = LAID): Area | null {
  const whole = wholeAxis(r);
  const [top, bottom] =
    whole === "cols" ? [r.top, r.bottom] : linesNow(r.top, r.bottom, "rows", read.rows, moves);
  const [left, right] =
    whole === "rows" ? [r.left, r.right] : linesNow(r.left, r.right, "cols", read.cols, moves);
  return bottom < top || right < left ? null : { top, left, bottom, right };
}

/**
 * A look that goes before the inserts, as the file now numbers its lines: its range grown by the lines inserted inside
 * it and by those inserted right after its last line along each axis, which take that line's look; how many of those
 * there are, by axis; null: gone.
 */
function earlyPlace(
  r: Area,
  moves: readonly SheetEdit[],
): { readonly now: Area; readonly next: Readonly<Record<Axis, number>> } | null {
  const now = grown(r, moves);
  if (now === null) return null;
  const whole = wholeAxis(r);
  const after = (axis: Axis, end: number): number =>
    axis === whole
      ? 0
      : moves.reduce(
          (n, m) => (m.kind === "insert" && m.axis === axis && m.after === end ? n + m.count : n),
          0,
        );
  const next = { rows: after("rows", r.bottom), cols: after("cols", r.right) };
  return { now: { ...now, bottom: now.bottom + next.rows, right: now.right + next.cols }, next };
}

/** The words for the lines inserted right after a look's range that take its look, "" when none. */
function nextWords(place: NonNullable<ReturnType<typeof earlyPlace>>): string {
  const { now, next } = place;
  const parts = (["rows", "cols"] as const).flatMap((axis) => {
    const n = next[axis];
    if (n === 0) return [];
    const [one, last] =
      axis === "rows"
        ? ["row", `row ${now.bottom - n}`]
        : ["column", columnLetters(now.right - n)];
    const what = n === 1 ? `the ${one}` : `the ${n} ${one}s`;
    return [`${what} inserted after ${last}, which take${n === 1 ? "s" : ""} its look`];
  });
  return parts.length === 0 ? "" : `, with ${parts.join(" and ")}`;
}

/** Whether a late look landed on other numbers along `axis` than format.md wrote. */
function renumbered(named: string | undefined, r: Area, axis: Axis): boolean {
  const p = named === undefined ? null : parseA1(named);
  if (p?.ok !== true) return false;
  const ends = (x: Area): string =>
    axis === "rows" ? `${x.top}:${x.bottom}` : `${x.left}:${x.right}`;
  return ends(p.range) !== ends(r);
}

/** Where a look a sheet's own line gave its cell went, whose words name the cell: "" where the file still names it so. */
function ownPlace(e: Extract<SheetEdit, { kind: "look" }>, r: Area, moves: readonly SheetEdit[]): string {
  const area = e.late === true ? r : grown(r, moves);
  if (area === null) return ", on no cell, as the save deletes its lines";
  const now = formatA1(area, null);
  return now === (e.named ?? e.target.range) ? "" : `, on ${now} as the file now numbers it`;
}

/**
 * Where a look the save wrote went, as the file now numbers its lines, on a sheet whose lines the save inserted or
 * deleted, so that a range read otherwise than meant shows in the receipt; "" elsewhere.
 */
export function lookPlace(e: SheetEdit, written: readonly SheetEdit[]): string {
  if (e.kind !== "look" || e.from.after === "" || e.target.width !== undefined) return "";
  const p = parseA1(e.target.range);
  const moves = linesMoved(written, e.sheet);
  if (!p.ok || moves.length === 0) return "";
  const r = p.range;
  if (e.from.file !== "format.md") return ownPlace(e, r, moves);
  const axis = e.late === true ? inserted(r, moves) : null;
  if (axis !== null) {
    const n = axis === "rows" ? r.bottom - r.top + 1 : r.right - r.left + 1;
    const now = renumbered(e.named, r, axis) ? " as the file now numbers it" : "";
    const what = `the inserted ${axis === "rows" ? "row" : "column"}${n === 1 ? "" : "s"}`;
    return `, on ${formatA1(r, null)}${now}, ${what}`;
  }
  if (e.past === true) return `, read as the rows after the insert, on ${formatA1(r, null)}`;
  if (e.late === true) return `, on ${formatA1(r, null)} as the file now numbers it`;
  const place = earlyPlace(r, moves);
  return place === null
    ? ", on no cell, as the save deletes its lines"
    : `, on ${formatA1(place.now, null)} as the file now numbers it${nextWords(place)}`;
}

/** The cells a look or a fill the save wrote covers, as the file now numbers them; null where it covers none. */
export function areaNow(e: SheetEdit, written: readonly SheetEdit[]): Area | null {
  if (e.kind !== "look" && e.kind !== "fill") return null;
  const p = parseA1(e.kind === "look" ? e.target.range : e.range);
  if (!p.ok) return null;
  const moves = linesMoved(written, e.sheet);
  if ((e.kind === "look" && e.late === true) || moves.length === 0) return p.range;
  return e.kind === "look" ? (earlyPlace(p.range, moves)?.now ?? null) : grown(p.range, moves);
}

/** A look edit that gives cells a look: not one that takes a look off, nor one of a column's width. */
export const givesLook = (e: SheetEdit): e is Extract<SheetEdit, { kind: "look" }> =>
  e.kind === "look" && e.from.after !== "" && e.target.width === undefined;

/**
 * The cells each look the save wrote gives its look, and each range line of two cells or more gives its formula, by
 * sheet, as the file now numbers and `named` names them; a look taken off, none.
 */
export function lookedCells(
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
): {
  readonly looks: { readonly sheet: string; readonly area: Area }[];
  readonly fills: { readonly sheet: string; readonly area: Area }[];
} {
  const cells = (of: (e: SheetEdit) => boolean): { sheet: string; area: Area }[] =>
    written.flatMap((e) => {
      const area = of(e) && "sheet" in e ? areaNow(e, written) : null;
      return area === null || !("sheet" in e) ? [] : [{ sheet: named(e.sheet), area }];
    });
  return { looks: cells(givesLook), fills: cells((e) => e.kind === "fill" && e.range.includes(":")) };
}
