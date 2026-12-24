// A sheet's own settings that a script left on the old rows and columns when it put some in or took some out: the panes
// that keep the heading in view, the rows and columns repeated on each page, the cells that print and the filter. A
// library that writes the file moves the cells and none of these, and nothing on the sheet says so: the heading scrolls
// away, each page repeats the title over it, and the last rows are not on the paper. One line a sheet, with where each
// belongs now.
import { columnLetters, formatA1, parseA1, type Area } from "@agentic-office/types";
import type { SheetModel } from "../../core/sml/index.ts";
import { listEnd } from "./book-list-rows.ts";
import type { RowMap } from "./book-rows.ts";
import type { Sheets } from "./book-shifted.ts";
import { listed, type Finding } from "./things.ts";

/** A setting left behind: what it does now, where it belongs, and how openpyxl writes that. */
interface Left {
  readonly seen: string;
  readonly fix: string;
  /** Null where the cells to write are not known. */
  readonly code: string | null;
}
interface Span {
  readonly first: number;
  readonly last: number;
}
/** A sheet's rows or its columns: each old one with where it is now, and how one is named. */
interface Side {
  readonly word: "row" | "column";
  readonly now: RowMap["now"];
  readonly name: (n: number) => string;
}

const a1 = (r: Area): string => formatA1(r, null);
const spanSaid = ({ word, name }: Side, { first, last }: Span): string => (first === last ? `${word} ${name(first)}` : `${word}s ${name(first)} to ${name(last)}`);

/** Where line `n` stands now: its own place, else beside the nearest line towards `end` that is still there. */
function standsAt(now: RowMap["now"], n: number, end: number): number {
  const step = end < n ? -1 : 1;
  for (let k = n; k !== end + step; k += step) {
    const is = now.get(k);
    if (is !== undefined) return is + n - k;
  }
  return n;
}
const spanNow = ({ now }: Side, { first, last }: Span): Span => ({ first: standsAt(now, first, last), last: standsAt(now, last, first) });
const same = (a: Span | null, b: Span | null): boolean => a !== null && b !== null && a.first === b.first && a.last === b.last;

/** The panes kept as many lines as before while the last of those moved past them. */
function panesLeft(sides: readonly [Side, Side], s: SheetModel, to: SheetModel): Left[] {
  const [had, has] = [s.frozen, to.frozen];
  if (had === null || has === null || had.rows !== has.rows || had.cols !== has.cols) return [];
  const [rows, cols] = [had.rows, had.cols].map((n, k) => ({ was: n, is: n === 0 ? 0 : (sides[k as 0 | 1].now.get(n) ?? n) }));
  if (rows === undefined || cols === undefined) return [];
  const out = [rows, cols].flatMap(({ was, is }, k) => (is > was ? [[sides[k as 0 | 1], was, is] as const] : []));
  if (out.length === 0) return [];
  const at = `${columnLetters(Math.max(cols.was, cols.is) + 1)}${Math.max(rows.was, rows.is) + 1}`;
  const seen = out.map(([side, was, is]) => `its panes keep ${spanSaid(side, { first: 1, last: was })} in view, and what stood in ${side.word} ${side.name(was)} is in ${side.name(is)} now`);
  return [{ seen: seen.join("; "), fix: `freeze the panes at ${at}`, code: `freeze_panes = "${at}"` }];
}

/** Each page repeats the lines it did by their numbers, and others stand there now. */
function repeatsLeft(side: Side, had: Span | null, has: Span | null): Left[] {
  if (had === null || !same(had, has)) return [];
  const is = spanNow(side, had);
  if (same(is, had) || is.last < is.first) return [];
  const span = `${side.name(is.first)}:${side.name(is.last)}`;
  return [{ seen: `each page repeats ${spanSaid(side, had)}, and what stood there is in ${spanSaid(side, is)} now`, fix: `repeat ${spanSaid(side, is)}`, code: `print_title_${side.word === "row" ? "rows" : "cols"} = "${span}"` }];
}

const areaOf = (s: SheetModel): Area | null => {
  const read = parseA1(s.print.page.area ?? "");
  return read.ok && /^[A-Z]+\d+(?::[A-Z]+\d+)?$/u.test(s.print.page.area ?? "") ? read.range : null;
};
const holds = (s: SheetModel, r: Area): boolean => s.cells.rowNumbers().some((n) => n >= r.top && n <= r.bottom && s.cells.row(n).some((c) => c.at.col >= r.left && c.at.col <= r.right && c.input.kind !== "empty"));

/** The print area is the one it was, and lines that printed, or that went on from the last, stand past it now. */
function printLeft([rows, cols]: readonly [Side, Side], s: SheetModel, to: SheetModel): Left[] {
  const [had, used, uses] = [areaOf(s), s.used, to.used];
  if (had === null || used === null || uses === null || s.print.page.area !== to.print.page.area) return [];
  const [down, across] = [spanNow(rows, { first: had.top, last: had.bottom }), spanNow(cols, { first: had.left, last: had.right })];
  // Where all of the sheet printed, lines written on from the last are of what printed too.
  const on = (all: boolean, next: Area, end: number, to_: number): number => (all && holds(to, next) ? Math.max(end, to_) : end);
  const bottom = on(used.bottom <= had.bottom, { ...had, top: had.bottom + 1, bottom: had.bottom + 1 }, down.last, uses.bottom);
  const right = on(used.right <= had.right, { ...had, left: had.right + 1, right: had.right + 1 }, across.last, uses.right);
  const out = [
    ...(bottom > had.bottom && holds(to, { ...had, top: had.bottom + 1, bottom }) ? [spanSaid(rows, { first: had.bottom + 1, last: bottom })] : []),
    ...(right > had.right && holds(to, { ...had, left: had.right + 1, right }) ? [spanSaid(cols, { first: had.right + 1, last: right })] : []),
  ];
  if (out.length === 0) return [];
  // What went in over the first row, or before the first column, prints with the rest.
  const area = a1({ top: had.top === 1 ? 1 : down.first, left: had.left === 1 ? 1 : across.first, bottom: Math.max(bottom, had.bottom), right: Math.max(right, had.right) });
  return [{ seen: `its print area is still ${a1(had)}, so ${listed(out)} ${out.length === 1 && !out.join("").includes(" to ") ? "does" : "do"} not print`, fix: `print ${area}`, code: `print_area = "${area}"` }];
}

const filled = (s: SheetModel, row: number, col: number): boolean => (s.cells.get(row, col)?.input.kind ?? "empty") !== "empty";

/** How far a list goes on past a side of its filter: the last of its new columns there; `unsure`: the next one, where nothing tells whether it is of the list. */
interface Reach {
  readonly to: number;
  readonly unsure: number | null;
}
/**
 * The columns a change put in right beside the cells `at` of a filter that stood on `had`. One of the list has a heading
 * in the filter's first row and most of its rows filled; an empty or a hidden one is none.
 */
function reachOf(cols: Side, s: SheetModel, had: Area, to: SheetModel, at: Area, step: 1 | -1): Reach {
  const old = new Map([...cols.now].map(([was, is]) => [is, was]));
  const rows = to.cells.rowNumbers().filter((r) => r > at.top && r <= at.bottom);
  const isNew = (col: number): boolean => {
    const was = old.get(col) ?? null;
    // One that the filter held and that was pushed past its end has lost its button too.
    return was === null || (was >= had.left && was <= had.right ? a1(had) === a1(at) : !holds(s, { ...had, left: was, right: was }));
  };
  for (let col = step === 1 ? at.right : at.left; ; col += step) {
    const next = col + step;
    const count = rows.filter((r) => filled(to, r, next)).length;
    const isBare = count === 0 && !filled(to, at.top, next);
    if (next < 1 || isBare || !isNew(next) || to.cols.get(next)?.hidden === true) return { to: col, unsure: null };
    if (to.cells.get(at.top, next)?.input.kind !== "text" || count === 0 || count * 2 < rows.length) return { to: col, unsure: next };
  }
}

/** The filter's buttons stand on the cells they stood on, and its headings elsewhere; or its list goes on beside it. */
function filterLeft([rows, cols]: readonly [Side, Side], s: SheetModel, to: SheetModel): Left[] {
  const [had, has] = [s.autoFilter, to.autoFilter];
  if (had === null || has === null) return [];
  const [top, down, across] = [rows.now.get(had.top), spanNow(rows, { first: had.top, last: had.bottom }), spanNow(cols, { first: had.left, last: had.right })];
  /** The filter over the list from its headings down; `unsure`: what nothing tells to be of it. */
  const filter = (r: Area, end: number | null, unsure: readonly string[], besides = ""): Pick<Left, "fix" | "code"> => {
    const [is, isKnown] = [a1({ ...r, bottom: end ?? r.bottom }), end !== null && unsure.length === 0];
    if (isKnown) return { fix: `filter ${is}`, code: `auto_filter.ref = "${is}"` };
    const parts = [besides, unsure.length === 0 ? "" : `, with ${listed(unsure)} where that is of the list`, end === null ? ", down to the list's last row" : ""];
    return { fix: `set the filter anew over the list's headings in row ${String(r.top)}${parts.join("")}`, code: null };
  };
  if (a1(had) !== a1(has) || (top === had.top && across.first === had.left)) {
    const beside = { first: has.right + 1, last: reachOf(cols, s, had, to, has, 1).to };
    if (beside.last < beside.first) return [];
    const one = beside.first === beside.last;
    const end = listEnd(rows.now, s, had, to, has, a1(had) !== a1(has));
    return [{ seen: `its filter still ends at column ${columnLetters(has.right)}, so ${spanSaid(cols, beside)} beside it ${one ? "has no arrow and is" : "have no arrow and are"} left out of it`, ...filter({ ...has, right: beside.last }, end, [], `, with ${spanSaid(cols, beside)}`) }];
  }
  if (top === undefined) return [];
  const at: Area = { top, bottom: Math.max(top, down.last), left: across.first, right: across.last };
  const [before, after] = [reachOf(cols, s, had, to, at, -1), reachOf(cols, s, had, to, at, 1)];
  const added = [...(before.to < at.left ? [{ first: before.to, last: at.left - 1 }] : []), ...(after.to > at.right ? [{ first: at.right + 1, last: after.to }] : [])].map((x) => spanSaid(cols, x));
  const seen = `its filter's buttons stand on ${a1({ ...had, bottom: had.top })}, and the headings they stood on are ${a1({ ...at, bottom: top })} now${added.length === 0 ? "" : `, beside the new ${listed(added)} of the list`}`;
  const unsure = [before.unsure, after.unsure].flatMap((c) => (c === null ? [] : [`column ${columnLetters(c)}`]));
  return [{ seen, ...filter({ ...at, left: before.to, right: after.to }, listEnd(rows.now, s, had, to, at, false), unsure) }];
}

/** The settings each sheet still has word for word, while the cells they are for stand elsewhere. */
export function settingsLeft(x: Sheets): Finding[] {
  return [...x.now].flatMap(([s, to]): Finding[] => {
    if (s.kind !== "worksheet" || to.kind !== "worksheet") return [];
    const { now, resorted } = x.rows(s);
    // The rows of a list that was sorted stand in one another's places.
    const rows: Side = { word: "row", now: resorted ? new Map([...now.keys()].map((r) => [r, r])) : now, name: String };
    const cols: Side = { word: "column", now: x.cols(s).now, name: columnLetters };
    const left = [
      ...panesLeft([rows, cols], s, to),
      ...repeatsLeft(rows, s.print.titleRows, to.print.titleRows),
      ...repeatsLeft(cols, s.print.titleCols, to.print.titleCols),
      ...printLeft([rows, cols], s, to),
      ...filterLeft([rows, cols], s, to),
    ];
    if (left.length === 0) return [];
    const fix = listed(left.map((l) => l.fix));
    const code = left.flatMap((l) => l.code ?? []);
    return [
      {
        key: `settings left ${s.name}`,
        at: `sheet "${to.name}"`,
        seen: left.map((l) => l.seen).join("; "),
        fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)}${code.length === 0 ? "" : ` (openpyxl: ${code.join(", ")})`}`,
        rank: 2,
      },
    ];
  });
}
