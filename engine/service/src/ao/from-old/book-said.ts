// What the receipt says of an old workbook and the one made from it: every cell held against the one in its place,
// and sheets, formulas, notes, drawings and names counted in both.
import type { CellValue } from "@agentic-office/contracts";
import { columnLetters } from "@agentic-office/types";
import type { BookCell, BookSheet, BookStands } from "./book-types.ts";
import { countLine, leftSaid, plural, wordsLine, type Compared } from "./said.ts";

/** The days between the first of 1900's count and of 1904's: one day has both numbers. */
const SHIFT = 1462;
const NEAR = 1e-9;
const SHOWN = 5;

type Pair = readonly [BookSheet, BookSheet];

/** A cell of a sheet and what stands there in each file; undefined for nothing. */
interface Met {
  readonly at: string;
  readonly was: BookCell | undefined;
  readonly now: BookCell | undefined;
  /** Its formula reads the clock or draws a number by chance, itself or through another cell. */
  readonly clock: boolean;
}

const near = (a: number, b: number): boolean => Math.abs(a - b) <= NEAR * Math.max(1, Math.abs(a), Math.abs(b));
const lines = (s: string): string => s.replace(/\r\n?/gu, "\n");
const asNumber = (v: CellValue): number | null => (v.kind === "number" ? v.n : v.kind === "bool" ? Number(v.b) : null);

/** Whether two values are one; `shift` where one file counts its days from 1904 and the other from 1900. */
function alike(a: CellValue, b: CellValue, shift: number): boolean {
  const [m, n] = [asNumber(a), asNumber(b)];
  if (m !== null && n !== null) return near(m, n) || (shift !== 0 && near(m + shift, n));
  if (a.kind === "text" && b.kind === "text") return lines(a.s) === lines(b.s);
  return a.kind === "error" && b.kind === "error" && a.e === b.e;
}

const LONG = 40;
function shown(c: BookCell | undefined): string {
  if (c === undefined) return "empty";
  const { value: v } = c;
  if (v.kind === "number") return String(Number(v.n.toPrecision(15)));
  if (v.kind === "bool") return v.b ? "TRUE" : "FALSE";
  if (v.kind === "error") return v.e;
  return `"${v.s.length > LONG ? `${v.s.slice(0, LONG)}...` : v.s}"`;
}

/** A sheet's name as a cell of it is written, and the cell: 'Low tide'!B4. */
function cellAt(sheet: string, at: string): string {
  const [row = "0", col = "0"] = at.split(",");
  const name = /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheet) ? sheet : `'${sheet.replaceAll("'", "''")}'`;
  return `${name}!${columnLetters(Number(col))}${row}`;
}

/** The sheets that are one in both files: by name, and one whose name changed by its place among those left. */
function paired(was: BookStands, now: BookStands): { readonly pairs: readonly Pair[]; readonly gone: readonly BookSheet[]; readonly come: readonly BookSheet[] } {
  const named = new Map(now.sheets.map((s) => [s.name.toLowerCase(), s] as const));
  const other = (s: BookSheet): BookSheet | undefined => {
    const same = named.get(s.name.toLowerCase());
    const there = now.sheets[was.sheets.indexOf(s)];
    return same ?? (was.sheets.length === now.sheets.length ? there : undefined);
  };
  const pairs = was.sheets.flatMap((s): Pair[] => {
    const o = other(s);
    return o === undefined ? [] : [[s, o]];
  });
  const met = new Set(pairs.map(([, o]) => o));
  return { pairs, gone: was.sheets.filter((s) => other(s) === undefined), come: now.sheets.filter((s) => !met.has(s)) };
}

function sheetLines(was: BookStands, now: BookStands): string[] {
  const { pairs, gone, come } = paired(was, now);
  return [
    ...gone.map((s) => `its sheet "${s.name}", with ${plural(s.cells.size, "cell")}`),
    ...come.map((s) => `a sheet "${s.name}" that the old file does not have`),
    ...pairs.flatMap(([a, b]) => [
      ...(a.name === b.name ? [] : [`its sheet "${a.name}" is named "${b.name}" now`]),
      ...(a.hidden === b.hidden ? [] : [`its ${a.hidden ? "hidden sheet" : "sheet"} "${a.name}" is ${b.hidden ? "hidden" : "shown"} now`]),
    ]),
  ];
}

/** The first few of some, each as `say` writes it, and how many more there are. */
function firstOf<T>(all: readonly T[], say: (one: T) => string, between = ", "): string {
  const more = all.length - SHOWN;
  return `${all.slice(0, SHOWN).map(say).join(between)}${more > 0 ? `${between === ", " ? "" : ";"} and ${more} more` : ""}`;
}

/** The cells that differ, the first few with what stood and stands there. */
const cellsLine = (what: string, met: readonly Met[], say = (m: Met) => `${m.at} ${shown(m.was)}, now ${shown(m.now)}`): string[] =>
  met.length === 0 ? [] : [`${what}: ${firstOf(met, say, "; ")}`];

function metIn([was, now]: Pair): Met[] {
  return [...new Set([...was.cells.keys(), ...now.cells.keys()])].map((at) => ({
    at: cellAt(now.name, at),
    was: was.cells.get(at),
    now: now.cells.get(at),
    clock: now.clock.has(at),
  }));
}

const NONE = { same: 0, plain: [], values: [], results: [], clock: [] } as const;

/** The cells of both files: how many are the same, and those that are not by what became of them. */
function cellsHeld(met: readonly Met[], shift: number): {
  readonly same: number;
  readonly plain: readonly Met[];
  readonly values: readonly Met[];
  readonly results: readonly Met[];
  readonly clock: readonly Met[];
} {
  if (met.length === 0) return NONE;
  const as = Map.groupBy(met, (m) => {
    const equal = m.was !== undefined && m.now !== undefined && alike(m.was.value, m.now.value, shift);
    if (m.was !== undefined && m.was.formula !== null && m.now !== undefined && m.now.formula === null) return "plain";
    if (equal) return "same";
    if (m.clock) return "clock";
    return m.was !== undefined && m.was.formula !== null ? "results" : "values";
  });
  const of = (k: string): readonly Met[] => as.get(k as "same") ?? [];
  return { same: of("same").length, plain: of("plain"), values: of("values"), results: of("results"), clock: of("clock") };
}

const count = (met: readonly Met[], one: string, many: string): string => `${met.length} ${met.length === 1 ? one : many}`;

function noteLines(pairs: readonly Pair[]): { readonly n: number; readonly lines: string[] } {
  const of = (at: 0 | 1): string[] => pairs.flatMap((p) => [...p[at].notes].map(([where, s]) => `${cellAt(p[1].name, where)}\n${lines(s).trim()}`));
  const [was, now] = [of(0), of(1)];
  const has = new Set(now);
  const gone = was.filter((n) => !has.has(n)).map((n) => n.split("\n")[0] ?? "");
  const said = gone.length === 0 ? [] : [`${gone.length} of its ${plural(was.length, "note")}: on ${firstOf(gone, (at) => at)}`];
  return { n: was.length, lines: said };
}

export function bookCompared(was: BookStands, now: BookStands): Compared {
  const { pairs } = paired(was, now);
  const shift = was.from1904 === now.from1904 ? 0 : was.from1904 ? SHIFT : -SHIFT;
  const held = cellsHeld(pairs.flatMap(metIn), shift);
  const notes = noteLines(pairs);
  const sheets = sheetLines(was, now);
  const names = was.names.filter((n) => !now.names.includes(n));
  const cells = was.sheets.reduce((n, s) => n + s.cells.size, 0);
  const formulas = was.sheets.reduce((n, s) => n + [...s.cells.values()].filter((c) => c.formula !== null).length, 0);
  const things = [["pictures", "picture"], ["charts", "chart"]] as const;
  const boxes = wordsLine("its text boxes and shapes", was.boxes, now.boxes);
  const allCells = held.plain.length + held.values.length + held.results.length === 0 && sheets.length === 0;
  return {
    same: [
      ...(sheets.length === 0 ? [plural(was.sheets.length, "sheet")] : []),
      ...(allCells ? [plural(cells, "cell")] : held.same === 0 ? [] : [`${held.same} of ${plural(cells, "cell")}`]),
      ...(allCells && formulas > 0 ? [`${plural(formulas, "formula")} with what ${formulas === 1 ? "it shows" : "they show"}`] : []),
      ...(notes.n > 0 && notes.lines.length === 0 ? [plural(notes.n, "note")] : []),
      ...things.flatMap(([k, what]) => (was[k] > 0 && was[k] === now[k] ? [plural(was[k], what)] : [])),
      ...(boxes.length === 0 && was.boxes.length > 0 ? [`${plural(was.boxes.length, "word")} in text boxes and shapes`] : []),
      ...(names.length === 0 && was.names.length > 0 ? [plural(was.names.length, "name")] : []),
    ],
    apart: [
      ...sheets,
      ...cellsLine(count(held.values, "cell holds another value", "cells hold another value"), held.values),
      ...cellsLine(count(held.results, "formula works out to another value", "formulas work out to another value"), held.results),
      ...cellsLine(count(held.plain, "formula is a plain value now", "formulas are plain values now"), held.plain, (m) => m.at),
      ...notes.lines,
      ...things.flatMap(([k, what]) => countLine(what, was[k], now[k])),
      ...boxes,
      ...(names.length === 0 ? [] : [`${names.length} of its ${plural(was.names.length, "name")}: ${names.join(", ")}`]),
    ],
    left: [
      ...(held.clock.length === 0
        ? []
        : [`${count(held.clock, "formula reads", "formulas read")} the clock or a chance number, so ${held.clock.length === 1 ? "it shows" : "they show"} another value than when the old file was saved: ${firstOf(held.clock, (m) => m.at)}.`]),
      ...(was.others === 0
        ? []
        : [`Its formulas read cells of ${plural(was.others, "other file")}, which ao did not open.`]),
      ...leftSaid(was, now.linked),
    ],
    unseen: "how each formula is written, number formats, colours, column widths, row heights, conditional formats, drop-down lists, which rows and columns are hidden and which cells merged, where links lead, what a chart draws and a name stands for, buttons and print set-up",
  };
}
