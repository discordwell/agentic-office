// Everything a reader of the file given back sees different: each cell with another value or formula, rows, columns and
// sheets put in and taken out, looks, and the lines of the other parts. Rows that only moved are no change: each cell
// is held against the one it was, and each line's addresses are carried through the moves.
import { lineText, lookOf, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { renameSheet } from "@agentic-office/service/core/formula";
import { orderOf } from "@agentic-office/service/core/refs";
import type { CellModel, Habits, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { placedAt } from "@agentic-office/service/folder/xlsx";
import { columnLetters, parseA1, type Area, type SheetKey, type ValueInput } from "@agentic-office/types";
import { withIds } from "../change-id.ts";
import type { Reason } from "../types.ts";
import { addressOf, cellSaid, cellsSaid, meets } from "./address.ts";
import { cellOf, commentsOn } from "./cells.ts";
import type { Named } from "./lines.ts";
import { carried, carriedSheet, movedIn, movesOf, shifted, type Moves } from "./moves.ts";
import type { InMemory } from "./session.ts";
import type { BookCell, BookChange, BookMoved, BookPart } from "./types.ts";

export interface Compared {
  readonly before: InMemory;
  readonly after: InMemory;
  /** The edits the save wrote. */
  readonly written: readonly SheetEdit[];
  readonly editOf: (e: SheetEdit) => number | undefined;
  /** Those of the country whose Excel shows the cells. */
  readonly habits: Habits;
  /** Why a formula has no value in the file given back, by its cell there, "Hires!E7". */
  readonly empty: (cell: string) => Reason;
}

/** One sheet in both files, with where its lines went. */
interface Pair {
  readonly was: SheetModel;
  readonly now: SheetModel;
  readonly moves: Moves;
}
type Made = Omit<BookChange, "id" | "edit" | "followed">;

const at = (c: CellModel): string => cellSaid(c.at.row, c.at.col);
const said = (c: CellModel, model: WorkbookModel): string => `${at(c)}: ${lineText(c, model)}`.trimEnd();

/** Whether a cell holds anything, a blank too, which a reader does not see and a formula does. */
const holds = (c: CellModel): boolean => c.input.kind !== "empty" || c.cached !== null;

/** A side's cells as data and as words. */
export class Cells {
  readonly #model: WorkbookModel;
  readonly #side: InMemory;
  readonly #habits: Habits;
  readonly #comments = new Map<SheetKey, ReturnType<typeof commentsOn>>();

  constructor(side: InMemory, habits: Habits) {
    this.#side = side;
    this.#habits = habits;
    this.#model = side.book.model;
  }

  data(s: SheetModel, row: number, col: number): BookCell {
    const comments = this.#comments.get(s.key) ?? commentsOn(s);
    this.#comments.set(s.key, comments);
    return cellOf(this.#model, s, row, col, comments, this.#habits);
  }

  filled = (s: SheetModel, row: number): readonly CellModel[] => s.cells.row(row).filter(holds);

  /** The line that shows a cell. */
  lineAt(s: SheetModel, row: number, col: number): string {
    const key = this.#side.placesOn(s).keyOf(row, col);
    return addressOf(s.name, key.startsWith("row ") ? `${row}:${row}` : key);
  }

  /** The words of a row: its line, or its cells' where each has one of its own. */
  rowWords(s: SheetModel, row: number): string {
    return this.#side.placesOn(s).rowLine(row)?.text ?? this.filled(s, row).map((c) => said(c, this.#model)).join(" · ");
  }

  /** Whether a row has a line of its own. */
  hasLine = (s: SheetModel, row: number): boolean => this.#side.placesOn(s).rowLine(row) !== null;
}

export function changesOf(x: Compared): { readonly changes: BookChange[]; readonly moved: BookMoved[] } {
  const [before, after] = [x.before.book.model, x.after.book.model];
  const [was, now] = [new Cells(x.before, x.habits), new Cells(x.after, x.habits)];
  const lines = x.written.filter((e) => e.kind === "insert" || e.kind === "delete");
  const pairs = after.sheets.flatMap((s): Pair[] => {
    const old = before.sheets.find((b) => b.key === s.key);
    return old === undefined ? [] : [{ was: old, now: s, moves: movesOf(old, lines.filter((l) => l.sheet === old.name || l.sheet === s.name)) }];
  });
  const made: Made[] = [
    ...sheetsChanged(x, pairs, was, now),
    ...pairs.flatMap((p) => cellsChanged(x, p, pairs, was, now)),
    ...pairs.flatMap((p) => looksChanged(x, p)),
    ...pairs.flatMap(filterChanged),
    ...linesChanged(x, pairs),
  ];
  const asked = askedIn(x, pairs);
  const changes = made.map((c) => {
    const edit = asked(c);
    return { ...c, ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  const tabs = before.sheets.flatMap((s): BookMoved[] => {
    const to = pairs.find((p) => p.was === s)?.now.name ?? null;
    return to === s.name ? [] : [{ sheet: s.name, axis: "sheet", to }];
  });
  return { changes: withIds(changes), moved: [...tabs, ...pairs.flatMap((p) => movedIn(p.was, p.moves))] };
}

const none = { held: [], holds: [] } as const;
const NEW = { oldLine: null, oldCells: null } as const;

/** Sheets put in, taken out, moved, renamed, hidden or set to print another way. */
function sheetsChanged({ before, after }: Compared, pairs: readonly Pair[], was: Cells, now: Cells): Made[] {
  const line = (side: InMemory, name: string): Named | undefined => side.beside.find((l) => l.part === "sheets" && l.line === name);
  const words = (l: Named | undefined): string => (l?.text ?? "").replace(/^\d+\. /u, "");
  const all = (s: SheetModel, of: Cells): BookCell[] => s.cells.rowNumbers().flatMap((row) => of.filled(s, row).map((c) => of.data(s, row, c.at.col)));
  const paired = new Set(pairs.map((p) => p.now.key));
  const order = after.book.model.sheets.filter((s) => paired.has(s.key)).map((s) => s.key);
  const had = before.book.model.sheets.filter((s) => paired.has(s.key)).map((s) => s.key);
  const moved = outOfOrder(had, order);
  return [
    ...before.book.model.sheets.flatMap((s): Made[] =>
      paired.has(s.key) ? [] : [{ kind: "removed", part: "sheets", line: s.name, oldLine: s.name, oldCells: null, was: words(line(before, s.name)), now: null, sheet: s.name, cells: null, held: all(s, was), holds: [] }],
    ),
    ...after.book.model.sheets.flatMap((s): Made[] => {
      const [text, pair] = [words(line(after, s.name)), pairs.find((p) => p.now.key === s.key)];
      if (pair === undefined) return [{ kind: "added", part: "sheets", line: s.name, ...NEW, was: null, now: text, sheet: s.name, cells: null, held: [], holds: all(s, now) }];
      const old = words(line(before, pair.was.name));
      const same = old === text || carriedSheet(old, pair.moves) === text;
      if (same && !moved.has(s.key)) return [];
      return [{ kind: same ? "moved" : "text", part: "sheets", line: s.name, oldLine: pair.was.name, oldCells: null, was: old, now: text, sheet: s.name, cells: null, ...none }];
    }),
  ];
}

/** The fewest of `now` that moved to come from the order `was`. */
function outOfOrder<T>(was: readonly T[], now: readonly T[]): ReadonlySet<T> {
  const place = new Map(was.map((k, n) => [k, n]));
  // The longest run of them still in order, of one that ends at each.
  const best: { readonly keys: readonly T[]; readonly last: number }[] = [];
  for (const k of now) {
    const n = place.get(k) ?? 0;
    const on = best.filter((b) => b.last < n).toSorted((a, b) => b.keys.length - a.keys.length)[0];
    best.push({ keys: [...(on?.keys ?? []), k], last: n });
  }
  const stay = new Set(best.toSorted((a, b) => b.keys.length - a.keys.length)[0]?.keys ?? []);
  return new Set(now.filter((k) => !stay.has(k)));
}

const sameValue = (a: CellModel | undefined, b: CellModel | undefined): boolean => {
  const [x, y] = [valueKey(a), valueKey(b)];
  return x === y;
};
const isFilledBy = (c: CellModel): boolean => c.role === "array_member" || c.role === "spill_member" || c.role === "data_table_member";
function valueKey(c: CellModel | undefined): string | null {
  if (c === undefined) return null;
  const v = c.formula !== null || c.role !== "own" ? c.cached : c.input;
  if (v === null || v.kind === "empty") return null;
  return v.kind === "number" ? `n${v.n}` : v.kind === "text" ? `s${v.s}` : v.kind === "bool" ? `b${v.b}` : v.kind === "error" ? `e${v.e}` : null;
}

function cellsChanged(x: Compared, { was: s, now: t, moves }: Pair, pairs: readonly Pair[], was: Cells, now: Cells): Made[] {
  const [before, after] = [x.before.book.model, x.after.book.model];
  const order = orderOf(before);
  const changes = pairs.flatMap((p) => p.moves.changes);
  const renamed = pairs.filter((p) => p.was.name !== p.now.name);
  /** Whether the formula reads what it read: the same text, or that text through the moves and the new names. */
  const sameFormula = (a: CellModel, b: CellModel): boolean => {
    if (a.formula?.stored === b.formula?.stored) return true;
    if (a.formula === null || b.formula === null || changes.length + renamed.length === 0) return false;
    const moved = shifted(a.formula.stored, s, order, changes);
    return renamed.reduce((text, p) => renameSheet(text, p.was.name, p.now.name)?.text ?? text, moved) === b.formula.stored;
  };
  const base = { part: "cells" as const, sheet: t.name };
  const out: (Made & { readonly row: number; readonly col: number })[] = [];
  const cell = (a: CellModel | undefined, b: CellModel | undefined, row: number, col: number): void => {
    // A cell that another one's formula fills is there with no value too, and is told where it had one or is new.
    const had = a !== undefined && holds(a);
    const has = b !== undefined && (holds(b) || (isFilledBy(b) && (had || a === undefined || !isFilledBy(a))));
    if (!had && !has) return;
    if (a !== undefined && b !== undefined && had && has && sameValue(a, b) && sameFormula(a, b)) return;
    // What was taken out has the address it had.
    const name = has || a === undefined ? cellSaid(row, col) : at(a);
    const older = had && a !== undefined ? { oldLine: was.lineAt(s, a.at.row, a.at.col), oldCells: at(a) } : NEW;
    const why = has && b !== undefined && (b.formula !== null || isFilledBy(b)) && b.cached === null ? x.empty(addressOf(t.name, name)) : undefined;
    out.push({
      ...base,
      kind: !had ? "added" : has ? "text" : "removed",
      line: has ? now.lineAt(t, row, col) : a === undefined ? addressOf(s.name, name) : was.lineAt(s, a.at.row, a.at.col),
      ...older,
      was: had && a !== undefined ? said(a, before) : null,
      now: has && b !== undefined ? said(b, after) : null,
      cells: name,
      held: had && a !== undefined ? [was.data(s, a.at.row, a.at.col)] : [],
      holds: has ? [now.data(t, row, col)] : [],
      ...(why === undefined ? {} : { empty: why }),
      row,
      col,
    });
  };
  const [newRows, newCols] = [new Set<number>(), new Set<number>()];
  // A row that no write reached is the same object in both books, and reads the same where nothing moved.
  const still = changes.length + renamed.length === 0;
  for (const row of t.cells.rowNumbers()) {
    if (still && t.cells.row(row) === s.cells.row(row)) continue;
    const from = moves.wasRow(row);
    if (from === null) {
      newRows.add(row);
      continue;
    }
    for (const b of t.cells.row(row)) {
      const col = moves.wasCol(b.at.col);
      if (col === null) newCols.add(b.at.col);
      else cell(s.cells.get(from, col), b, row, b.at.col);
    }
  }
  const [goneRows, goneCols] = [new Set<number>(), new Set<number>()];
  for (const row of s.cells.rowNumbers()) {
    if (still && t.cells.row(row) === s.cells.row(row)) continue;
    const to = moves.row(row);
    if (to === null) {
      goneRows.add(row);
      continue;
    }
    for (const a of s.cells.row(row)) {
      const col = moves.col(a.at.col);
      if (col === null) goneCols.add(a.at.col);
      else if (t.cells.get(to, col) === undefined) cell(a, undefined, to, col);
    }
  }
  // Rows and columns put in or taken out hold cells or none.
  if (moves.any)
    for (const e of x.written) {
      if ((e.kind !== "insert" && e.kind !== "delete") || (e.sheet !== s.name && e.sheet !== t.name)) continue;
      const [gone, fresh] = e.axis === "rows" ? [goneRows, newRows] : [goneCols, newCols];
      if (e.kind === "delete") for (let n = e.first; n <= e.last; n++) gone.add(n);
      else {
        const top = e.axis === "rows" ? moves.row(e.after + 1) : moves.col(e.after + 1);
        for (let n = 1; top !== null && n <= e.count; n++) fresh.add(top - n);
      }
    }
  const whole = (kind: "added" | "removed", row: number): Made & { readonly row: number; readonly col: number } => {
    const [sheet, of] = kind === "added" ? [t, now] : [s, was];
    const cells = of.filled(sheet, row).map((c) => of.data(sheet, row, c.at.col));
    const text = of.rowWords(sheet, row);
    const name = `${row}:${row}`;
    const line = addressOf(sheet.name, name);
    const older = kind === "added" ? NEW : { oldLine: line, oldCells: name };
    return { ...base, sheet: sheet.name, kind, line, ...older, was: kind === "added" ? null : text, now: kind === "added" ? text : null, cells: name, held: kind === "added" ? [] : cells, holds: kind === "added" ? cells : [], row, col: 0 };
  };
  const column = (kind: "added" | "removed", col: number): Made & { readonly row: number; readonly col: number } => {
    const [sheet, of] = kind === "added" ? [t, now] : [s, was];
    const cells = sheet.cells.rowNumbers().flatMap((row) => {
      const c = sheet.cells.get(row, col);
      return c !== undefined && holds(c) ? [of.data(sheet, row, col)] : [];
    });
    const name = `${columnLetters(col)}:${columnLetters(col)}`;
    const text = `${name}: ${cells.map((c) => c.shown || (c.formula ?? "")).join(" | ")}`.trimEnd();
    const line = addressOf(sheet.name, name);
    const older = kind === "added" ? NEW : { oldLine: line, oldCells: name };
    return { ...base, sheet: sheet.name, kind, line, ...older, was: kind === "added" ? null : text, now: kind === "added" ? text : null, cells: name, held: kind === "added" ? [] : cells, holds: kind === "added" ? cells : [], row: 0, col };
  };
  return [
    ...[...goneRows].map((row) => whole("removed", row)),
    ...[...goneCols].map((col) => column("removed", col)),
    ...[...newRows].map((row) => whole("added", row)),
    ...[...newCols].map((col) => column("added", col)),
    ...inRows(out, t, now, s, moves),
  ]
    .toSorted((a, b) => a.row - b.row || a.col - b.col)
    .map(({ row: _, col: __, ...c }) => c);
}

/** Cells written in a row that was empty, as the one row they make where it has a line of its own. */
function inRows<C extends Made & { readonly row: number; readonly col: number }>(cells: readonly C[], t: SheetModel, now: Cells, s: SheetModel, moves: Moves): C[] {
  const rows = Map.groupBy(cells, (c) => c.row);
  return [...rows].flatMap(([row, own]) => {
    const from = moves.wasRow(row);
    const first = own[0];
    if (!now.hasLine(t, row) || first === undefined || own.length < 2 || own.some((c) => c.kind !== "added" || c.empty !== undefined)) return own;
    if (from !== null && s.cells.row(from).some((c) => holds(c))) return own;
    const cols = own.map((c) => c.col);
    const cells = cellsSaid({ top: row, bottom: row, left: Math.min(...cols), right: Math.max(...cols) });
    return [{ ...first, line: addressOf(t.name, `${row}:${row}`), now: now.rowWords(t, row), cells, holds: own.flatMap((c) => c.holds) }];
  });
}

/** Cells that look another way, in rectangles that changed alike, and the sizes of rows and columns. */
/** The filter buttons of a sheet over other cells than before, but for those that only stand elsewhere. */
function filterChanged({ was: s, now: t, moves }: Pair): Made[] {
  const said = (a: Area | null): string | null => (a === null ? null : cellsSaid(a));
  const [had, has] = [said(s.autoFilter), said(t.autoFilter)];
  if ((s.autoFilter === null ? null : said(moves.area(s.autoFilter))) === has) return [];
  const [oldLine, line] = [had, has].map((cells, k) => (cells === null ? null : `looks:${addressOf(k === 0 ? s.name : t.name, cells)}`));
  const words = (cells: string | null): string | null => (cells === null ? null : `${cells}: filter`);
  return [{ ...none, kind: had === null ? "added" : has === null ? "removed" : "text", part: "looks", sheet: t.name, line: line ?? oldLine ?? "", oldLine: oldLine ?? null, was: words(had), now: words(has), cells: has ?? had, oldCells: had }];
}

function looksChanged({ before, after }: Compared, { was: s, now: t, moves }: Pair): Made[] {
  const [a, b] = [before.book.model.styles, after.book.model.styles];
  const base = { kind: "format" as const, part: "looks" as const, sheet: t.name, ...none };
  const open: { area: { top: number; bottom: number; left: number; right: number }; was: string; now: string }[] = [];
  const plain = lookOf(a, 0 as never);
  const words = (l: ReturnType<typeof lookOf>): string => (l === undefined || l.words.length === 0 ? "plain" : l.words.join(" · "));
  const same = new Map<string, boolean>();
  for (const row of t.cells.rowNumbers()) {
    const from = moves.wasRow(row);
    if (from === null || t.cells.row(row) === s.cells.row(from)) continue;
    let run: (typeof open)[number] | null = null;
    for (const c of t.cells.row(row)) {
      const col = moves.wasCol(c.at.col);
      if (col === null) continue;
      const old = s.cells.get(from, col);
      // A cell filled only now is told of whole, with its look.
      if (holds(c) && (old === undefined || !holds(old))) continue;
      // A cell the file did not hold took the look of its row or column.
      const xf = old?.xf ?? s.rows.get(from)?.xf ?? s.cols.get(col)?.xf ?? null;
      const key = `${xf}|${c.xf}`;
      let alike = same.get(key);
      if (alike === undefined) {
        const [x, y] = [xf === null ? plain : lookOf(a, xf), lookOf(b, c.xf)];
        alike = words(x) === words(y);
        same.set(key, alike);
      }
      if (alike) continue;
      const [x, y] = [words(xf === null ? plain : lookOf(a, xf)), words(lookOf(b, c.xf))];
      if (run !== null && run.was === x && run.now === y && run.area.right === c.at.col - 1) run.area.right = c.at.col;
      else open.push((run = { area: { top: row, bottom: row, left: c.at.col, right: c.at.col }, was: x, now: y }));
    }
  }
  // Runs of one look change one under the other are one rectangle.
  const areas: typeof open = [];
  for (const r of open) {
    const over = areas.findLast((o) => o.area.bottom === r.area.top - 1 && o.area.left === r.area.left && o.area.right === r.area.right && o.was === r.was && o.now === r.now);
    if (over === undefined) areas.push(r);
    else over.area.bottom = r.area.bottom;
  }
  const looks = areas.map((r): Made => {
    const cells = cellsSaid(r.area);
    const [top, left] = [moves.wasRow(r.area.top) ?? r.area.top, moves.wasCol(r.area.left) ?? r.area.left];
    const oldCells = cellsSaid({ top, left, bottom: moves.wasRow(r.area.bottom) ?? top, right: moves.wasCol(r.area.right) ?? left });
    return { ...base, line: `looks:${addressOf(t.name, cells)}`, cells, oldLine: `looks:${addressOf(s.name, oldCells)}`, oldCells, was: `${cells}: ${r.was}`, now: `${cells}: ${r.now}` };
  });
  return [...looks, ...sizes(base, "widths", s, t, moves), ...sizes(base, "heights", s, t, moves), ...merged(base, s, t, moves)];
}

/** The widths or heights that changed, and what is hidden or shown again. */
function sizes(base: Pick<Made, "kind" | "part" | "sheet" | "held" | "holds">, what: "widths" | "heights", s: SheetModel, t: SheetModel, moves: Moves): Made[] {
  const [a, b] = what === "widths" ? [s.cols, t.cols] : [s.rows, t.rows];
  const [back, name] = what === "widths" ? [moves.wasCol, columnLetters] : [moves.wasRow, String];
  const words = (p: { readonly size: number | null; readonly hidden: boolean } | undefined): string =>
    p?.hidden === true ? "hidden" : p?.size === undefined || p.size === null ? "auto" : String(Math.round(p.size * 100) / 100);
  const by = new Map<string, { was: string; now: string; at: number[] }>();
  const seen = new Set([...b.keys(), ...[...a.keys()].flatMap((n) => (what === "widths" ? moves.col(n) : moves.row(n)) ?? [])]);
  for (const n of [...seen].toSorted((x, y) => x - y)) {
    const from = back(n);
    if (from === null) continue;
    const [was, now] = [words(a.get(from)), words(b.get(n))];
    if (was === now) continue;
    const had = by.get(`${was}|${now}`) ?? { was, now, at: [] };
    had.at.push(n);
    by.set(`${was}|${now}`, had);
  }
  if (by.size === 0) return [];
  const list = (which: "was" | "now"): string => `${what}: ${[...by.values()].map((g) => `${runs(g.at, name)} ${g[which]}`).join(" · ")}`;
  return [{ ...base, line: `looks:${addressOf(t.name, what)}`, cells: null, oldLine: `looks:${addressOf(s.name, what)}`, oldCells: null, was: list("was"), now: list("now") }];
}

/** 1, 2, 3 and 7 as "A:C G". */
function runs(ns: readonly number[], name: (n: number) => string): string {
  const out: [number, number][] = [];
  for (const n of ns) {
    const last = out.at(-1);
    if (last !== undefined && last[1] === n - 1) last[1] = n;
    else out.push([n, n]);
  }
  return out.map(([a, z]) => (a === z ? name(a) : `${name(a)}:${name(z)}`)).join(" ");
}

function merged(base: Pick<Made, "kind" | "part" | "sheet" | "held" | "holds">, s: SheetModel, t: SheetModel, moves: Moves): Made[] {
  const was = new Map(s.merges.flatMap((m) => { const to = moves.area(m); return to === null ? [] : [[cellsSaid(to), cellsSaid(m)] as const]; }));
  const now = new Set(t.merges.map(cellsSaid));
  const gone = [...was].flatMap(([to, cells]): Made[] => {
    const line = `looks:${addressOf(s.name, cells)}`;
    return now.has(to) ? [] : [{ ...base, kind: "removed", line, cells, oldLine: line, oldCells: cells, was: `${cells}: merged`, now: null }];
  });
  const fresh = [...now].filter((m) => !was.has(m)).map((cells): Made => ({ ...base, kind: "added", line: `looks:${addressOf(t.name, cells)}`, cells, ...NEW, was: null, now: `${cells}: merged` }));
  return [...gone, ...fresh];
}

const OTHERS: ReadonlySet<BookPart> = new Set(["rules", "charts", "names"]);
const isBeside = (l: Named): boolean => /^(?:note|link):/u.test(l.line);

/** Rules, charts, names and tables, comments and links: a line each, held against its line in the file given. */
function linesChanged({ before, after }: Compared, pairs: readonly Pair[]): Made[] {
  const pairOf = new Map(pairs.map((p) => [p.now.name, p]));
  const own = (l: Named): boolean => OTHERS.has(l.part) || isBeside(l);
  const out: Made[] = [];
  const book = [...pairs.map((p) => p.now.name), null];
  for (const name of book) {
    const pair = name === null ? undefined : pairOf.get(name);
    const old = before.beside.filter((l) => own(l) && l.sheet === (pair?.was.name ?? null));
    const now = after.beside.filter((l) => own(l) && l.sheet === name);
    // A comment's words are its author's, whatever cells they name: only its own cell moves.
    const words = (l: Named): string => {
      if (pair === undefined) return inNames(l.text, pairs).trim();
      const colon = isBeside(l) ? l.text.indexOf(":") : l.text.length;
      return `${carried(l.text.slice(0, colon), pair.moves)}${l.text.slice(colon)}`.trim();
    };
    const left = Map.groupBy(old, (l) => `${l.part}|${words(l)}`);
    const fresh = now.filter((l) => {
      const same = left.get(`${l.part}|${l.text.trim()}`);
      return same?.shift() === undefined;
    });
    const gone = [...left.values()].flat();
    const nameOf = (l: Named): string => (pair === undefined ? l.line : carried(l.line.replace(/^[a-z]+:.*!/u, (m) => m), pair.moves));
    // A rule that takes more cells in has another name: it is the one that says the same of them.
    const says = (text: string): string => text.slice(text.indexOf(": ") + 1);
    for (const l of fresh) {
      const named = gone.findIndex((g) => g.part === l.part && (nameOf(g) === l.line || g.line === l.line));
      const k = named < 0 && l.part === "rules" ? gone.findIndex((g) => g.part === l.part && says(words(g)) === says(l.text)) : named;
      const [g] = k < 0 ? [] : gone.splice(k, 1);
      if (g !== undefined && g.text.trim() === l.text.trim()) continue;
      out.push({ kind: g === undefined ? "added" : "text", part: l.part, line: l.line, sheet: l.sheet, cells: l.cells, oldLine: g?.line ?? null, oldCells: g?.cells ?? null, was: g?.text.trim() ?? null, now: l.text.trim(), ...none });
    }
    for (const g of gone) {
      // A comment or a link of a row taken out went with it.
      if (pair !== undefined && isBeside(g) && g.areas.every((a) => pair.moves.area(a) === null)) continue;
      out.push({ kind: "removed", part: g.part, line: g.line, sheet: g.sheet, cells: g.cells, oldLine: g.line, oldCells: g.cells, was: g.text.trim(), now: null, ...none });
    }
  }
  return out;
}

/** A name's words through the moves of the sheets it names, and under the names they have now. */
const inNames = (text: string, pairs: readonly Pair[]): string =>
  pairs.reduce((t, p) => (p.was.name === p.now.name ? t : t.replace(` (on ${p.was.name})`, () => ` (on ${p.now.name})`)), text).replace(/('(?:[^']|'')+'|[^\s!':,(]+)!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)/gu, (all, sheet: string, cells: string) => {
    const name = sheet.replace(/^'(.*)'$/su, "$1").replaceAll("''", "'");
    const p = pairs.find((q) => q.was.name === name);
    return p === undefined ? all : `${p.was.name === p.now.name ? sheet : addressOf(p.now.name, "").slice(0, -1)}!${carried(cells, p.moves)}`;
  });

/** Which edit asked for a change: the one that names its cells or its line. */
function askedIn(x: Compared, pairs: readonly Pair[]): (c: Made) => number | undefined {
  const cells = new Map<string, number>();
  const valued: { readonly sheet: string; readonly area: Area; readonly edit: number }[] = [];
  const places: { readonly part: BookPart; readonly sheet: string | null; readonly area: Area | null; readonly cells?: string; readonly gone: boolean; readonly edit: number }[] = [];
  // A sheet that the call renames is told of by either name.
  const nameNow = new Map(pairs.map((p) => [p.was.name, p.now.name]));
  for (const e of x.written) {
    const edit = x.editOf(e);
    if (edit === undefined) continue;
    if (e.kind === "tab") {
      const { add, to, rename, move, hide, unhide, open, delete: gone } = e.item;
      const name = gone ?? add ?? to ?? rename ?? move ?? hide ?? unhide ?? open ?? null;
      places.push({ part: "sheets", sheet: name, area: null, gone: gone !== undefined, edit });
      continue;
    }
    const pair = pairs.find((p) => p.was.name === e.sheet || p.now.name === e.sheet);
    const sheet = pair?.now.name ?? e.sheet;
    const moves = pair?.moves;
    const area = (range: string): Area | null => {
      const p = parseA1(range);
      return p.ok ? (moves === undefined ? p.range : moves.area(p.range)) : null;
    };
    const put = (a: Area | null): void => {
      if (a === null) return;
      valued.push({ sheet, area: a, edit });
      if ((a.bottom - a.top + 1) * (a.right - a.left + 1) === 1) cells.set(`${sheet}!${cellsSaid(a)}`, edit);
      else places.push({ part: "cells", sheet, area: a, gone: false, edit });
    };
    switch (e.kind) {
      case "set":
      case "note": {
        const to = e.under === undefined ? area(e.at) : parsed(placedAt(e, x.written.filter((l) => "sheet" in l && l.sheet === e.sheet)));
        if (e.kind === "set") put(to);
        else places.push({ part: "cells", sheet, area: to, gone: false, edit });
        break;
      }
      case "fill":
        put(area(e.range));
        break;
      case "insert":
      case "delete": {
        const rows = e.axis === "rows";
        const span = (a: number, z: number): Area => (rows ? { top: a, bottom: z, left: 1, right: Infinity } : { top: 1, bottom: Infinity, left: a, right: z });
        if (e.kind === "delete") places.push({ part: "cells", sheet, area: span(e.first, e.last), gone: true, edit });
        else {
          const next = (rows ? moves?.row(e.after + 1) : moves?.col(e.after + 1)) ?? e.after + 1 + e.count;
          places.push({ part: "cells", sheet, area: span(next - e.count, next - 1), gone: false, edit });
        }
        break;
      }
      case "sort": {
        const on = { top: e.op.rows[0], bottom: e.op.rows[1], left: e.op.cols[0], right: e.op.cols[1] };
        // A cell another edit wrote went with its row.
        for (const [key, of] of [...cells]) {
          const p = parsed(key.slice(sheet.length + 1));
          const t = pair?.now;
          if (!key.startsWith(`${sheet}!`) || p === null || t === undefined || !meets(p, on)) continue;
          cells.delete(key);
          const wrote = x.written.find((w) => w.kind === "set" && x.editOf(w) === of && w.at === cellsSaid(p));
          const value = wrote?.kind === "set" ? plainOf(wrote.value) : null;
          const row = t.cells.rowNumbers().find((n) => n >= on.top && n <= on.bottom && valueKey(t.cells.get(n, p.left))?.slice(1) === value);
          if (row !== undefined) cells.set(`${sheet}!${cellSaid(row, p.left)}`, of);
        }
        places.push({ part: "cells", sheet, area: on, gone: false, edit });
        break;
      }
      case "look":
        if (e.target.table !== undefined) places.push({ part: "names", sheet: null, area: null, gone: false, edit });
        places.push({ part: "looks", sheet, area: e.late === true ? parsed(e.target.range) : area(e.target.range), gone: false, edit });
        break;
      case "lines":
        places.push({ part: "looks", sheet, area: null, gone: false, edit });
        break;
      case "rule":
        for (const a of [...e.rule.to, ...(e.rule.to.length === 0 ? e.rule.from : [])]) {
          const on = e.late === true ? a : (moves?.area(a) ?? a);
          if (e.rule.kind === "filter") places.push({ part: "looks", sheet, area: null, gone: false, edit });
          const cells = e.rule.to.map((x) => cellsSaid(e.late === true ? x : (moves?.area(x) ?? x))).join(" ");
          places.push({ part: e.rule.kind === "merge" ? "looks" : "rules", sheet, area: on, cells, gone: false, edit });
        }
        break;
      case "chart":
        places.push({ part: "charts", sheet, area: null, gone: false, edit });
        break;
      case "view":
        places.push({ part: "sheets", sheet, area: null, gone: false, edit });
        break;
    }
  }
  return (c) => {
    const area = c.cells === null ? null : parsed(c.cells.split(" ")[0] ?? "");
    const on = c.sheet === null ? null : (nameNow.get(c.sheet) ?? c.sheet);
    const gone = c.kind === "removed" && /^(?:\d+:\d+|[A-Z]+:[A-Z]+)$/u.test(c.cells ?? "");
    if (c.part === "cells" && !isBesideName(c.line) && c.cells !== null) {
      const own = cells.get(`${on}!${c.cells}`) ?? c.holds.map((h) => cells.get(`${h.sheet}!${h.cell}`)).find((k) => k !== undefined);
      if (own !== undefined) return own;
    }
    // The look a value brought with it, as a day its format, is of the edit that wrote the value.
    const asked = places.find(
      (p) =>
        p.part === c.part &&
        (p.sheet === on || p.sheet === c.sheet) &&
        (c.part !== "cells" || p.gone === gone) &&
        // A rule beside the one asked for grew with the rows it stands on.
        (c.part === "rules" && p.cells !== undefined && c.kind !== "removed" ? p.cells === c.cells : p.area === null || area === null || meets(p.area, area)),
    )?.edit;
    if (asked !== undefined || c.part !== "looks" || area === null) return asked;
    return valued.find((v) => v.sheet === on && meets(v.area, area))?.edit;
  };
}
/** A typed value as valueKey has it, without its kind. */
const plainOf = (v: ValueInput): string | null => (v === null ? null : typeof v === "object" ? String(Object.values(v)[0]) : String(v));
const isBesideName = (line: string): boolean => /^(?:note|link):/u.test(line);
const parsed = (cells: string | null): Area | null => {
  const p = cells === null ? null : parseA1(cells);
  return p?.ok === true ? p.range : null;
};
