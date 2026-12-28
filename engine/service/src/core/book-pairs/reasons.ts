// Which of the results that differ between two workbooks have a reason in the file: a cell they read is another one now,
// or its result is, or lines went in or were taken out among what they read. A result with none is the doing of the
// program that worked it out.
import type { Area, RangeAt, SheetKey } from "@agentic-office/types";
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { rangesRead } from "../calc/index.ts";
import type { CellModel, DefinedName, FormulaRef, SheetModel, WorkbookModel } from "../sml/index.ts";
import type { CellDiff, SheetDiff } from "./diff.ts";

/** So many rows a block holds, as a power of two; and a word of one. */
const [BLOCK, WORD] = [10, 5];
/** Rows of a column, asked for by a stretch of them: a bit for each, so that they may come in any order. */
class RowSet {
  /** A block is there where it holds a row. */
  readonly #blocks = new Map<number, Uint32Array>();

  add(row: number): void {
    let words = this.#blocks.get(row >> BLOCK);
    if (words === undefined) this.#blocks.set(row >> BLOCK, (words = new Uint32Array(1 << (BLOCK - WORD))));
    const at = (row & ((1 << BLOCK) - 1)) >> WORD;
    words[at] = (words[at] ?? 0) | (1 << (row & 31));
  }

  /** Whether one of them is between two rows, these among them. */
  meets(top: number, bottom: number): boolean {
    const [first, last] = [top >> BLOCK, bottom >> BLOCK];
    if (last - first > this.#blocks.size) return [...this.#blocks.keys()].some((b) => b >= first && b <= last && this.#holds(b, top, bottom));
    for (let b = first; b <= last; b++) if (this.#holds(b, top, bottom)) return true;
    return false;
  }

  #holds(block: number, top: number, bottom: number): boolean {
    const words = this.#blocks.get(block);
    if (words === undefined) return false;
    const start = block << BLOCK;
    const [from, to] = [Math.max(0, top - start), Math.min((1 << BLOCK) - 1, bottom - start)];
    for (let w = from >> WORD; w <= to >> WORD; w++) {
      const above = w === from >> WORD ? -1 << (from & 31) : -1;
      const under = w === to >> WORD ? -1 >>> (31 - (to & 31)) : -1;
      if (((words[w] ?? 0) & above & under) !== 0) return true;
    }
    return false;
  }
}

/** The changed places of one file, asked for by area. */
class Places {
  readonly #rows = new Map<SheetKey, Map<number, RowSet>>();
  readonly #areas = new Map<SheetKey, Area[]>();

  add(sheet: SheetKey, row: number, col: number): void {
    let cols = this.#rows.get(sheet);
    if (cols === undefined) this.#rows.set(sheet, (cols = new Map()));
    let rows = cols.get(col);
    if (rows === undefined) cols.set(col, (rows = new RowSet()));
    rows.add(row);
  }
  addArea(sheet: SheetKey, a: Area): void {
    this.#areas.set(sheet, [...(this.#areas.get(sheet) ?? []), a]);
  }
  /** Whether one of them stands in the area. */
  meets(sheet: SheetKey, a: Area): boolean {
    if (this.#areas.get(sheet)?.some((b) => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right) === true) return true;
    for (const [col, rows] of this.#rows.get(sheet) ?? []) if (col >= a.left && col <= a.right && rows.meets(a.top, a.bottom)) return true;
    return false;
  }
}

/** The names and tables of a book that lead elsewhere, or are not there, in the other. */
function ledElsewhere(a: WorkbookModel, b: WorkbookModel): ReadonlySet<string> {
  const nameIn = (m: WorkbookModel): Map<string, string> => new Map(m.names.map((n) => [n.name.toLowerCase(), n.formula]));
  const [had, has] = [nameIn(a), nameIn(b)];
  const out = new Set([...had.keys(), ...has.keys()].filter((n) => had.get(n) !== has.get(n)));
  // One that uses such a name leads elsewhere with it.
  const all = [...a.names, ...b.names];
  for (let n = -1; n !== out.size; ) {
    n = out.size;
    if (n > 0) for (const x of all) if (x.refs.some((r) => r.kind === "name" && out.has(r.name.toLowerCase()))) out.add(x.name.toLowerCase());
  }
  return out;
}

/** The areas a formula reads, names and tables followed; null for one that no reading of its text tells. */
function areasRead(m: WorkbookModel, on: SheetKey, refs: readonly FormulaRef[], seen: ReadonlySet<DefinedName> = new Set()): readonly RangeAt[] | null {
  const out: RangeAt[] = [];
  for (const r of refs) {
    if (r.kind === "cell" || r.kind === "range") out.push({ sheet: r.sheet ?? on, ...r.range });
    else if (r.kind === "whole_rows") out.push({ sheet: r.sheet ?? on, top: r.first, bottom: r.last, left: 1, right: MAX_COLS });
    else if (r.kind === "whole_cols") out.push({ sheet: r.sheet ?? on, top: 1, bottom: MAX_ROWS, left: r.first, right: r.last });
    else if (r.kind === "three_d") {
      const at = r.sheets.map((k) => m.sheets.findIndex((s) => s.key === k)).sort((x, y) => x - y);
      for (const s of m.sheets.slice(at[0], (at[1] ?? 0) + 1)) out.push({ sheet: s.key, ...r.range });
    } else if (r.kind === "structured") {
      const table = m.sheets.flatMap((s) => s.tables).find((t) => (r.table === null ? t.range.sheet === on : t.name.toLowerCase() === r.table.toLowerCase()));
      if (table !== undefined) out.push(table.range);
    } else if (r.kind === "name") {
      const name = m.names.find((n) => n.name.toLowerCase() === r.name.toLowerCase());
      if (name === undefined || seen.has(name)) continue;
      const its = areasRead(m, on, name.refs, new Set([...seen, name]));
      if (its === null) return null;
      out.push(...its);
    }
  }
  return out;
}

const PASSES = 12;

/** What a workbook remembers of the others that its formulas read, as one text. */
const linkedIn = (m: WorkbookModel): string => JSON.stringify(m.links.map((l) => [l.target, l.sheets.map((s) => [s.name, [...s.cells]]), [...l.names]]));

/** Tells whether a result that differs has its reason; `gone` and `fresh`: the sheets taken out and put in; `isRenamed`: one was named anew. */
export function reasoned(old: WorkbookModel, now: WorkbookModel, sheets: readonly SheetDiff[], gone: readonly SheetModel[], fresh: readonly SheetModel[], isRenamed: boolean): (c: CellDiff) => boolean {
  const followed = sheets.flatMap((s) => s.cells.filter((c) => c.followed).map((c) => ({ c, s })));
  if (followed.length === 0) return () => true;
  const [had, has] = [new Places(), new Places()];
  let changed = gone.length + fresh.length > 0 || isRenamed;
  const whole: Area = { top: 1, bottom: MAX_ROWS, left: 1, right: MAX_COLS };
  for (const s of gone) had.addArea(s.key, whole);
  for (const s of fresh) has.addArea(s.key, whole);
  const isLinkedAnew = (old.links.length > 0 || now.links.length > 0) && linkedIn(old) !== linkedIn(now);
  if (isLinkedAnew) changed = true;
  const readsLink = (c: CellModel | undefined): boolean => c?.formula?.refs.some((r) => r.kind === "external" || (r.kind === "name" && now.names.some((n) => n.name.toLowerCase() === r.name.toLowerCase() && n.refs.some((x) => x.kind === "external")))) === true;
  for (const s of sheets) {
    const [a, b] = [s.old.key, s.now.key];
    for (const c of s.cells) {
      if (c.followed) continue;
      had.add(a, c.was.row, c.was.col);
      has.add(b, c.is.row, c.is.col);
      changed = true;
    }
    const row = (n: number): Area => ({ top: n, bottom: n, left: 1, right: MAX_COLS });
    const col = (n: number): Area => ({ top: 1, bottom: MAX_ROWS, left: n, right: n });
    for (const n of s.rowsRemoved) had.addArea(a, row(n));
    for (const n of s.colsRemoved) had.addArea(a, col(n));
    for (const n of s.rowsAdded) has.addArea(b, row(n));
    for (const n of s.colsAdded) has.addArea(b, col(n));
    for (const { first, last } of s.map.rows.reordered) had.addArea(a, { top: first, bottom: last, left: 1, right: MAX_COLS });
    for (const { first, last } of s.map.cols.reordered) had.addArea(a, { top: 1, bottom: MAX_ROWS, left: first, right: last });
    for (const x of s.strips) {
      had.addArea(a, { top: 1, bottom: MAX_ROWS, ...x.old });
      has.addArea(b, { top: 1, bottom: MAX_ROWS, ...x.now });
      changed = true;
    }
    if (s.rowsRemoved.length + s.rowsAdded.length + s.colsAdded.length + s.colsRemoved.length + s.map.rows.reordered.length + s.map.cols.reordered.length > 0) changed = true;
  }
  const out = new Set<CellDiff>();
  const hasMoved = sheets.some((s) => !s.map.rows.same || !s.map.cols.same || s.strips.length > 0);
  const names = ledElsewhere(old, now);
  if (names.size > 0) changed = true;
  if (!changed) return () => false;
  const readsName = (c: CellModel | undefined): boolean => c?.formula?.refs.some((r) => r.kind === "name" && names.has(r.name.toLowerCase())) === true;
  const pivots = (m: WorkbookModel, on: SheetKey, at: CellModel): readonly RangeAt[] =>
    m.kept.filter((k) => k.kind === "pivot_table" && k.occupies.some((o) => o.sheet === on && at.at.row >= o.range.top && at.at.row <= o.range.bottom && at.at.col >= o.range.left && at.at.col <= o.range.right)).flatMap((k) => k.reads.map((r) => ({ sheet: r.sheet, ...r.range })));
  const reads = (m: WorkbookModel, on: SheetKey, c: CellModel | undefined): readonly RangeAt[] | null => {
    if (c === undefined) return [];
    if (c.role === "pivot_cell") return pivots(m, on, c);
    if (c.formula === null) return null;
    // One whose text names no cell it reads: OFFSET, INDIRECT, or a function that a macro makes.
    if (c.formula.volatile === "indirect" || !c.formula.parsed) return null;
    // "Jan:Mar!B2" stays B2 where the rows of one of the sheets move, and reads another cell there.
    if (hasMoved && c.formula.refs.some((r) => r.kind === "three_d")) return null;
    return c.formula.beyond === undefined ? areasRead(m, on, c.formula.refs) : rangesRead(m, c.formula, c.at);
  };
  const waiting = followed.map(({ c, s }) => ({ c, s, old: reads(old, s.old.key, c.old), now: reads(now, s.now.key, c.now) }));
  const found = (w: (typeof waiting)[number]): boolean =>
    (names.size > 0 && (readsName(w.c.old) || readsName(w.c.now))) || (isLinkedAnew && readsLink(w.c.now)) ||
    w.old === null || w.now === null || w.old.some((r) => had.meets(r.sheet, r)) || w.now.some((r) => has.meets(r.sheet, r));
  let left = waiting;
  for (let pass = 0; pass < PASSES && left.length > 0; pass++) {
    const before = left.length;
    left = (pass % 2 === 0 ? left : left.toReversed()).filter((w) => {
      if (!found(w)) return true;
      out.add(w.c);
      had.add(w.s.old.key, w.c.was.row, w.c.was.col);
      has.add(w.s.now.key, w.c.is.row, w.c.is.col);
      return false;
    });
    if (left.length === before) break;
    if (pass % 2 === 1) left = left.toReversed();
  }
  return (c) => out.has(c);
}
