// What two workbooks differ in, as the changes a caller gets: each cell, row, column, sorted list and sheet once, in the
// order of the newer file, and where the rows, columns and sheets of the older one went.
import { itemOf, orderBoth, thingsOf, type BookDiff, type BookThings, type CellDiff, type LineMap, type Run, type SheetDiff } from "@agentic-office/service/core/book-pairs";
import type { CellModel, Habits, SheetModel } from "@agentic-office/service/core/sml";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { withIds } from "../change-id.ts";
import { cellOf, commentsOn } from "../book/cells.ts";
import { addressOf, cellLine, cellsLine, colsText, orderLine, rowLine, rowsText, sheetLine } from "./lines.ts";
import { thingsTold } from "./things.ts";
import type { BookChange, BookMoved } from "../book/types.ts";

type Change = Omit<BookChange, "id">;
/** A change with the row of the newer sheet it stands at, a half for what stood there and is gone, and what it is of. */
interface Placed {
  readonly at: number;
  readonly item: string;
  readonly change: Change;
}

type Told = Pick<Placed, "item" | "change">;

const NO_VALUE = { code: "no_value", said: "The formula has no value in the file: Excel works it out as it opens it." };
/** So many rows moved as one are told by their texts; more by their numbers. */
const TOLD = 40;

class SheetChanges {
  readonly #d: BookDiff;
  readonly #s: SheetDiff;
  readonly #comments: { readonly old: ReturnType<typeof commentsOn>; readonly now: ReturnType<typeof commentsOn> };
  /** Those of the country whose Excel shows the cells. */
  readonly #habits: Habits | undefined;

  constructor(d: BookDiff, s: SheetDiff, habits: Habits | undefined) {
    this.#d = d;
    this.#s = s;
    this.#habits = habits;
    this.#comments = { old: commentsOn(s.old), now: commentsOn(s.now) };
  }

  #cells(of: "old" | "now", cells: readonly (CellModel | undefined)[]): BookChange["held"] {
    const [m, s] = of === "old" ? [this.#d.old, this.#s.old] : [this.#d.now, this.#s.now];
    return cells.flatMap((c) => (c === undefined || (c.input.kind === "empty" && c.cached === null) ? [] : [cellOf(m, s, c.at.row, c.at.col, this.#comments[of], this.#habits)]));
  }

  #cell(c: CellDiff): Placed {
    const { old, now } = this.#d;
    const s = this.#s;
    const [is, was] = [cellKey(c.is.row, c.is.col), cellKey(c.was.row, c.was.col)];
    return {
      at: c.is.row,
      item: itemOf.cell(s, c),
      change: {
        kind: "text",
        part: "cells",
        line: addressOf(s.now, is),
        oldLine: addressOf(s.old, was),
        sheet: s.now.name,
        cells: is,
        oldCells: was,
        was: c.old === undefined ? null : cellLine(old, c.old),
        now: c.now === undefined ? null : cellLine(now, c.now),
        held: this.#cells("old", [c.old]),
        holds: this.#cells("now", [c.now]),
        ...(c.followed ? { followed: true as const } : {}),
        ...(c.emptied ? { empty: NO_VALUE } : {}),
      },
    };
  }

  /** A row or a column put in or taken out, `cells` its address and `text` its line. */
  #line(kind: "added" | "removed", item: string, at: number, cells: string, text: string, of: readonly CellModel[]): Placed {
    const s = kind === "added" ? this.#s.now : this.#s.old;
    const line = addressOf(s, cells);
    const isNew = kind === "added";
    return {
      at,
      item,
      change: {
        kind,
        part: "cells",
        line,
        oldLine: isNew ? null : line,
        sheet: s.name,
        cells,
        oldCells: isNew ? null : cells,
        was: isNew ? null : text,
        now: isNew ? text : null,
        held: isNew ? [] : this.#cells("old", of),
        holds: isNew ? this.#cells("now", of) : [],
      },
    };
  }

  #col(kind: "added" | "removed", n: number): Placed {
    const [m, s] = kind === "added" ? [this.#d.now, this.#s.now] : [this.#d.old, this.#s.old];
    // Those of a row that is new or gone are the row's.
    const lines = new Set(kind === "added" ? this.#s.rowsAdded : this.#s.rowsRemoved);
    const cells = s.cells.rowNumbers().flatMap((r) => (lines.has(r) ? [] : (s.cells.get(r, n) ?? [])));
    const name = colsText(n, n);
    return this.#line(kind, itemOf[kind](this.#s, "cols", n), 0, name, cellsLine(m, name.slice(0, name.indexOf(":")), cells, (c) => c.at.row - (s.used?.top ?? 1)), cells);
  }

  /** Lines in another order: one run of them that went elsewhere by its own lines, anything more by the order they are in. */
  #reordered(axis: "rows" | "cols"): Placed[] {
    const { old, now } = this.#s;
    const map = this.#s.map[axis];
    const name = axis === "rows" ? rowsText : colsText;
    return this.#s.sorts[axis].map((run): Placed => {
      const { first, last, to } = run;
      const moved: number[] = [];
      let end = to;
      for (let n = first; n <= last; n++) {
        const is = map.to(n);
        if (is === null) continue;
        end = Math.max(end, is);
        if (!map.stays(n)) moved.push(n);
      }
      const [a, z] = [moved[0] ?? first, moved.at(-1) ?? last];
      const [b, y] = [map.to(a) ?? to, map.to(z) ?? to];
      const isOne = z - a === moved.length - 1 && y - b === z - a && moved.every((n, k) => map.to(n) === b + k);
      const [cells, oldCells] = isOne ? [name(b, y), name(a, z)] : [name(to, end), name(first, last)];
      const past = axis === "rows" && !isOne ? orderBoth(old, [first, last], now, [to, end]) : undefined;
      const text = (s: SheetModel, x: number, w: number): string => {
        if (axis === "cols") return `columns ${name(x, w)}`;
        if (!isOne) return orderLine(s, x, w, past);
        if (w - x >= TOLD) return `rows ${x} to ${w}`;
        const m = s === old ? this.#d.old : this.#d.now;
        return Array.from({ length: w - x + 1 }, (_, k) => rowLine(m, s, x + k)).join("\n");
      };
      return {
        at: axis === "cols" ? 0 : isOne ? b : to,
        item: itemOf.order(this.#s, axis, run),
        change: {
          kind: "moved",
          part: "cells",
          line: addressOf(now, cells),
          oldLine: addressOf(old, oldCells),
          sheet: now.name,
          cells,
          oldCells,
          was: isOne ? text(old, a, z) : text(old, first, last),
          now: isOne ? text(now, b, y) : text(now, to, end),
          held: [],
          holds: [],
        },
      };
    });
  }

  all(): Told[] {
    const s = this.#s;
    const { rows } = s.map;
    /** Where a row that is gone stood: under the last one before it that is there. */
    const gap = (n: number): number => {
      for (let k = n - 1; k > 0; k--) {
        const is = rows.place(k);
        if (is !== null) return is + 0.5;
      }
      return 0.5;
    };
    const placed = [
      ...s.colsRemoved.map((c) => this.#col("removed", c)),
      ...s.colsAdded.map((c) => this.#col("added", c)),
      ...this.#reordered("cols"),
      ...this.#reordered("rows"),
      ...s.rowsRemoved.map((r) => this.#line("removed", itemOf.removed(s, "rows", r), gap(r), rowsText(r, r), rowLine(this.#d.old, s.old, r), s.old.cells.row(r))),
      ...s.rowsAdded.map((r) => this.#line("added", itemOf.added(s, "rows", r), r, rowsText(r, r), rowLine(this.#d.now, s.now, r), s.now.cells.row(r))),
      ...s.cells.map((c) => this.#cell(c)),
    ];
    return placed.sort((a, b) => a.at - b.at);
  }
}

/** A sheet put in or taken out. What stands on it is read from the file that has it. */
function sheetChange(d: BookDiff, kind: "added" | "removed", s: SheetModel): Change {
  const isNew = kind === "added";
  const text = sheetLine(isNew ? d.now : d.old, s);
  return {
    kind,
    part: "sheets",
    line: s.name,
    oldLine: isNew ? null : s.name,
    sheet: s.name,
    cells: null,
    oldCells: null,
    was: isNew ? null : text,
    now: isNew ? text : null,
    held: [],
    holds: [],
  };
}

/** The changes, each with what it is of, as a join names it. */
export function toldOf(d: BookDiff, things: BookThings = thingsOf(d), habits?: Habits): { readonly item: string; readonly change: BookChange }[] {
  const beside = thingsTold(d, things);
  const all = [
    ...d.sheetsRemoved.map((s): Told => ({ item: itemOf.sheetRemoved(s), change: sheetChange(d, "removed", s) })),
    ...d.sheetsAdded.map((s): Told => ({ item: itemOf.sheetAdded(s), change: sheetChange(d, "added", s) })),
    ...beside.book,
    ...d.sheetsKept.flatMap((s) => [...new SheetChanges(d, s, habits).all(), ...(beside.bySheet.get(s) ?? [])]),
  ];
  const changes = withIds(all.map((t) => t.change));
  return all.flatMap(({ item }, k) => { const change = changes[k]; return change === undefined ? [] : [{ item, change }]; });
}
export const changesOf = (d: BookDiff, things?: BookThings, habits?: Habits): BookChange[] => toldOf(d, things, habits).map((t) => t.change);

/** The runs with a list's last lines that are gone, on whose places nothing stands: `end` is the last filled line now. */
function withLastGone(runs: readonly Run[], removed: readonly number[], map: LineMap, end: number): Run[] {
  const gone = removed.filter((n) => (map.to(n) ?? 0) > end);
  if (gone.length === 0) return [...runs];
  const lost = new Set(gone);
  const out: { from: number; count: number; to: number | null }[] = [];
  const put = (from: number, count: number, to: number | null): void => {
    const last = out.at(-1);
    if (last !== undefined && last.from + last.count === from && (last.to === null ? to === null : to === last.to + last.count)) last.count += count;
    else out.push({ from, count, to });
  };
  const all = [...runs.map((r) => ({ ...r })), ...gone.filter((n) => !runs.some((r) => n >= r.from && n < r.from + r.count)).map((from) => ({ from, count: 1, to: null }))].sort((a, b) => a.from - b.from);
  for (const r of all) {
    let start = r.from;
    for (const n of gone) {
      if (n < start || n >= r.from + r.count || !lost.has(n)) continue;
      if (n > start) put(start, n - start, r.to === null ? null : r.to + start - r.from);
      put(n, 1, null);
      start = n + 1;
    }
    if (start < r.from + r.count) put(start, r.from + r.count - start, r.to === null ? null : r.to + start - r.from);
  }
  return out;
}

export function movedOf(d: BookDiff): BookMoved[] {
  return [
    ...d.sheetsRemoved.map((s): BookMoved => ({ sheet: s.name, axis: "sheet", to: null })),
    ...d.sheetsKept.flatMap(({ old, now, map, rowsRemoved, colsRemoved }): BookMoved[] => [
      ...(old.name === now.name ? [] : [{ sheet: old.name, axis: "sheet" as const, to: now.name }]),
      ...withLastGone(map.rows.runs(MAX_ROWS), rowsRemoved, map.rows, now.used?.bottom ?? 0).map((r) => ({ sheet: old.name, axis: "rows" as const, ...r })),
      ...withLastGone(map.cols.runs(MAX_COLS), colsRemoved, map.cols, now.used?.right ?? 0).map((r) => ({ sheet: old.name, axis: "columns" as const, ...r })),
    ]),
  ];
}
