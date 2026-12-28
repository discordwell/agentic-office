// What two workbooks differ in, as the changes a caller gets: each cell, row, column, sorted list and sheet once, in the
// order of the newer file, and where the rows, columns and sheets of the older one went.
import { itemOf, orderBoth, thingsOf, type BookDiff, type BookThings, type CellDiff, type LineMap, type Run, type SheetDiff, type Span, type Strip } from "@agentic-office/service/core/book-pairs";
import type { CellModel, Habits, SheetModel } from "@agentic-office/service/core/sml";
import { cellKey, linePlaces } from "@agentic-office/service/ao/xlsx";
import { formatA1, MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { withIds } from "../change-id.ts";
import { cellOf, commentsOn } from "../book/cells.ts";
import { addressOf, blockOrder, cellLine, colLine, colsText, lineShowing, orderLine, rowLine, rowsText, sheetLine } from "./lines.ts";
import { thingsTold } from "./things.ts";
import type { BookChange, BookMoved } from "../book/types.ts";
import { listsOf } from "../book/lists.ts";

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
  readonly #habits: Habits | undefined;
  readonly #comments: { readonly old: ReturnType<typeof commentsOn>; readonly now: ReturnType<typeof commentsOn> };

  #found: ReturnType<typeof listsOf> | null = null;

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

  /** The one list of the newer sheet that new cells are in. */
  #list(cells: readonly CellModel[]): Pick<Change, "list"> {
    this.#found ??= listsOf(this.#d.now, this.#s.now);
    const [list, other] = this.#found.filter((l) => cells.some((c) => c.at.row >= l.first && c.at.row <= l.last && c.at.col >= l.left && c.at.col <= l.right));
    return list === undefined || other !== undefined ? {} : { list: addressOf(this.#s.now, list.cells) };
  }

  #cell(c: CellDiff, item = itemOf.cell(this.#s, c)): Placed {
    const { old, now } = this.#d;
    const s = this.#s;
    const oldLine = c.old === undefined ? null : lineShowing(old, s.old, c.was.row, c.was.col);
    const oldCells = c.old === undefined ? null : cellKey(c.was.row, c.was.col);
    return {
      at: c.is.row,
      item,
      change: {
        kind: c.old === undefined ? "added" : c.now === undefined ? "removed" : "text",
        part: "cells",
        line: c.now === undefined ? (oldLine ?? "") : lineShowing(now, s.now, c.is.row, c.is.col),
        oldLine,
        sheet: (c.now === undefined ? s.old : s.now).name,
        cells: c.now === undefined ? oldCells : cellKey(c.is.row, c.is.col),
        oldCells,
        was: c.old === undefined ? null : cellLine(old, c.old),
        now: c.now === undefined ? null : cellLine(now, c.now),
        held: this.#cells("old", [c.old]),
        holds: this.#cells("now", [c.now]),
        ...(c.old === undefined && c.now !== undefined ? this.#list([c.now]) : {}),
        ...(c.followed ? { followed: true as const } : {}),
        ...(c.emptied ? { empty: NO_VALUE } : {}),
      },
    };
  }

  /** A row or a column put in or taken out, `cells` its address and `text` its line. */
  #line(kind: "added" | "removed", item: string, at: number, cells: string, text: string, of: readonly CellModel[], line = cells): Placed {
    const s = kind === "added" ? this.#s.now : this.#s.old;
    const named = addressOf(s, line);
    const isNew = kind === "added";
    return {
      at,
      item,
      change: {
        kind,
        part: "cells",
        line: named,
        oldLine: isNew ? null : named,
        sheet: s.name,
        cells,
        oldCells: isNew ? null : cells,
        was: isNew ? null : text,
        now: isNew ? text : null,
        held: isNew ? [] : this.#cells("old", of),
        holds: isNew ? this.#cells("now", of) : [],
        ...(isNew ? this.#list(of) : {}),
      },
    };
  }

  #col(kind: "added" | "removed", n: number): Placed {
    const [m, s] = kind === "added" ? [this.#d.now, this.#s.now] : [this.#d.old, this.#s.old];
    // Those of a row that is new or gone are the row's.
    const lines = new Set(kind === "added" ? this.#s.rowsAdded : this.#s.rowsRemoved);
    const cells = s.cells.rowNumbers().flatMap((r) => (lines.has(r) ? [] : (s.cells.get(r, n) ?? [])));
    const name = colsText(n, n);
    return this.#line(kind, itemOf[kind](this.#s, "cols", n), 0, name, colLine(m, s, n, this.#habits, lines), cells);
  }

  /** A row put in or taken out; one that only got its first cells, or lost its last, is told by these where it has no line of its own. */
  #row(kind: "added" | "removed", n: number, at: number): Placed[] {
    const s = this.#s;
    const [m, sheet] = kind === "added" ? [this.#d.now, s.now] : [this.#d.old, s.old];
    const item = itemOf[kind](s, "rows", n);
    const other = kind === "added" ? s.map.rows.from(n) : s.map.rows.to(n);
    const cells = sheet.cells.row(n).filter((c) => c.input.kind !== "empty" || c.cached !== null);
    if (other === null) return [this.#line(kind, item, at, rowsText(n, n), rowLine(m, sheet, n), cells)];
    if (cells.length > 1 && linePlaces(m, sheet).row(n) !== null) {
      // The row was there: these cells of it are new, or gone.
      const [a, z] = [cells[0]?.at.col ?? 1, cells.at(-1)?.at.col ?? 1];
      return [this.#line(kind, item, at, a === 1 && z === (sheet.used?.right ?? z) ? rowsText(n, n) : `${cellKey(n, a)}:${cellKey(n, z)}`, rowLine(m, sheet, n), cells, rowsText(n, n))];
    }
    return cells.flatMap((c) => {
      const col = kind === "added" ? s.map.cols.from(c.at.col) : s.map.cols.to(c.at.col);
      const [here, there] = [{ row: n, col: c.at.col }, { row: other, col: col ?? c.at.col }];
      const d = { followed: false, grew: null, emptied: false };
      const cell: CellDiff = kind === "added" ? { ...d, old: undefined, now: c, was: there, is: here } : { ...d, old: c, now: undefined, was: here, is: there };
      return [this.#cell(cell, itemOf.within(item, c.at.col))];
    });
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

  /** A block of columns that was sorted, or whose cells were pushed down or up, beside others that stood still. */
  #movedBlock(x: Strip): Placed[] {
    const { rows } = x;
    const { old, now } = this.#s;
    const fills = (s: SheetModel, n: number, { left, right }: Span): boolean => s.cells.row(n).some((c) => c.at.col >= left && c.at.col <= right && (c.input.kind !== "empty" || c.cached !== null));
    const went = old.cells.rowNumbers().filter((n) => { const to = rows.to(n); return to !== null && to !== n && fills(old, n, x.old) && fills(now, to, x.now); });
    const isSorted = rows.reordered.length > 0;
    const [first, last] = isSorted ? [Math.min(...rows.reordered.map((r) => r.first)), Math.max(...rows.reordered.map((r) => r.last))] : [went[0] ?? 0, went.at(-1) ?? -1];
    const to = Array.from({ length: Math.max(0, last - first + 1) }, (_, k) => rows.to(first + k)).filter((n) => n !== null);
    if (to.length === 0) return [];
    const [was, is] = [{ top: first, bottom: last, ...filledIn(old, x.old) }, { top: Math.min(...to), bottom: Math.max(...to), ...filledIn(now, x.now) }];
    const [oldCells, cells] = [formatA1(was, null), formatA1(is, null)];
    return [
      {
        at: is.top,
        item: itemOf.strip(this.#s, x),
        change: { kind: "moved", part: "cells", line: addressOf(now, cells), oldLine: addressOf(old, oldCells), sheet: now.name, cells, oldCells, was: isSorted ? blockOrder(old, was) : `cells ${oldCells}`, now: isSorted ? blockOrder(now, is) : `cells ${cells}`, held: [], holds: [] },
      },
    ];
  }

  /** The cells that differ, those of a row that is new or gone in one of two lists side by side as one change. */
  #cellsTold(): Placed[] {
    const s = this.#s;
    return [...Map.groupBy(s.cells, (c) => itemOf.cell(s, c))].map(([item, own]): Placed => {
      const [first] = own;
      if (first === undefined || own.length === 1) return this.#cell(first as CellDiff, item);
      const isNew = first.old === undefined;
      const [m, sheet] = isNew ? [this.#d.now, s.now] : [this.#d.old, s.old];
      const cells = own.flatMap((c) => (isNew ? c.now : c.old) ?? []).sort((a, b) => a.at.col - b.at.col);
      const { row, col } = cells[0]?.at ?? first.is;
      const line = this.#line(isNew ? "added" : "removed", item, first.is.row, `${cellKey(row, col)}:${cellKey(row, cells.at(-1)?.at.col ?? col)}`, cells.map((c) => cellLine(m, c)).join(" · "), cells);
      const shown = lineShowing(m, sheet, row, col);
      return { ...line, change: { ...line.change, line: shown, oldLine: isNew ? null : shown } };
    });
  }

  all(): Told[] {
    const s = this.#s;
    linePlaces(this.#d.old, s.old).expect([...s.rowsRemoved, ...s.cells.flatMap((c) => (c.old === undefined ? [] : [c.was.row]))]);
    linePlaces(this.#d.now, s.now).expect([...s.rowsAdded, ...s.cells.flatMap((c) => (c.now === undefined ? [] : [c.is.row]))]);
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
      ...s.strips.flatMap((x) => this.#movedBlock(x)),
      ...s.rowsRemoved.flatMap((r) => this.#row("removed", r, gap(r))),
      ...s.rowsAdded.flatMap((r) => this.#row("added", r, r)),
      ...this.#cellsTold(),
    ];
    return placed.sort((a, b) => a.at - b.at);
  }
}

/** The columns without the blank ones at their ends. */
function filledIn(s: SheetModel, { left, right }: Span): Span {
  const cols = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => (c.at.col >= left && c.at.col <= right && (c.input.kind !== "empty" || c.cached !== null) ? [c.at.col] : [])));
  return { left: cols.reduce((a, b) => Math.min(a, b), right), right: cols.reduce((a, b) => Math.max(a, b), left) };
}

/** A sheet put in or taken out, with all that stands on it. */
function sheetChange(d: BookDiff, kind: "added" | "removed", s: SheetModel, habits: Habits | undefined): Change {
  const isNew = kind === "added";
  const m = isNew ? d.now : d.old;
  const text = sheetLine(m, s);
  const comments = commentsOn(s);
  const cells = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => (c.input.kind === "empty" && c.cached === null ? [] : [cellOf(m, s, r, c.at.col, comments, habits)])));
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
    held: isNew ? [] : cells,
    holds: isNew ? cells : [],
  };
}

/** The changes, each with what it is of, as a join names it; `habits`: those of the country whose Excel shows the cells. */
export function toldOf(d: BookDiff, habits?: Habits, things: BookThings = thingsOf(d)): { readonly item: string; readonly change: BookChange }[] {
  const news = new Map(d.sheetsAdded.map((s): [SheetModel, Told] => [s, { item: itemOf.sheetAdded(s), change: sheetChange(d, "added", s, habits) }]));
  const beside = thingsTold(d, things, news);
  const all = [
    ...d.sheetsRemoved.map((s): Told => ({ item: itemOf.sheetRemoved(s), change: sheetChange(d, "removed", s, habits) })),
    ...beside.sheets,
    ...d.sheetsKept.flatMap((s) => [...new SheetChanges(d, s, habits).all(), ...(beside.bySheet.get(s) ?? [])]),
    ...beside.names,
  ];
  const changes = withIds(all.map((t) => t.change));
  return all.flatMap(({ item }, k) => { const change = changes[k]; return change === undefined ? [] : [{ item, change }]; });
}
/**
 * Whether a reader sees it: a formula that reads the same cells still, while the lines it reads went elsewhere, is another
 * one for a join and says and shows what it did.
 */
export const isSeen = (c: BookChange): boolean => !(c.part === "cells" && c.kind === "text" && c.was === c.now && c.cells === c.oldCells && c.empty === undefined);
export const changesOf = (d: BookDiff, habits?: Habits, things?: BookThings): BookChange[] => toldOf(d, habits, things).flatMap((t) => (isSeen(t.change) ? [t.change] : []));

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
  const kept = new Map(d.sheetsKept.map((s) => [s.old, s.now]));
  return [
    ...d.old.sheets.flatMap((s): BookMoved[] => {
      const to = kept.get(s)?.name ?? null;
      return to === s.name ? [] : [{ sheet: s.name, axis: "sheet", to }];
    }),
    ...d.sheetsKept.flatMap(({ old, now, map, rowsRemoved, colsRemoved, strips }): BookMoved[] => [
      ...withLastGone(map.rows.runs(MAX_ROWS), rowsRemoved, map.rows, now.used?.bottom ?? 0).map((r) => ({ sheet: old.name, axis: "rows" as const, ...r })),
      ...withLastGone(map.cols.runs(MAX_COLS), colsRemoved, map.cols, now.used?.right ?? 0).map((r) => ({ sheet: old.name, axis: "columns" as const, ...r })),
      ...strips.flatMap(({ old: was, now: is, rows }) => {
        const { left, right } = filledIn(old, was);
        const filled = (s: SheetModel, x: Span): number[] => s.cells.rowNumbers().filter((r) => s.cells.row(r).some((c) => c.at.col >= x.left && c.at.col <= x.right && (c.input.kind !== "empty" || c.cached !== null)));
        const end = filled(now, is).at(-1) ?? 0;
        const runs = withLastGone(rows.runs(MAX_ROWS), filled(old, was), rows, end);
        return (runs.length > 0 ? runs : [{ from: 1, count: MAX_ROWS, to: 1 }]).map((r) => ({ sheet: old.name, axis: "cells" as const, columns: [left, right] as const, ...r }));
      }),
    ]),
  ];
}
