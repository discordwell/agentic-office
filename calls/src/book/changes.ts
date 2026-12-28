// What two workbooks differ in, as the changes a caller gets: each cell, row, column, sorted list and sheet once, in the
// order of the newer file, and where the rows, columns and sheets of the older one went.
import type { BookDiff, CellDiff, SheetDiff } from "@agentic-office/service/core/book-pairs";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { bookCell } from "./cell.ts";
import { idsOf } from "./ids.ts";
import { addressOf, cellLine, cellsLine, colsText, orderLine, rowLine, rowsText, sheetLine } from "./lines.ts";
import type { BookChange, BookMoved } from "./types.ts";

type Change = Omit<BookChange, "id">;
/** A change with the row of the newer sheet it stands at, a half for what stood there and is gone. */
interface Placed {
  readonly at: number;
  readonly change: Change;
}

const NO_VALUE = { code: "no_value", said: "The formula has no value in the file: Excel works it out as it opens it." };
/** So many rows moved as one are told by their texts; more by their numbers. */
const TOLD = 40;

class SheetChanges {
  readonly #d: BookDiff;
  readonly #s: SheetDiff;

  constructor(d: BookDiff, s: SheetDiff) {
    this.#d = d;
    this.#s = s;
  }

  #cells(of: "old" | "now", cells: readonly (CellModel | undefined)[]): BookChange["held"] {
    const [m, s] = of === "old" ? [this.#d.old, this.#s.old] : [this.#d.now, this.#s.now];
    return cells.flatMap((c) => (c === undefined || (c.input.kind === "empty" && c.cached === null) ? [] : [bookCell(m, s, c)]));
  }

  #cell(c: CellDiff): Placed {
    const { old, now } = this.#d;
    const s = this.#s;
    const [is, was] = [cellKey(c.is.row, c.is.col), cellKey(c.was.row, c.was.col)];
    return {
      at: c.is.row,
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
  #line(kind: "added" | "removed", at: number, cells: string, text: string, of: readonly CellModel[]): Placed {
    const s = kind === "added" ? this.#s.now : this.#s.old;
    const line = addressOf(s, cells);
    const isNew = kind === "added";
    return {
      at,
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
    const cells = s.cells.rowNumbers().flatMap((r) => s.cells.get(r, n) ?? []);
    const name = colsText(n, n);
    return this.#line(kind, 0, name, cellsLine(m, name.slice(0, name.indexOf(":")), cells, (c) => c.at.row - (s.used?.top ?? 1)), cells);
  }

  /** Lines in another order: one run of them that went elsewhere by its own lines, anything more by the order they are in. */
  #reordered(axis: "rows" | "cols"): Placed[] {
    const { old, now } = this.#s;
    const map = this.#s.map[axis];
    const name = axis === "rows" ? rowsText : colsText;
    return this.#s.sorts[axis].map(({ first, last, to }): Placed => {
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
      const text = (s: SheetModel, x: number, w: number): string => {
        if (axis === "cols") return `columns ${name(x, w)}`;
        if (!isOne) return orderLine(s, x, w);
        if (w - x >= TOLD) return `rows ${x} to ${w}`;
        const m = s === old ? this.#d.old : this.#d.now;
        return Array.from({ length: w - x + 1 }, (_, k) => rowLine(m, s, x + k)).join("\n");
      };
      return {
        at: axis === "cols" ? 0 : isOne ? b : to,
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

  all(): Change[] {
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
      ...s.rowsRemoved.map((r) => this.#line("removed", gap(r), rowsText(r, r), rowLine(this.#d.old, s.old, r), s.old.cells.row(r))),
      ...s.rowsAdded.map((r) => this.#line("added", r, rowsText(r, r), rowLine(this.#d.now, s.now, r), s.now.cells.row(r))),
      ...s.cells.map((c) => this.#cell(c)),
    ];
    return placed.sort((a, b) => a.at - b.at).map((p) => p.change);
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

function renamed(s: SheetDiff): Change[] {
  if (s.old.name === s.now.name) return [];
  return [
    {
      kind: "text",
      part: "sheets",
      line: s.now.name,
      oldLine: s.old.name,
      sheet: s.now.name,
      cells: null,
      oldCells: null,
      was: s.old.name,
      now: s.now.name,
      held: [],
      holds: [],
    },
  ];
}

export function changesOf(d: BookDiff): BookChange[] {
  const changes = [
    ...d.sheetsRemoved.map((s) => sheetChange(d, "removed", s)),
    ...d.sheetsAdded.map((s) => sheetChange(d, "added", s)),
    ...d.sheetsKept.flatMap((s) => [...renamed(s), ...new SheetChanges(d, s).all()]),
  ];
  const says = changes.map((c) => ({
    part: c.part,
    was: c.was === null ? [] : [c.oldLine, c.was],
    now: c.now === null ? [] : [c.line, c.now],
  }));
  const ids = idsOf(says);
  return changes.map((c, k) => ({ id: ids[k] ?? "", ...c }));
}

export function movedOf(d: BookDiff): BookMoved[] {
  return [
    ...d.sheetsRemoved.map((s): BookMoved => ({ sheet: s.name, axis: "sheet", to: null })),
    ...d.sheetsKept.flatMap(({ old, now, map }): BookMoved[] => [
      ...(old.name === now.name ? [] : [{ sheet: old.name, axis: "sheet" as const, to: now.name }]),
      ...map.rows.runs(MAX_ROWS).map((r) => ({ sheet: old.name, axis: "rows" as const, ...r })),
      ...map.cols.runs(MAX_COLS).map((r) => ({ sheet: old.name, axis: "columns" as const, ...r })),
    ]),
  ];
}
