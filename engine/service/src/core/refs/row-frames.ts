// New rows in a list whose rows are shaded by turns, or whose last row carries the line that closes it. A new row takes
// the look of the row above it (looks-line.ts), and with it that row's shade and that line: the shade twice running, the
// line in the middle of the list. So the shades go on by turns down the new rows, and the closing line goes from the row
// that was last to the new one that is; so with the line over a first row. One new row between two others keeps the look
// of the row above, as either shade stands beside its like there.
import type { OpId, XfIndex } from "@agentic-office/types";
import type { CellModel, StyleTable } from "../sml/index.ts";
import type { StyleWriter } from "../sheet-write/index.ts";
import { newAt } from "./between.ts";
import type { Block, NewCell } from "./fill.ts";
import type { HolderBook } from "./types.ts";

/** Rows shaded by turns are at least this many, and this share of them keeps to it. */
const STRIPED = { rows: 4, share: 0.75 };

/** The line at a list's edge that went from the row that was its last, or first, to the new one that is. */
export interface EdgeMoved {
  readonly op: OpId;
  readonly side: "top" | "bottom";
  /** The two rows, where the batch leaves them. */
  readonly from: number;
  readonly to: number;
}

const NONE = 0 as XfIndex;

/** The look of each turn, even and odd, where a column's cells are shaded so; null where they are not. */
function turnsOf(xfs: readonly XfIndex[], fill: (xf: XfIndex) => string): readonly [XfIndex, XfIndex] | null {
  if (xfs.length < STRIPED.rows) return null;
  const most = (turn: number): XfIndex => {
    const by = Map.groupBy(xfs.filter((_, k) => k % 2 === turn), fill);
    return [...by.values()].toSorted((a, b) => b.length - a.length)[0]?.[0] ?? NONE;
  };
  const turns = [most(0), most(1)] as const;
  if (fill(turns[0]) === fill(turns[1])) return null;
  const kept = xfs.filter((xf, k) => fill(xf) === fill(turns[k % 2 === 0 ? 0 : 1])).length;
  return kept >= xfs.length * STRIPED.share ? turns : null;
}

/** Whether the line on `side` alone tells the look at a list's edge from that of the two rows next to it. */
function edged(styles: StyleTable, side: "top" | "bottom", edge: XfIndex, next: XfIndex, more: XfIndex): boolean {
  const lines = (xf: XfIndex, but: "top" | "bottom" | null): string => {
    const sides = styles.xf(xf)?.sides;
    return JSON.stringify(sides === undefined || but === null ? (sides ?? null) : { ...sides, [but]: null });
  };
  return lines(next, null) === lines(more, null) && lines(edge, null) !== lines(next, null) && lines(edge, side) === lines(next, side);
}

/** Gives a rows insert's new cells the shades and the edge line of the list they join, and takes that line off the row that had it. */
export function framed(book: HolderBook, b: Block, styles: StyleWriter, out: Map<string, NewCell>): EdgeMoved | null {
  const r = b.region;
  const sheet = book.model.sheets.find((s) => s.key === b.insert.sheet);
  if (r === null || sheet === undefined || b.insert.axis !== "rows") return null;
  const rows: number[] = [];
  for (let row = r.data.first; row <= r.data.last; row++) {
    const at = b.cell({ sheet: r.sheet, row, col: r.range.left });
    if (at !== null) rows.push(at.row);
  }
  const over = rows.filter((n) => n < b.first).length;
  const side = over === rows.length ? "bottom" : over === 0 ? "top" : null;
  const count = b.last - b.first + 1;
  const table = book.model.styles;
  const [edge, next, more] = side === "bottom" ? [rows.at(-1), rows.at(-2), rows.at(-3)] : [rows[0], rows[1], rows[2]];
  let moved = false;
  for (const p of r.columns) {
    const col = b.place(p.col);
    if (col === null) continue;
    const cell = (row: number): CellModel | undefined => sheet.cells.get(row, col);
    const xfOf = (row: number | undefined): XfIndex => (row === undefined ? NONE : (cell(row)?.xf ?? NONE));
    const turns = side === null && count === 1 ? null : turnsOf(rows.map(xfOf), (xf) => table.classOf(xf)?.fill ?? "");
    const line = side !== null && more !== undefined && edged(table, side, xfOf(edge), xfOf(next), xfOf(more));
    if (turns === null && !line) continue;
    for (let k = 0; k < count; k++) {
      const at = { sheet: sheet.key, row: b.first + k, col };
      const held = out.get(newAt(at));
      let xf = held?.xf ?? NONE;
      const turn = over > 0 ? over + k : count - k;
      if (turns !== null) xf = styles.withFrameOf(xf, turns[turn % 2 === 0 ? 0 : 1], ["fill"]);
      if (line) xf = styles.withFrameOf(xf, xfOf(k === (side === "bottom" ? count - 1 : 0) ? edge : next), ["border"]);
      if (xf === (held?.xf ?? NONE)) continue;
      out.set(newAt(at), held === undefined ? { op: b.op, at, xf, input: { kind: "empty" }, change: { at, xf }, how: "styled" } : { ...held, xf, change: { ...held.change, xf } });
    }
    const c = edge === undefined ? undefined : cell(edge);
    if (!line || edge === undefined || c === undefined) continue;
    const at = { sheet: sheet.key, row: edge, col };
    const held = out.get(newAt(at));
    const xf = styles.withFrameOf(held?.xf ?? c.xf, xfOf(next), ["border"]);
    out.set(newAt(at), held === undefined ? { op: b.op, at, xf, input: c.input, change: { at, xf }, how: "styled" } : { ...held, xf, change: { ...held.change, xf } });
    moved = true;
  }
  return moved && edge !== undefined && side !== null ? { op: b.op, side, from: edge, to: side === "bottom" ? b.last : b.first } : null;
}
