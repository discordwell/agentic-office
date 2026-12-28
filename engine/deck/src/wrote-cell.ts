// Which of a table's cells a save wrote, by its line and rows before the save: a cell given its words, one whose column
// it narrowed or widened, and each cell of a table it gave another text size.
import { cellText } from "@agentic-office/service/ao/deck";
import { cellSize } from "@agentic-office/service/core/pieces";
import type { PieceModel } from "@agentic-office/service/core/pml";
import type { Before, LineCtx } from "./lone-words.ts";
import { sizeFact, TEXT_SIZE } from "./text-size.ts";

const IN = 914_400;
const WIDTHS = / · widths ([\d.]+(?:, [\d.]+)*) in\b/u;

/** How much wider, in EMU, each of the table's columns was before the save, by its line then; 0 where unknown. */
export function widened(p: PieceModel, line: string | undefined): (k: number) => number {
  const cols = p.table?.cols ?? [];
  const was = (WIDTHS.exec(line ?? "")?.[1] ?? "").split(", ").map((w) => Number(w) * IN);
  return (k) => {
    const d = was.length === cols.length ? (was[k] ?? 0) - (cols[k] ?? 0) : 0;
    // The line gives a width to the hundredth of an inch.
    return Math.abs(d) < IN / 100 || !Number.isFinite(d) ? 0 : d;
  };
}

/** The size of a table's words by its line before the save, in points; null where the line names none. */
const sizeBefore = (line: string): number | null =>
  Number(TEXT_SIZE.exec(sizeFact((line.split(": ")[0] ?? "").split(" · ")) ?? "")?.[1] ?? 0) || null;

/** Whether the save gave a cell of table `p` its words, narrowed or widened its column, or set the table another size. */
export function wroteCell(c: LineCtx, p: PieceModel, before: Before): (r: number, k: number) => boolean {
  const line = before.lines.get(c.view.anchor)?.[0] ?? "";
  const wider = widened(p, line);
  const was = sizeBefore(line);
  const sized = before.changed.has(c.view.anchor);
  const resized = (r: number, k: number): boolean => {
    const cell = p.table?.rows[r]?.cells[k];
    if (!sized || cell === undefined) return false;
    const own = cell.text.paragraphs.some((x) => x.runs.some((y) => "props" in y && y.props.size !== undefined));
    return own && cellSize(c, r, k, cell) !== was;
  };
  return (r, k) => {
    const x = c.view.table?.[r]?.[k];
    return (
      (x !== undefined && before.cells.get(x.anchor) !== cellText(x.text)) ||
      wider(k) !== 0 ||
      resized(r, k)
    );
  };
}
