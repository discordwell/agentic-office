// A block's range lines stand for the cells that held its formula. A cell between them that showed a value of its own
// in its row is not the lines': when the line changes, a cell that still shows its own value keeps it, and the receipt
// names it with the formula to write for it; one the same save empties or writes `→` in takes the line's formula.
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import { movedTo, rowCellText, same, within, type Ctx } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, rowKey, type SheetLayout } from "./sheet.ts";

const cellArea = (row: number, col: number): Area => ({
  top: row,
  left: col,
  bottom: row,
  right: col,
});

/** A row's cell that shows something other than its column's formula: not empty, no `→`. */
const ownText = (text: string | null): text is string =>
  text !== null && text.trim() !== "" && !text.trimStart().startsWith("→");

/**
 * The text a cell showed of its own in its row, or null, where its column's range lines in the layout reach above and
 * below it: the column formula's span, which a range line written over it again covers.
 */
function ownAtLayout(base: SheetLayout, row: number, col: number): string | null {
  const text = rowCellText(base, row, col);
  if (!ownText(text)) return null;
  const areas = [...base.entries.values()].flatMap((e) =>
    e.kind === "range" && e.column && e.area.left <= col && e.area.right >= col ? [e.area] : [],
  );
  const spans = areas.some((a) => a.top <= row) && areas.some((a) => a.bottom >= row);
  return spans ? text : null;
}

/** The file's row lines by row: each one's cells, from its block's left column; not the lines an insert fills. */
export const rowLines = (
  parsed: readonly Parsed[],
  fills: ReadonlyMap<number, unknown>,
): Map<number, readonly string[]> =>
  new Map(
    parsed.flatMap((p) =>
      p.kind === "row" && !fills.has(p.line) ? [[p.row, p.cells] as const] : [],
    ),
  );

/** The cell's text in its row's line as the file holds it now; the layout's when the file has no line for the row. */
function shownNow(c: Ctx, row: number, col: number): string | null {
  const cells = c.rows.get(row);
  const left = c.base.entries.get(rowKey(row));
  if (cells === undefined || left?.kind !== "row") return rowCellText(c.base, row, col);
  return cells[col - left.left] ?? "";
}

/** Whether the file's line for the cell's row shows a value or formula of the cell's own there, no `→`. */
export const ownInRow = (c: Ctx, row: number, col: number): boolean => ownText(shownNow(c, row, col));

/** The parts of a one-row or one-column `area` that leave out each cell `skip` marks, by its place in the area. */
function partsAround(area: Area, skip: readonly boolean[]): Area[] {
  const down = area.left === area.right;
  const first = down ? area.top : area.left;
  const part = (a: number, z: number): Area =>
    down
      ? { ...area, top: first + a, bottom: first + z }
      : { ...area, left: first + a, right: first + z };
  const parts: Area[] = [];
  let start = 0;
  for (let k = 0; k <= skip.length; k++)
    if (k === skip.length || skip[k] === true) {
      if (k > start) parts.push(part(start, k - 1));
      start = k + 1;
    }
  return parts;
}

/**
 * The parts of a one-row or one-column `area` a range line's fill writes: around each cell that showed its own value
 * under a layout's range line and still shows one. Each such cell the file left as it was is named in the receipt. A
 * cell a later line of its own names is that line's (later-lines.ts), not one the layout kept.
 */
export function fillParts(c: Ctx, area: Area, line: Line): Area[] {
  const kept: [string, string][] = [];
  const skip: boolean[] = [];
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const own = (c.named.get(cellKey(row, col))?.line ?? 0) > line.line;
      const was = own ? null : ownAtLayout(c.base, row, col);
      const now = was === null ? null : shownNow(c, row, col);
      if (was !== null && now !== null && same(was, now)) kept.push([cellKey(row, col), was]);
      skip.push(was !== null && ownText(now));
    }
  if (kept.length > 0) c.notes.push(keptNote(kept, line));
  return partsAround(area, skip);
}

/** A range line as its receipt line names it: its area and its formula, from the area's first cell; its number. */
interface Line {
  readonly area: Area;
  readonly formula: string;
  readonly line: number;
}

/** "D5 keeps its own value "under repair"", with the formula to write in its row to give it the line's. */
function keptNote(kept: readonly [string, string][], line: Line): string {
  const [first] = kept;
  const write = (at: string): string => movedTo(line.formula, line.area, at);
  if (kept.length === 1 && first !== undefined)
    return `${first[0]} keeps its own value "${first[1]}": to give it the formula too, write ${write(first[0])} for it in its row`;
  const named = kept.slice(0, 3).map(([at, text]) => `${at} ("${text}")`);
  const more = kept.length > 3 ? ` and ${kept.length - 3} more` : "";
  const [at = ""] = first ?? [];
  return `${named.join(", ")}${more} keep their own values: to give one the formula too, write it for the cell in its row, ${write(at)} for ${at}`;
}

/**
 * A row's cell that showed its own value under a range line the file changes, emptied in its row: the line's fill
 * writes it, so no edit of its own empties it.
 */
export function filledByLine(c: Ctx, row: number, col: number, after: string): boolean {
  if (after.trim() !== "" || ownAtLayout(c.base, row, col) === null) return false;
  const cell = cellArea(row, col);
  return c.ranges.some((r) => r.changed && r.formula.startsWith("=") && within(cell, r.area));
}

/**
 * A cell that showed `→` under a range line the file still holds, left empty by its row line, where every row line
 * under the range line leaves that column empty: the rows were written without the column, and the line that gives it
 * stands, so its formula does, and the receipt says so once a line. A cell emptied in one row among others is emptied.
 */
export function leftToLine(c: Ctx, row: number, col: number, was: string, after: string): boolean {
  if (after.trim() !== "" || !was.trimStart().startsWith("→")) return false;
  const cell = cellArea(row, col);
  const line = c.ranges.find((r) => r.formula.startsWith("=") && within(cell, r.area));
  if (line === undefined) return false;
  for (let r = line.area.top; r <= line.area.bottom; r++)
    if (c.rows.has(r) && (shownNow(c, r, col) ?? "").trim() !== "") return false;
  const at = formatA1(line.area, null);
  const note = `${at} keeps its line's formula: every row line leaves column ${columnLetters(col)} empty while the line for ${at} stands; to empty the column, delete that line too`;
  if (!c.notes.includes(note)) c.notes.push(note);
  return true;
}
