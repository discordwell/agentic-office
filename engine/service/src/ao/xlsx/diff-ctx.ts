// What a sheet file's reading against its layout carries from line to line, and the helpers its handlers
// share: how two cell texts compare, a problem, and the cells a range line covers.
import { translateFormula } from "../../core/formula/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import type { Problem, SheetEdit } from "./edits.ts";
import type { Parsed } from "./parse.ts";
import type { RowInsert } from "./past-inserts.ts";
import { rowKey, type SheetLayout } from "./sheet.ts";
import { decimalsOf, numberIn, padded, typed, unescaped, writtenPart } from "./text.ts";

export interface Ctx {
  readonly path: string;
  readonly sheet: string;
  readonly base: SheetLayout;
  readonly edits: SheetEdit[];
  readonly problems: Problem[];
  /** What the save does other than the lines say, for the receipt. */
  readonly notes: string[];
  /** Excel's display of a typed number whose line shows more digits, by address (text.ts roundedOf). */
  readonly rounded: (at: string) => string | null;
  readonly seen: Set<string>;
  /** The file's range lines now: each area, its formula, and whether the line differs from the layout's. */
  readonly ranges: readonly {
    readonly area: Area;
    readonly formula: string;
    readonly changed: boolean;
  }[];
  /** The file's row lines now: each row's cells, from its block's left column. */
  readonly rows: ReadonlyMap<number, readonly string[]>;
  /** The row right above the run of new row lines each row ends or follows, as found so far (row-below.ts). */
  readonly aboveRun: Map<number, number>;
  /** The cells the file names on cell lines of their own: each one's line number and text. */
  readonly named: ReadonlyMap<string, { readonly line: number; readonly text: string }>;
  /** The rows the file inserts, as laid out. */
  readonly inserts: readonly RowInsert[];
  /** The areas of the `## … a row a line` headings the file holds. */
  readonly headed: readonly Area[];
  /** The left column of the heading each row line of the file stands under, by its row. */
  readonly under: ReadonlyMap<number, number>;
}

/** The file's edits made `kept`, one by one: a call given a whole sheet's edits as arguments overflows the stack. */
export function keepEdits(c: Ctx, kept: readonly SheetEdit[]): void {
  c.edits.length = 0;
  for (const e of kept) c.edits.push(e);
}

/** A cell's text as a save compares it: text kept as text with ' keeps its end spaces. */
const compared = (s: string): string =>
  s.trimStart().startsWith("'") ? s.trimStart() : writtenPart(s.trim());
export const same = (a: string, b: string): boolean => compared(a) === compared(b);

/** The text a cell shows in its row's line at the layout, for a cell line or note that names it. */
export function rowCellText(base: SheetLayout, row: number, col: number): string | null {
  const e = base.entries.get(rowKey(row));
  if (e?.kind !== "row" || col < e.left) return null;
  return e.cells[col - e.left] ?? "";
}

export const problem = (c: Ctx, p: Parsed, text: string, why: string): void => {
  c.problems.push({ file: c.path, line: p.line, text, why });
};

/**
 * A typed number that only rounds the cell's stored number as the cell shows it, no more decimals than shown: the
 * stored digits stay, and the receipt says so. A model that copied a rounded display would lose them.
 */
export function keepsDigits(c: Ctx, at: string, before: string, after: string, n: number): boolean {
  const shown = c.rounded(at);
  if (shown === null) return false;
  const was = typed(shown);
  if (was.kind !== "value" || numberIn(was.value) !== n || decimalsOf(after) > decimalsOf(shown))
    return false;
  c.notes.push(
    `${at} keeps ${before}: ${after} is that number as the cell shows it. To store ${after}, write its decimals too, ${padded(after, decimalsOf(before))}`,
  );
  return true;
}

export const within = (a: Area, b: Area): boolean =>
  a.top >= b.top && a.bottom <= b.bottom && a.left >= b.left && a.right <= b.right;

/** The range line of the file that covers the cell, or undefined. */
export function coverOf(c: Ctx, at: string): Ctx["ranges"][number] | undefined {
  const p = parseA1(at);
  if (!p.ok) return undefined;
  return c.ranges.find((r) => within(p.range, r.area));
}

/** A range line's formula moved from its first cell to the cell at `at`, with its =. */
export function movedTo(formula: string, from: Area, at: string): string {
  const cell = parseA1(at);
  const f = formula.replace(/^=/u, "");
  if (!cell.ok || (cell.range.top === from.top && cell.range.left === from.left)) return `=${f}`;
  const t = translateFormula(
    f,
    { row: from.top, col: from.left },
    { row: cell.range.top, col: cell.range.left },
  );
  return t === null ? `=${f}` : `=${t.text}`;
}

/**
 * The area of the layout's range line that a new one continues with the same formula, `C2:C40` written `C2:C90`.
 * Only the cells it did not cover are filled, so the cells it held keep their stored values and the looks over them grow.
 */
export function grownFrom(c: Ctx, area: Area, formula: string): Area | undefined {
  for (const e of c.base.entries.values()) {
    if (e.kind !== "range" || !within(e.area, area)) continue;
    const first = formatA1({ ...e.area, bottom: e.area.top, right: e.area.left }, null);
    if (movedTo(formula, area, first) === movedTo(unescaped(e.formula), e.area, first))
      return e.area;
  }
  return undefined;
}

/** The parts of a one-row or one-column `area` outside `held`, which lies within it. */
export function beyond(area: Area, held: Area): Area[] {
  const down = area.left === area.right;
  const [from, to, lo, hi] = down
    ? [area.top, area.bottom, held.top, held.bottom]
    : [area.left, area.right, held.left, held.right];
  const part = (a: number, z: number): Area[] =>
    a > z
      ? []
      : [
          down
            ? { top: a, left: area.left, bottom: z, right: area.left }
            : { top: area.top, left: a, bottom: area.top, right: z },
        ];
  return [...part(from, lo - 1), ...part(hi + 1, to)];
}

/**
 * A range line written over fewer cells, `C14:C263` now `C14:C163`: the cells it no longer covers are emptied, as its
 * words say, and its new range takes the formula it now holds.
 */
export function narrowed(c: Ctx, area: Area, from: SheetEdit["from"]): boolean {
  const now = c.ranges.find((r) => within(r.area, area));
  if (now === undefined) return false;
  for (const part of beyond(area, now.area)) emptied(c, part, from);
  return true;
}

/**
 * The cells of a range line's area emptied, each expected to hold the formula the line filled it with; a cell the
 * file names on a line of its own is that line's.
 */
export function emptied(c: Ctx, area: Area, from: SheetEdit["from"]): void {
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const at = formatA1({ top: row, left: col, bottom: row, right: col }, null);
      if (c.named.has(at)) continue;
      c.edits.push({
        kind: "set",
        sheet: c.sheet,
        at,
        value: null,
        expect: arrowHolds(c.base, at),
        departure: true,
        from,
      });
    }
}

/**
 * A cell line that writes a `→` cell the formula its column's range line fills it with, that line in the file as it
 * was or gone: the cell holds it already, so the line changes nothing.
 */
export function arrowSame(c: Ctx, at: string, before: string, after: string): boolean {
  if (!before.trimStart().startsWith("→")) return false;
  const held = arrowHolds(c.base, at);
  return held !== null && same(held, after) && coverOf(c, at)?.changed !== true;
}

/**
 * What a `→` cell holds at the layout: its column's formula, moved to the cell. Its value can show nothing (a formula
 * that gives ""), and an empty expect would name an empty cell.
 */
export function arrowHolds(base: SheetLayout, at: string): string | null {
  const cell = parseA1(at);
  if (!cell.ok) return null;
  for (const e of base.entries.values())
    if (e.kind === "range" && within(cell.range, e.area))
      return movedTo(unescaped(e.formula), e.area, at);
  return null;
}
