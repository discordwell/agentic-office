// The way out of small print where long texts stand in many rows of a column, or the column itself is very wide: a
// width for each such column, so that together they fill the page the other columns leave, and `wrap` on the cells whose
// text is longer than it. Where one text can go on in rows under its own, split.ts gives that instead.
import { columnLetters, formatA1 } from "@agentic-office/types";
import { shownText } from "../regions/shown.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { printEstimate, roomOf, type PrintEstimate } from "./estimate.ts";
import { columnPoints, DIGIT_PX, holds, PT_PER_PX, textPoints } from "./measure.ts";

const PT_PER_CHAR = DIGIT_PX * PT_PER_PX;
/** The narrowest column a long text is given, in characters: a table of many columns prints smaller than 100% for it. */
const NARROWEST = 24;
/** The width of a column that holds only short things, in characters. */
const SHORT = 10;
/** Points of scale a sheet must gain for the change to be worth naming. */
const GAIN = 5;

/** A column's new width in characters, and the rows, first to last, that hold a text longer than it takes. */
interface Column {
  readonly col: number;
  readonly width: number;
  readonly rows: readonly [number, number] | null;
}

export interface Wrap {
  readonly columns: readonly Column[];
  /** The percent the sheet prints at once they are set. */
  readonly scale: number;
}

/** What a column's cells need at their widest, in characters: its texts, which can wrap, and its values, which cannot. */
interface Needs {
  readonly text: number;
  readonly value: number;
}

const merged = (sheet: SheetModel, row: number, col: number): boolean =>
  sheet.merges.some((m) => row >= m.top && row <= m.bottom && col >= m.left && col <= m.right);

/** Each cell of a column that holds something, with what it needs in characters, whether it is a text, and wraps. */
function* cellsOf(model: WorkbookModel, sheet: SheetModel, col: number) {
  for (const row of sheet.cells.rowNumbers()) {
    const c = sheet.cells.get(row, col);
    if (c === undefined || !holds(c) || merged(sheet, row, col)) continue;
    const need = Math.ceil(textPoints(model, c, shownText(c, model).shown) / PT_PER_CHAR);
    const text = c.input.kind === "text" || c.cached?.kind === "text";
    yield { row, need, text, wraps: model.styles.classOf(c.xf)?.align.wrap === true };
  }
}

function needsOf(model: WorkbookModel, sheet: SheetModel, col: number): Needs {
  let [text, value] = [0, 0];
  for (const c of cellsOf(model, sheet, col))
    if (c.text) text = Math.max(text, c.need);
    else value = Math.max(value, c.need + 1);
  return { text, value };
}

/** The columns' widths where they share evenly what the page has left beside the sheet's other columns. */
function shared(sheet: SheetModel, needs: ReadonlyMap<number, Needs>, right: number): Map<number, number> {
  let left = roomOf(sheet).w;
  for (let col = 1; col <= right; col++) if (!needs.has(col)) left -= columnPoints(sheet, col);
  const share = Math.max(NARROWEST, Math.floor(left / needs.size / PT_PER_CHAR));
  return new Map([...needs].map(([col, n]) => [col, Math.max(SHORT, n.value, Math.min(share, n.text))] as const));
}

/** The rows, first to last, of the column's texts that are longer than `width` characters and do not wrap yet. */
function longRows(model: WorkbookModel, sheet: SheetModel, col: number, width: number): Column["rows"] {
  const rows = [...cellsOf(model, sheet, col)].filter((c) => c.text && !c.wraps && c.need > width);
  const [first, last] = [rows[0], rows.at(-1)];
  return first === undefined || last === undefined ? null : [first.row, last.row];
}

/** The sheet with those columns at those widths. */
const widened = (sheet: SheetModel, widths: ReadonlyMap<number, number>): SheetModel => ({
  ...sheet,
  cols: new Map([
    ...sheet.cols,
    ...[...widths].map(([col, size]) => {
      const was = sheet.cols.get(col) ?? { hidden: false, outline: 0, xf: null };
      return [col, { ...was, size }] as const;
    }),
  ]),
});

/**
 * The widths and the wrapping that print a sheet set one page wide larger, where `e` is how it prints now: for the column
 * of the text that sets the printed width, the `wide` columns, and each other column whose text would then run past the
 * page. null where that gains little.
 */
export function wrapOf(
  model: WorkbookModel,
  sheet: SheetModel,
  e: PrintEstimate,
  wide: readonly number[],
): Wrap | null {
  if (!e.fitWidth) return null;
  const needs = new Map<number, Needs>();
  let more = [...new Set([...wide, ...(e.spill === null ? [] : [e.spill.at.col])])];
  const right = e.spill?.within ?? e.across.at(-1)?.last ?? 1;
  while (more.length > 0) {
    for (const col of more) needs.set(col, needsOf(model, sheet, col));
    const widths = shared(sheet, needs, right);
    const then = printEstimate(model, widened(sheet, widths));
    const past = then.spill === null ? [] : [then.spill.at, ...then.spill.others];
    more = [...new Set(past.map((at) => at.col).filter((col) => !needs.has(col)))];
    if (more.length > 0) continue;
    if (then.bare.scale < e.scale + GAIN) return null;
    const columns = [...widths]
      .toSorted(([a], [b]) => a - b)
      .map(([col, width]) => ({ col, width, rows: longRows(model, sheet, col, width) }));
    return { columns, scale: then.bare.scale };
  }
  return null;
}

/**
 * "`C2:C13: wrap` and C 55 on the widths line, both in format.md, keep the long texts in their columns, in taller rows,
 * so the sheet prints one page across at about 100%".
 */
export function wrapText(w: Wrap): string {
  const wraps = w.columns.flatMap(({ col, rows }) =>
    rows === null
      ? []
      : [`\`${formatA1({ top: rows[0], left: col, bottom: rows[1], right: col }, null)}: wrap\``],
  );
  const widths = w.columns.map((c) => `${columnLetters(c.col)} ${c.width}`).join(" · ");
  const scale = `so the sheet prints one page across at about ${w.scale}%`;
  if (wraps.length === 0) return `${widths} on format.md's widths line is wide enough, ${scale}`;
  return `${wraps.join(", ")} and ${widths} on the widths line, in format.md, keep the long texts in their columns, in taller rows, ${scale}`;
}
