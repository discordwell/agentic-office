// Text a workbook save wrote that a filled neighbour cuts off. The folder's save widens no text column, since a
// width nobody asked for changes the sheet's look; the receipt names the cells and the width that shows them whole,
// which format.md's widths line sets up to Excel's widest column, and the model decides: widen the column, or wrap
// them; wrapping comes first where the wider column would print a sheet fitted to its page across in smaller type than
// reads well. Only text wider than that column is told to wrap alone. A long line over or under a table, in a narrow column of
// it, is told neither, as both spoil the table: on a row that holds nothing else it runs on over the table's columns. A number or a date that shows ### is named with its
// width too, and never told to wrap, which Excel does to text alone.
import { WIDEST_COLUMN } from "@agentic-office/contracts";
import { linesWithin, printEstimate } from "../../core/printing/index.ts";
import { cellNeed, cutOf, regionsOf, showsHashes, standInOf, widthFor, type StandIn } from "../../core/regions/index.ts";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { atWidths, widthOf } from "./at-widths.ts";
import type { SheetEdit } from "./edits.ts";
import { writtenCells } from "./written-cells.ts";

/** Cells named one by one; past this many they are counted. */
const NAMED = 3;

/** A table that long lines stand over or under, in a narrow column of it, and what those lines take to show whole there. */
interface Beside {
  readonly table: Region;
  readonly side: "over" | "under";
  /** The most characters a line holds that keeps within the table's columns, and how many lines the longest text makes. */
  readonly chars: number;
  readonly lines: number;
}

/** A column's cells the save wrote that the next cell cuts off, by row, and the width their widest needs. */
export interface CutColumn {
  readonly sheet: SheetModel;
  readonly col: number;
  readonly rows: readonly number[];
  readonly need: number;
  /** Rows whose text a filled cell past empty ones cuts off, not the next cell. */
  readonly further: readonly number[];
  /** What measured the first of them, where their face is one ao has no widths of. */
  readonly standIn: StandIn | null;
  /** The table they stand beside, whose column their width would spoil; null for cells told that width. */
  readonly beside: Beside | null;
  /** The percent the sheet prints at now and with the column that wide, where that is small type; null where it is not. */
  readonly costs: { readonly now: number; readonly then: number } | null;
}

/** What the widths said of a face ao has no widths of go by, so that a column fitted to it elsewhere is left alone. */
export const standInSaid = (s: StandIn): string =>
  `${s.font} is not here to measure, so its texts go by ${s.as}, ${s.known ? "set about as wide" : "which can be a tenth out"}: a column that was fitted in Excel is right as it is`;

/** Rows' cells of a column named, "B2, B3, B4 and 6 more". */
function cellsNamed(letters: string, rows: readonly number[]): string {
  const named = rows.slice(0, NAMED).map((r) => `${letters}${r}`);
  return `${named.join(", ")}${rows.length > NAMED ? ` and ${rows.length - NAMED} more` : ""}`;
}

const widthNow = (sheet: SheetModel, col: number): number =>
  Math.round(widthOf(sheet, col) * 100) / 100;

/** The rows of a column whose cells show ### at its width. */
export const hashRows = (model: WorkbookModel, sheet: SheetModel, col: number): number[] =>
  sheet.cells.rowNumbers().filter((r) => {
    const c = sheet.cells.get(r, col);
    return c !== undefined && showsHashes(model, sheet, c);
  });

/** Cells of a column a viewer does not see whole: which they are, what is seen of them, and what shows them. */
export interface NotWhole {
  readonly cells: string;
  readonly seen: string;
  readonly how: string;
}

/** How a column's width is set: on the folder's widths line, or, for a workbook with no folder, its own. */
export type SetWidth = (letters: string, width: number) => string;
export const onWidthsLine: SetWidth = (letters, width) => `set ${letters} ${width} on format.md's widths line`;

/** The rows of a column that show ### now and did not before the save; all of them where the save made none anew. */
export function hashFresh(model: WorkbookModel, sheet: SheetModel, col: number, before: readonly number[]): readonly number[] {
  const all = hashRows(model, sheet, col);
  const fresh = all.filter((r) => !before.includes(r));
  return fresh.length === 0 ? all : fresh;
}

/** A column's cells in `rows` that show ###, and the width that shows every one of the column's. */
export function hashSaid(
  model: WorkbookModel,
  sheet: SheetModel,
  col: number,
  rows: readonly number[],
  set: SetWidth,
): NotWhole {
  const letters = columnLetters(col);
  const needs = hashRows(model, sheet, col).map((r) => {
    const c = sheet.cells.get(r, col);
    return c === undefined ? 0 : (cellNeed(model, sheet, c)?.need ?? 0);
  });
  const need = needs.reduce((x, y) => Math.max(x, y), 0);
  const width = widthFor(need, WIDEST_COLUMN);
  const it = rows.length === 1 ? "it" : "them";
  const how =
    width >= need
      ? `width ${width} shows ${it} (it is ${widthNow(sheet, col)}): ${set(letters, width)}`
      : `no column width a save sets shows ${it}: give ${it} a shorter number format`;
  const seen = rows.length === 1 ? "shows ###, not its value" : "show ###, not their values";
  return { cells: cellsNamed(letters, rows), seen, how };
}

/** A column's cells that show ### now, but for the rows that did before the save, and the width that shows them. */
export function hashLine(
  model: WorkbookModel,
  sheet: SheetModel,
  col: number,
  before: readonly number[],
): string {
  const { cells, seen, how } = hashSaid(model, sheet, col, hashFresh(model, sheet, col, before), onWidthsLine);
  return `${sheet.name} column ${columnLetters(col)}: ${cells} ${seen}; ${how}`;
}

/** The percent under which a print is small type. */
export const READS = 70;

/** What a column at width `size` costs the print of a sheet fitted to its page across, where it is small type then. */
function costOf(model: WorkbookModel, sheet: SheetModel, col: number, size: number): CutColumn["costs"] {
  if (!sheet.print.fitWidth) return null;
  const then = printEstimate(model, atWidths(sheet, new Map([[col, size]]))).scale;
  const now = printEstimate(model, sheet).scale;
  return then < now && then < READS ? { now, then } : null;
}

/** Times its width a table's column is widened for a line over the table before that spoils it. */
const SPOILS = 1.5;
/** The fewest characters a line is cut to: a table narrower than that has no room for a note. */
const LINE = 30;

/** The table a long line stands over or under, in a column of it that is too narrow for the line: `need` digits. */
function besideOf(model: WorkbookModel, sheet: SheetModel, c: CellModel, need: number): Beside | null {
  const { row, col } = c.at;
  if (widthFor(need, WIDEST_COLUMN) <= widthNow(sheet, col) * SPOILS) return null;
  if (["right", "center"].includes(model.styles.classOf(c.xf)?.align.horizontal ?? "")) return null;
  const tables = regionsOf(sheet, model).filter((r) => r.headerRow !== null && r.range.left <= col && col <= r.range.right);
  const top = (r: Region): number => r.headerRow ?? r.range.top;
  if (tables.some((r) => top(r) <= row && row <= r.range.bottom)) return null;
  const table = tables.find((r) => row < top(r)) ?? tables.at(-1);
  const lines = table === undefined ? null : linesWithin(model, sheet, c, table.range.right);
  if (table === undefined || lines === null || (lines.lines > 1 && lines.chars < LINE)) return null;
  return { table, side: row < top(table) ? "over" : "under", ...lines };
}

/** What shows whole a line that stands beside a table, without widening the table's column for it. */
function besideText({ sheet, col, rows }: CutColumn, { table, side, chars, lines }: Beside): string {
  const [they, it] = rows.length === 1 ? ["it stands", "it shows"] : ["they stand", "they show"];
  const area = formatA1({ ...table.range, top: table.headerRow ?? table.range.top }, null);
  const cut = lines === 1 ? "" : `in ${rows.length === 1 ? `${lines} ` : ""}lines of at most ${chars} characters, each `;
  return `${they} ${side} the table ${area}, whose column ${columnLetters(col)} stays ${widthNow(sheet, col)} wide: ${cut}on a row that holds nothing else${lines === 1 ? "" : ","} ${it} whole`;
}

/** The widest a column is made for a text on one line, about what a page upright holds: a longer one is wrapped. */
export const ONE_LINE = 90;
/** The width of a column for such a text. */
const WRAPPED = 60;

/** The most lines a text is offered to be wrapped in beside the width that shows it on one. */
const LINES = 3;

/**
 * ", or wrap it", and the height stored for its row taken off, which openpyxl writes as one set by hand, under which the
 * lines hide; "" where a text takes many lines that way.
 */
export function orWrapped(cut: readonly CutColumn[]): string {
  if (cut.some((c) => c.need > LINES * widthNow(c.sheet, c.col))) return "";
  const rows = cut.flatMap((c) => c.rows.map((r) => ({ r, high: c.sheet.rows.get(r)?.size != null })));
  const high = new Set(rows.flatMap((x) => (x.high ? [x.r] : [])));
  const off = high.size === 0 ? "" : ` and take the height off ${high.size === 1 ? `row ${[...high].join("")}` : "their rows"}`;
  return `, or wrap ${rows.length === 1 ? "it" : "them"}${off}`;
}

/** What shows a column's cut texts whole: its width, or a wrap where one line would take too wide a column or too small a print. */
function wider(c: CutColumn, set: SetWidth): string {
  const { sheet, col, rows, need, costs } = c;
  const letters = columnLetters(col);
  const them = rows.length === 1 ? "it" : "them";
  const width = widthFor(need, WIDEST_COLUMN);
  const now = widthNow(sheet, col);
  if (width < need) return `no column width a save sets shows ${them} whole: wrap ${them}`;
  if (costs !== null) return `wrap ${them}, as width ${width}, which shows ${them} whole on one line (it is ${now}), prints the sheet at about ${costs.then}%, not ${costs.now}%`;
  if (width <= ONE_LINE) return `width ${width} shows ${them} whole (it is ${now}): ${set(letters, width)}${orWrapped([c])}`;
  if (now >= WRAPPED) return `wrap ${them}, as one line takes width ${width} (it is ${now})`;
  return `width ${WRAPPED} holds ${them} wrapped, where one line takes ${width} (it is ${now}): ${set(letters, WRAPPED)} and wrap ${them}`;
}

export function cutSaid(c: CutColumn, set: SetWidth): NotWhole {
  const letters = columnLetters(c.col);
  const how = c.beside === null ? wider(c, set) : besideText(c, c.beside);
  const further = c.further.slice(0, NAMED).map((r) => `${letters}${r}`);
  const by =
    c.further.length === 0
      ? "the next cell"
      : c.further.length === c.rows.length
        ? "a filled cell past the empty ones it runs over"
        : `the next cell, or a filled cell past empty ones (${further.join(", ")})`;
  const seen = `${c.rows.length === 1 ? "shows its" : "show their"} text cut off by ${by}`;
  return { cells: cellsNamed(letters, c.rows), seen, how };
}

export function cutLine(c: CutColumn): string {
  const { cells, seen, how } = cutSaid(c, onWidthsLine);
  return `${c.sheet.name} column ${columnLetters(c.col)}: ${cells}, which this save wrote, ${seen}; ${how}`;
}

/** Each column with text the save wrote that the next cell cuts off now; the lines beside a table in it apart. */
export function cutWritten(after: WorkbookModel, edits: readonly SheetEdit[]): CutColumn[] {
  return after.sheets.flatMap((s) =>
    cutAmong(after, s, writtenCells(edits.filter((e) => "sheet" in e && e.sheet === s.name))),
  );
}

/** The columns of a sheet with text cut off by the next cell among `cells`. */
export function cutAmong(
  after: WorkbookModel,
  s: SheetModel,
  cells: Iterable<{ readonly row: number; readonly col: number }>,
): CutColumn[] {
  if (s.kind !== "worksheet") return [];
  const cut = new Map<string, CutColumn>();
  for (const { row, col } of cells) {
    const c = s.cells.get(row, col);
    const at = c === undefined ? null : cutOf(after, s, c);
    if (c === undefined || at === null) continue;
    const beside = besideOf(after, s, c, at.need);
    const key = `${col}:${beside === null ? "" : `${beside.side}${beside.table.id}`}`;
    const was = cut.get(key);
    cut.set(key, {
      sheet: s,
      col,
      rows: [...(was?.rows ?? []), row],
      need: Math.max(was?.need ?? 0, at.need),
      further: at.next ? (was?.further ?? []) : [...(was?.further ?? []), row],
      standIn: was?.standIn ?? standInOf(after, c.xf),
      beside: together(was?.beside ?? null, beside),
      costs: null,
    });
  }
  const sorted = (rows: readonly number[]): number[] => rows.toSorted((a, b) => a - b);
  return [...cut.values()]
    .toSorted((a, b) => a.col - b.col)
    .map((x) => {
      const costs = x.beside === null ? costOf(after, s, x.col, widthFor(x.need, WIDEST_COLUMN)) : null;
      return { ...x, rows: sorted(x.rows), further: sorted(x.further), costs };
    });
}

/** Two lines' ways to stand beside one table as one: the shorter lines and the more of them, of those that take any. */
function together(a: Beside | null, b: Beside | null): Beside | null {
  if (a === null || b === null || a.lines === 1) return b;
  if (b.lines === 1) return a;
  return { ...b, chars: Math.min(a.chars, b.chars), lines: Math.max(a.lines, b.lines) };
}
