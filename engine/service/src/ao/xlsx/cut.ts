// Text a workbook save wrote that a filled neighbour cuts off. The folder's save widens no text column, since a
// width nobody asked for changes the sheet's look; the receipt names the cells and the width that shows them whole,
// which format.md's widths line sets up to Excel's widest column, and the model decides: widen the column, or wrap
// them; wrapping comes first where the wider column would print a sheet fitted to its page across in smaller type than
// reads well, or any other on more pages across (width-cost.ts). Only text wider than that column is told to wrap alone. A long line over or under a table, in a narrow column of
// it, is told neither, as both spoil the table: on a row that holds nothing else it runs on over the table's columns, and
// a short one with its value in the next cell, as under a list's last column, runs on to the left once it is set at the right. A number or a date that shows ### is named with its
// width too, and never told to wrap, which Excel does to text alone.
import { WIDEST_COLUMN } from "@agentic-office/contracts";
import { linesWithin } from "../../core/printing/index.ts";
import { cellNeed, cutOf, narrowColumns, regionsOf, runsLeft, showsHashes, shownText, standInOf, textNeed, widthFor, type Cut, type StandIn } from "../../core/regions/index.ts";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { widthOf } from "./at-widths.ts";
import type { SheetEdit } from "./edits.ts";
import { fitsWide, widthCost, type WidthCost, type Widths } from "./width-cost.ts";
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
  /** Whether each is cut off by the next cell and shows whole over the empty ones before it, set at the right. */
  readonly leftwards: boolean;
}

/** A column's cells the save wrote that the next cell cuts off, by row, and the width their widest needs. */
export interface CutColumn {
  readonly sheet: SheetModel;
  readonly col: number;
  readonly rows: readonly number[];
  readonly need: number;
  /** What the longest of them needs wrapped, when it no longer runs on over empty cells beside it. */
  readonly whole: number;
  /** What the longest word of them needs, under which a wrap would break it in two. */
  readonly word: number;
  /** Rows whose text a filled cell past empty ones cuts off, not the next cell. */
  readonly further: readonly number[];
  /** What measured the first of them, where their face is one ao has no widths of. */
  readonly standIn: StandIn | null;
  /** The table they stand beside, whose column their width would spoil; null for cells told that width. */
  readonly beside: Beside | null;
  /** What the column that wide costs the sheet's print; null for nothing. `held`: not with the sheet one page wide. */
  readonly costs: (WidthCost & { readonly held: boolean }) | null;
  /** What the width of its longest word costs, where the sheet one page wide still reads with it; null for nothing. */
  readonly wordCosts: WidthCost | null;
  /** Where it costs that, the wider column the page has room for that holds a long text in a few lines; null for none. */
  readonly room: number | null;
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

/** Columns beside one another that have one width. */
export interface ColumnRun {
  readonly first: number;
  readonly last: number;
  readonly width: number;
}
/** "A:C 10" or "A 6 · B 46", as a widths line has them. */
export const runWords = (runs: readonly ColumnRun[]): string =>
  runs.map((r) => `${columnLetters(r.first)}${r.first === r.last ? "" : `:${columnLetters(r.last)}`} ${r.width}`).join(" · ");

/** How a column's width and a sheet's pages are set: in the folder's files, or, for a workbook with no folder, in itself. */
export interface Ways {
  readonly width: (letters: string, width: number) => string;
  readonly widths: (runs: readonly ColumnRun[]) => string;
  /** Whether what wraps merged cells makes their row as high as the lines take, which Excel does not. */
  readonly fitsMerged: boolean;
  readonly pagesWide: (pages: number) => string;
}
export const IN_FOLDER: Ways = {
  width: (letters, width) => `set ${letters} ${width} on format.md's widths line`,
  widths: (runs) => `set ${runWords(runs)} on format.md's widths line`,
  fitsMerged: true,
  pagesWide: (pages) => `write \` · ${pages === 1 ? "one page" : `${pages} pages`} wide\` on the sheet's line in book.md`,
};

/** ", and set the sheet to one page wide, which otherwise prints on 2 pages across, not 1". */
const andPagesWide = ({ prints, how }: WidthCost, { pagesWide }: Ways, pages = 1): string => `, and ${pagesWide(pages)}, which otherwise ${prints} ${how}`;

/** The rows of a column that show ### now and did not before the save; all of them where the save made none anew. */
export function hashFresh(model: WorkbookModel, sheet: SheetModel, col: number, before: readonly number[]): readonly number[] {
  const all = hashRows(model, sheet, col);
  const fresh = all.filter((r) => !before.includes(r));
  return fresh.length === 0 ? all : fresh;
}

/** The digits that the widest of a column's cells that show ### needs. */
const hashNeed = (model: WorkbookModel, sheet: SheetModel, col: number): number =>
  hashRows(model, sheet, col).reduce((most, r) => {
    const c = sheet.cells.get(r, col);
    return Math.max(most, c === undefined ? 0 : (cellNeed(model, sheet, c)?.need ?? 0));
  }, 0);

/** The widths that show every ### of a sheet. */
const hashWidths = (model: WorkbookModel, sheet: SheetModel): Widths =>
  new Map(narrowColumns(model, sheet).flatMap((n) => (n.cells === 0 ? [] : [[n.col, widthFor(hashNeed(model, sheet, n.col), WIDEST_COLUMN)] as const])));

/** A column's cells in `rows` that show ###, and the width that shows every one of the column's. */
export function hashSaid(
  model: WorkbookModel,
  sheet: SheetModel,
  col: number,
  rows: readonly number[],
  ways: Ways,
): NotWhole {
  const letters = columnLetters(col);
  const all = hashWidths(model, sheet);
  const need = hashNeed(model, sheet, col);
  const width = widthFor(need, WIDEST_COLUMN);
  const costs = widthCost(model, sheet, new Map([[col, width]]), all);
  const pages = costs?.pages ?? null;
  const page = costs !== null && pages !== null && fitsWide(model, sheet, all, pages) ? andPagesWide(costs, ways, pages) : "";
  const it = rows.length === 1 ? "it" : "them";
  const how =
    width >= need
      ? `width ${width} shows ${it} (it is ${widthNow(sheet, col)}): ${ways.width(letters, width)}${page}`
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
  const { cells, seen, how } = hashSaid(model, sheet, col, hashFresh(model, sheet, col, before), IN_FOLDER);
  return `${sheet.name} column ${columnLetters(col)}: ${cells} ${seen}; ${how}`;
}

/** Times its width a table's column is widened for a line over the table before that spoils it. */
const SPOILS = 1.5;
/** The fewest characters a line is cut to: a table narrower than that has no room for a note. */
const LINE = 30;

/** The table a long line stands over or under, in a column of it that is too narrow for the line: `need` digits. */
function besideOf(model: WorkbookModel, sheet: SheetModel, c: CellModel, { need, next }: Cut): Beside | null {
  const { row, col } = c.at;
  if (widthFor(need, WIDEST_COLUMN) <= widthNow(sheet, col) * SPOILS) return null;
  if (["right", "center"].includes(model.styles.classOf(c.xf)?.align.horizontal ?? "")) return null;
  const tables = regionsOf(sheet, model).filter((r) => r.headerRow !== null && r.range.left <= col && col <= r.range.right);
  const top = (r: Region): number => r.headerRow ?? r.range.top;
  if (tables.some((r) => top(r) <= row && row <= r.range.bottom)) return null;
  const table = tables.find((r) => row < top(r)) ?? tables.at(-1);
  if (table === undefined) return null;
  const side = row < top(table) ? "over" : "under";
  if (next && runsLeft(model, sheet, c)) return { table, side, chars: need, lines: 1, leftwards: true };
  const lines = linesWithin(model, sheet, c, table.range.right);
  return lines === null || (lines.lines > 1 && lines.chars < LINE) ? null : { table, side, ...lines, leftwards: false };
}

/** What shows whole a line that stands beside a table, without widening the table's column for it. */
function besideText({ sheet, col, rows }: CutColumn, { table, side, chars, lines, leftwards }: Beside): string {
  const [they, it] = rows.length === 1 ? ["it stands", "it shows"] : ["they stand", "they show"];
  const area = formatA1({ ...table.range, top: table.headerRow ?? table.range.top }, null);
  const at = `${they} ${side} the table ${area}, whose column ${columnLetters(col)} stays ${widthNow(sheet, col)} wide: `;
  if (leftwards) return `${at}aligned right, ${rows.length === 1 ? "it runs" : "they run"} on over the empty cells before ${rows.length === 1 ? "it and shows" : "them and show"} whole`;
  const cut = lines === 1 ? "" : `in ${rows.length === 1 ? `${lines} ` : ""}lines of at most ${chars} characters, each `;
  return `${at}${cut}on a row that holds nothing else${lines === 1 ? "" : ","} ${it} whole`;
}

/** The widest a column is made for a text on one line, about what a page upright holds: a longer one is wrapped. */
export const ONE_LINE = 90;
/** The width of a column for such a text. */
const WRAPPED = 60;

/** The most lines a text is offered to be wrapped in beside the width that shows it on one. */
const LINES = 3;

const manyLines = (c: CutColumn): boolean => c.whole > LINES * widthNow(c.sheet, c.col);

/** How many of a text's words are measured, the longest by their letters. */
const MEASURED = 3;

/** The width the longest word of a cell's text needs, each letter as narrow as a program draws it. */
function wordNeed(model: WorkbookModel, c: CellModel): number {
  const words = shownText(c, model).shown.split(/\s+|(?<=-)/u).toSorted((a, b) => b.length - a.length);
  return Math.max(0, ...words.slice(0, MEASURED).map((w) => textNeed(model, c.xf, w).least));
}

/** The width that a column too narrow for a word of its texts takes for them to be wrapped; null where each word goes in it. */
function wordWidth(c: CutColumn): number | null {
  const width = widthFor(c.word, WIDEST_COLUMN);
  return c.word > widthNow(c.sheet, c.col) && width <= WRAPPED ? width : null;
}

/** "wrap it", and the height stored for its row taken off, which openpyxl writes as one set by hand, under which the lines hide. */
function wrapped(cut: readonly CutColumn[]): string {
  const rows = cut.flatMap((c) => c.rows.map((r) => ({ r, high: c.sheet.rows.get(r)?.size != null })));
  const high = new Set(rows.flatMap((x) => (x.high ? [x.r] : [])));
  const off = high.size === 0 ? "" : ` and take the height off ${high.size === 1 ? `row ${[...high].join("")}` : "their rows"}`;
  return `wrap ${rows.length === 1 ? "it" : "them"}${off}`;
}

/** ", or wrap it"; "" where a text takes many lines that way, or has a word broken. */
export const orWrapped = (cut: readonly CutColumn[]): string => (cut.some((c) => manyLines(c) || wordWidth(c) !== null) ? "" : `, or ${wrapped(cut)}`);

/** The width asked for that a text shows whole at, on one line or, for a very long one, wrapped; null for a column that wide already. */
function asked(c: CutColumn): number | null {
  const width = widthFor(c.need, WIDEST_COLUMN);
  return width <= ONE_LINE ? width : widthNow(c.sheet, c.col) >= WRAPPED ? null : WRAPPED;
}

/** The widest column up to WRAPPED that costs the sheet's print nothing, where it holds the text in a few lines; null where none does. */
function roomFor(model: WorkbookModel, c: CutColumn, others: Widths): number | null {
  let [low, high] = [Math.max(Math.min(WRAPPED, Math.ceil(c.whole / LINES)), Math.ceil(widthNow(c.sheet, c.col)), wordWidth(c) ?? 0), WRAPPED];
  const free = (width: number): boolean => widthCost(model, c.sheet, new Map([[c.col, width]]), others) === null;
  if (low > high || !free(low)) return null;
  while (low < high) {
    const mid = (low + high + 1) >> 1;
    if (free(mid)) low = mid;
    else high = mid - 1;
  }
  return low;
}

/**
 * What the width that shows a column's texts on one line costs the sheet's print, with the widths of `others`, and what
 * the one of its longest word does, with `words`, those of the other columns that are wrapped as well. A text
 * that would take many lines in the width there is gets a wider column all the same: the one the page has room for, or
 * its own where the sheet one page wide still reads. On a sheet that prints several pages across already, one such text
 * (`many`) keeps the widths of all.
 */
function costsOf(model: WorkbookModel, c: CutColumn, others: Widths, words: Widths, many: boolean): Pick<CutColumn, "costs" | "wordCosts" | "room"> {
  const { sheet, col } = c;
  const line = widthCost(model, sheet, new Map([[col, widthFor(c.need, WIDEST_COLUMN)]]), others);
  const width = asked(c);
  if (line === null || (many && line.pages !== null && line.pages > 1)) return { costs: null, wordCosts: null, room: null };
  const word = wordWidth(c);
  const asWord = new Map(word === null ? [] : [[col, word] as const]);
  const dear = word === null ? null : widthCost(model, sheet, asWord, words);
  const wordCosts = dear !== null && fitsWide(model, sheet, new Map([...words, ...asWord])) ? dear : null;
  if (line.pages === null || !manyLines(c) || width === null) return { costs: { ...line, held: true }, wordCosts, room: null };
  const own = new Map([[col, width]]);
  const costs = widthCost(model, sheet, own, others) ?? line;
  return { costs: { ...costs, held: !fitsWide(model, sheet, new Map([...others, ...own])) }, wordCosts, room: roomFor(model, c, others) };
}

/** What shows a column's cut texts whole: its width, or a wrap where one line would take too wide a column or too small a print. */
function wider(c: CutColumn, ways: Ways): string {
  const { sheet, col, rows, need, costs, room } = c;
  const letters = columnLetters(col);
  const them = rows.length === 1 ? "it" : "them";
  const width = widthFor(need, WIDEST_COLUMN);
  const now = widthNow(sheet, col);
  const wrap = wrapped([c]);
  if (width < need) return `no column width a save sets shows ${them} whole: ${wrap}`;
  const holds = (at: number, page: string): string => `width ${at} holds ${them} wrapped, where one line takes ${width} (it is ${now}): ${ways.width(letters, at)}${page === "" ? " and" : `${page}, and`} ${wrap}`;
  if (room !== null) return holds(room, "");
  // The width to keep comes first: a line that began with the wider one was followed in both.
  if (costs?.held === true) {
    const word = wordWidth(c);
    const holdsWord = `width ${word} holds ${rows.length === 1 ? "its" : "their"} longest word (it is ${now}): ${ways.width(letters, word ?? now)}`;
    if (c.wordCosts !== null) return `${holdsWord}${andPagesWide(c.wordCosts, ways)}, and ${wrap}`;
    return `${word === null ? `leave column ${letters} at width ${now}` : holdsWord} and ${wrap}: one line would take width ${width}, which ${costs.prints} the sheet ${costs.how}${costs.beside}`;
  }
  const page = costs === null ? "" : andPagesWide(costs, ways);
  if (width <= ONE_LINE) return `width ${width} shows ${them} whole (it is ${now}): ${ways.width(letters, width)}${page}${orWrapped([c])}`;
  if (now >= WRAPPED) return `${wrap}, as one line takes width ${width} (it is ${now})`;
  return holds(WRAPPED, page);
}

export function cutSaid(c: CutColumn, ways: Ways): NotWhole {
  const letters = columnLetters(c.col);
  const how = c.beside === null ? wider(c, ways) : besideText(c, c.beside);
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
  const { cells, seen, how } = cutSaid(c, IN_FOLDER);
  return `${c.sheet.name} column ${columnLetters(c.col)}: ${cells}, which this save wrote, ${seen}; ${how}`;
}

/** Each column with text the save wrote that the next cell cuts off now; the lines beside a table in it apart. */
export function cutWritten(after: WorkbookModel, edits: readonly SheetEdit[]): CutColumn[] {
  return after.sheets.flatMap((s) =>
    cutAmong(after, s, writtenCells(edits.filter((e) => "sheet" in e && e.sheet === s.name))),
  );
}

type Cells = Iterable<{ readonly row: number; readonly col: number }>;

/** The columns of a sheet with text cut off by the next cell among `cells`; `told`: those of the sheet a reader is told of with them. */
export function cutAmong(after: WorkbookModel, s: SheetModel, cells: Cells, told: Cells = []): CutColumn[] {
  const hashes = hashWidths(after, s);
  // A column that its figures ask to be wider has room for a word that goes in the width they take.
  const cutIn = (of: Cells): CutColumn[] => cutColumns(after, s, of).map((c) => ((hashes.get(c.col) ?? 0) >= c.word ? { ...c, word: 0 } : c));
  const cut = cutIn(cells);
  if (cut.length === 0) return cut;
  const columns = [...cutIn(told), ...cut].filter((c) => c.beside === null);
  const others = new Map([...hashes, ...columns.flatMap((c) => [[c.col, asked(c) ?? widthNow(s, c.col)] as const])]);
  const words = new Map([...hashes, ...columns.flatMap((c) => [[c.col, wordWidth(c) ?? widthNow(s, c.col)] as const])]);
  return cut.map((c) => (c.beside === null ? { ...c, ...costsOf(after, c, others, words, columns.some(manyLines)) } : c));
}

function cutColumns(after: WorkbookModel, s: SheetModel, cells: Cells): CutColumn[] {
  if (s.kind !== "worksheet") return [];
  const cut = new Map<string, CutColumn>();
  for (const { row, col } of cells) {
    const c = s.cells.get(row, col);
    const at = c === undefined ? null : cutOf(after, s, c);
    if (c === undefined || at === null) continue;
    const beside = besideOf(after, s, c, at);
    const key = `${col}:${beside === null ? "" : `${beside.side}${beside.table.id}`}`;
    const was = cut.get(key);
    cut.set(key, {
      sheet: s,
      col,
      rows: [...(was?.rows ?? []), row],
      need: Math.max(was?.need ?? 0, at.need),
      whole: Math.max(was?.whole ?? 0, at.need, cellNeed(after, s, c)?.need ?? 0),
      word: Math.max(was?.word ?? 0, wordNeed(after, c)),
      further: at.next ? (was?.further ?? []) : [...(was?.further ?? []), row],
      standIn: was?.standIn ?? standInOf(after, c.xf),
      beside: together(was?.beside ?? null, beside),
      costs: null,
      wordCosts: null,
      room: null,
    });
  }
  const sorted = (rows: readonly number[]): number[] => rows.toSorted((a, b) => a - b);
  return [...cut.values()]
    .toSorted((a, b) => a.col - b.col)
    .map((x) => ({ ...x, rows: sorted(x.rows), further: sorted(x.further) }));
}

/** Two lines' ways to stand beside one table as one: the shorter lines and the more of them, of those that take any. */
function together(a: Beside | null, b: Beside | null): Beside | null {
  if (a === null || b === null) return b;
  const leftwards = a.leftwards && b.leftwards;
  if (a.lines === 1) return { ...b, leftwards };
  if (b.lines === 1) return { ...a, leftwards };
  return { ...b, leftwards, chars: Math.min(a.chars, b.chars), lines: Math.max(a.lines, b.lines) };
}
