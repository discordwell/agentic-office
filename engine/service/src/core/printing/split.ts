// A typed text that runs from its cell past the sheet's other columns, and so sets the printed width, cut into lines
// one a cell down its column, each short enough to keep within those columns: the way out a save writes as plain cells,
// where wrapping it in its own column makes one row as tall as all its lines. The columns are measured as Excel on
// Windows and LibreOffice draw them, narrower than on a Mac, so the lines keep within them in all three.
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import type { PrintEstimate } from "./estimate.ts";
import { columnPoints, holds, NARROW_DIGIT_PX, textPoints } from "./measure.ts";

type Spill = NonNullable<PrintEstimate["spill"]>;

/**
 * The most characters a line holds, how many lines, one a cell down from the text's own, and whether their rows are to
 * be inserted, as the ones under it hold something.
 */
export interface Split {
  readonly chars: number;
  readonly lines: number;
  readonly inserted: boolean;
}

/** `text`'s words in lines of at most `chars` characters, each as full as it goes; null where a word is longer. */
function cut(text: string, chars: number): string[] | null {
  const lines: string[] = [];
  let line = "";
  for (const word of text.split(/\s+/u).filter((w) => w !== "")) {
    if (word.length > chars) return null;
    if (line === "") line = word;
    else if (line.length + 1 + word.length <= chars) line = `${line} ${word}`;
    else {
      lines.push(line);
      line = word;
    }
  }
  return line === "" ? lines : [...lines, line];
}

/** Whether rows `first` to `last` of columns `left` to `right` hold nothing and no merge. */
function free(sheet: SheetModel, [first, last]: readonly [number, number], [left, right]: readonly [number, number]): boolean {
  for (let r = first; r <= last; r++)
    for (let c = left; c <= right; c++) if (holds(sheet.cells.get(r, c))) return false;
  return !sheet.merges.some((m) => m.top <= last && m.bottom >= first && m.left <= right && m.right >= left);
}

/** Whether rows go in under row `r` and part nothing: its one cell stands alone, in no table and no merge that goes on. */
function parts(sheet: SheetModel, r: number): boolean {
  const alone = sheet.cells.row(r).filter(holds).length === 1;
  const on = (x: { readonly top: number; readonly bottom: number }): boolean => x.top <= r && x.bottom > r;
  return !alone || sheet.merges.some(on) || sheet.tables.some((t) => on(t.range));
}

/** A typed text in the longest lines that each keep within the columns from its own to `last`; null where none do. */
export function linesWithin(
  model: WorkbookModel,
  sheet: SheetModel,
  c: CellModel,
  last: number,
): Pick<Split, "chars" | "lines"> | null {
  if (c.input.kind !== "text") return null;
  const text = c.input.s;
  let room = 0;
  for (let col = c.at.col; col <= last; col++) room += columnPoints(sheet, col, NARROW_DIGIT_PX);
  if (textPoints(model, c, text) <= room) return { chars: text.length, lines: 1 };
  const guess = Math.ceil((room * text.length) / textPoints(model, c, text)) + 2;
  for (let chars = Math.min(text.length - 1, guess); chars > 0; chars--) {
    const lines = cut(text, chars);
    if (lines === null) return null;
    if (lines.every((l) => textPoints(model, c, l) <= room)) return { chars, lines: lines.length };
  }
  return null;
}

/**
 * The longest lines the text that runs out takes that each keep within the columns from its own to the last printed
 * were it in its cell, where it is typed text, those columns are more than its own, and the rows its lines go in are
 * empty there or can be put in under it; else null.
 */
export function splitOf(model: WorkbookModel, sheet: SheetModel, spill: Spill): Split | null {
  const { at, within } = spill;
  const c = sheet.cells.get(at.row, at.col);
  if (within <= at.col || c === undefined) return null;
  const split = linesWithin(model, sheet, c, within);
  if (split === null || split.lines === 1) return null;
  const inserted = !free(sheet, [at.row + 1, at.row + split.lines - 1], [at.col, within]);
  return inserted && parts(sheet, at.row) ? null : { ...split, inserted };
}

/**
 * The way out for texts that no lines take: "`wrap` on a line for column C's cells in format.md keeps it in its
 * column"; with the others that set the width too in other columns, each column named.
 */
export function wrapText(spill: Spill): string {
  const cols = [...new Set([spill.at, ...spill.others].map((a) => a.col))].sort((a, b) => a - b);
  const [first, ...rest] = cols.map((c) => columnLetters(c));
  return rest.length === 0
    ? `\`wrap\` on a line for column ${first ?? ""}'s cells in format.md keeps it in its column`
    : `\`wrap\` on a line for the cells of columns ${[first, ...rest.slice(0, -1)].join(", ")} and ${rest.at(-1) ?? ""} in format.md keeps the texts in their columns`;
}

/** What that leaves: "so the sheet prints 2 pages across at about 81%". */
export const acrossText = (bare: PrintEstimate["bare"]): string =>
  `so the sheet prints ${bare.wide === 1 ? "one page" : `${bare.wide} pages`} across at about ${bare.scale}%`;

/** The others named, three at most. */
const NAMED = 3;

/**
 * "written as lines of at most 46 characters, one a cell in A8 to A12, it keeps within columns A to D"; where the rows
 * under it hold something, the line that puts its rows in first; then the other texts that run past those columns.
 */
export function splitText(spill: Spill, split: Split): string {
  const { row, col } = spill.at;
  const cell = (r: number, c = col): string => formatA1({ top: r, left: c, bottom: r, right: c }, null);
  const lines = `lines of at most ${split.chars} characters, one a cell in ${cell(row)} to ${cell(row + split.lines - 1)}`;
  const columns = `columns ${columnLetters(col)} to ${columnLetters(spill.within)}`;
  const one = split.inserted
    ? `after \`insert ${split.lines - 1} rows after ${row}\`, its words in ${lines}, keep within ${columns}`
    : `written as ${lines}, it keeps within ${columns}`;
  const names = spill.others.slice(0, NAMED).map((a) => cell(a.row, a.col));
  const more = spill.others.length - names.length;
  const listed = more > 0 ? `${names.join(", ")} and ${more} more` : names.join(" and ");
  const past = `past column ${columnLetters(spill.within)} too, the same way in a later save`;
  if (names.length === 0) return one;
  return names.length === 1
    ? `${one}, and ${listed}'s text, which runs ${past}`
    : `${one}, and the texts of ${listed}, which run ${past}`;
}
