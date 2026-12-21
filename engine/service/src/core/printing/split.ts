// A typed text that runs from its cell past the sheet's other columns, and so sets the printed width, cut into lines
// one a cell down its column, each short enough to keep within those columns: the way out a save writes as plain cells,
// where wrapping it in its own column makes one row as tall as all its lines. The columns are measured as Excel on
// Windows and LibreOffice draw them, narrower than on a Mac, so the lines keep within them in all three.
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import type { PrintEstimate } from "./estimate.ts";
import { columnPoints, holds, NARROW_DIGIT_PX, textPoints } from "./measure.ts";

type Spill = NonNullable<PrintEstimate["spill"]>;

/** The most characters a line holds, and how many lines, one a cell down from the text's own. */
export interface Split {
  readonly chars: number;
  readonly lines: number;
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

/**
 * The longest lines the text that runs out takes that each keep within the columns from its own to the last printed
 * were it in its cell, where it is typed text, those columns are more than its own, and the rows its lines go in are
 * empty there; else null.
 */
export function splitOf(model: WorkbookModel, sheet: SheetModel, spill: Spill): Split | null {
  const { at, within } = spill;
  const c = sheet.cells.get(at.row, at.col);
  if (within <= at.col || c === undefined || c.input.kind !== "text") return null;
  const text = c.input.s;
  let room = 0;
  for (let col = at.col; col <= within; col++) room += columnPoints(sheet, col, NARROW_DIGIT_PX);
  const guess = Math.ceil((room * text.length) / textPoints(model, c, text)) + 2;
  for (let chars = Math.min(text.length - 1, guess); chars > 0; chars--) {
    const lines = cut(text, chars);
    if (lines === null) return null;
    if (lines.every((l) => textPoints(model, c, l) <= room))
      return free(sheet, [at.row + 1, at.row + lines.length - 1], [at.col, within])
        ? { chars, lines: lines.length }
        : null;
  }
  return null;
}

/** "written as lines of at most 46 characters, one a cell in A8 to A12, it keeps within columns A to D". */
export function splitText(spill: Spill, split: Split): string {
  const { row, col } = spill.at;
  const cell = (r: number): string => formatA1({ top: r, left: col, bottom: r, right: col }, null);
  return `written as lines of at most ${split.chars} characters, one a cell in ${cell(row)} to ${cell(row + split.lines - 1)}, it keeps within columns ${columnLetters(col)} to ${columnLetters(spill.within)}`;
}
