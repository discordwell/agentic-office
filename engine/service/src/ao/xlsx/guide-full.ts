// The full form's example and checks for a workbook: a total put under a table of the file, or an average where it has
// its total, and a column filled beside it, each with its look; where no sheet holds a table of numbers, a small one.
import { NEW_WORDS, type GuideFull, type Shown } from "@agentic-office/contracts/folder";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { isFilled, kindOf, regionsOf } from "../../core/regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { sheetPath } from "./sheet-path.ts";

const cell = (row: number, col: number): string => `${columnLetters(col)}${row}`;
const down = (top: number, bottom: number, col: number): string =>
  formatA1({ top, bottom, left: col, right: col }, null);
const along = (row: number, left: number, right: number): string =>
  formatA1({ top: row, bottom: row, left, right }, null);

const atEnd = (sheet: SheetModel): string => `at the end of ${sheetPath(sheet.name)}`;
const looks = (sheet: SheetModel, lines: readonly string[]): Shown => ({
  says: `Their looks, put in under \`## ${sheet.name}\` in format.md`,
  lines,
});

/** A table with two rows or more and a column of numbers alone, each typed, the last such column. */
function numbersOf(sheet: SheetModel, model: WorkbookModel): { r: Region; col: number } | null {
  for (const r of regionsOf(sheet, model)) {
    const { first, last } = r.data;
    if (r.source === "form" || r.confidence === "low" || last <= first) continue;
    const typed = (col: number): boolean => {
      for (let row = first; row <= last; row++) {
        const c = sheet.cells.get(row, col);
        if (c?.input.kind !== "number" || kindOf(c, model.styles) !== "number") return false;
      }
      return true;
    };
    const col = r.columns.findLast((c) => c.col > r.range.left && typed(c.col))?.col;
    if (col !== undefined) return { r, col };
  }
  return null;
}

/** The first row under the table with nothing in it, and the first column beside it. */
function freeBy(sheet: SheetModel, r: Region): { readonly row: number; readonly col: number } {
  const used = sheet.used ?? r.range;
  const { top, bottom, left, right } = r.range;
  const under = Math.max(bottom, r.totalRow ?? 0) + 1;
  const empty = (row: number, col: number): boolean => !isFilled(sheet.cells.get(row, col));
  let [a, b] = [true, true];
  for (let col = left; col <= right; col++) a &&= empty(under, col);
  for (let row = r.headerRow ?? top; row <= bottom; row++) b &&= empty(row, right + 1);
  return { row: a ? under : used.bottom + 1, col: b ? right + 1 : used.right + 1 };
}

function onTable(sheet: SheetModel, { r, col }: { r: Region; col: number }): Shown[] {
  const { first, last } = r.data;
  const free = freeBy(sheet, r);
  const head = r.headerRow;
  const [said, sum] = r.totalRow === null ? ["A total", "SUM"] : ["An average", "AVERAGE"];
  return [
    {
      says: `${said} under the numbers of column ${columnLetters(col)}, put in ${atEnd(sheet)}`,
      lines: [
        `${cell(free.row, r.range.left)}: ${NEW_WORDS}`,
        `${cell(free.row, col)}: =${sum}(${down(first, last, col)})`,
      ],
    },
    {
      says: "A column beside the table, one formula filled down its rows, put in there too",
      lines: [
        ...(head === null ? [] : [`${cell(head, free.col)}: ${NEW_WORDS}`]),
        `${down(first, last, free.col)}: =${cell(first, col)}*2`,
      ],
    },
    looks(sheet, [
      `${along(free.row, r.range.left, col)}: bold · top border`,
      ...(head === null ? [] : [`${cell(head, free.col)}: like ${cell(head, col)}`]),
      `${down(first, last, free.col)}: like ${cell(first, col)}`,
    ]),
  ];
}

function newTable(sheet: SheetModel): Shown[] {
  const top = sheet.used === null ? 1 : sheet.used.bottom + 2;
  const [first, last, total] = [top + 1, top + 2, top + 3];
  return [
    {
      says: `A small table with its total, put in ${atEnd(sheet)}`,
      lines: [
        `A${top}: Item`,
        `B${top}: Amount`,
        `A${first}: ${NEW_WORDS}`,
        `B${first}: 12`,
        `A${last}: ${NEW_WORDS}`,
        `B${last}: 30`,
        `A${total}: Total`,
        `B${total}: =SUM(B${first}:B${last})`,
      ],
    },
    {
      says: "A column beside it, one formula filled down its rows, put in there too",
      lines: [`C${top}: Twice the amount`, `C${first}:C${last}: =B${first}*2`],
    },
    looks(sheet, [
      `A${top}:C${top}: bold · bottom border`,
      `A${total}:B${total}: bold · top border`,
    ]),
  ];
}

function example(model: WorkbookModel): Shown[] {
  const open = model.sheets.filter(
    (s) => s.kind === "worksheet" && s.state === "visible" && !s.protected,
  );
  for (const s of open) {
    const at = numbersOf(s, model);
    if (at !== null) return onTable(s, at);
  }
  return open[0] === undefined ? [] : newTable(open[0]);
}

export const xlsxFull = (model: WorkbookModel): GuideFull => ({
  example: example(model),
  read: "read book.md and the lines of each sheet the request is about before you change any.",
  edit: "change the lines the request asks for, put new ones in where they go, and leave every other line as it is.",
  look: '`ao look "<file>"`. Open each page\'s picture it names.',
  answer: [
    'After a formula, `reading B "Amount"` names the column it reads: the one you meant.',
    'No cell of yours is under "Cells that now show an error".',
  ],
  page: "page",
  check: [
    "No #### and no words cut off: `widths: B fit` in format.md fits a column to its cells.",
    "Each new row, column or total looks like its neighbours.",
    "No table cut between two pages side by side, no page of rows without its headings.",
  ],
});
