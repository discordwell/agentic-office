// Numbers of many digits that a script wrote as numbers, the code under a jar's bars or a phone's: in a cell without a
// number format Excel shows one of twelve digits and more in powers of ten, "5.0E+12", and a shorter one too where its
// column is too narrow for its digits. LibreOffice draws the first in full, so a picture made with it shows nothing
// wrong. And of a number with more than fifteen digits Excel keeps fifteen, whatever its format.
import type { Finding } from "@agentic-office/service/ao/check";
import { cellNeed, columnWidth, PADDING, widthFor } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { codeOf, plain } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import { withoutZeros } from "./book-lost-in-reading.ts";
import { once, type BookLook } from "./parts.ts";

/** Digits that Excel shows of a number in a cell without a format, and keeps of any. */
const SHOWN = 11;
const KEPT = 15;
/** From so many digits on, a number too wide for its column stands in powers of ten there. */
const LONG = 7;
/** Past so many it is a measure, and written in powers of ten anywhere. */
const MOST = 20;

interface Long {
  readonly cell: CellModel;
  readonly digits: string;
  /** The width of a column that shows it in full, where its own is too narrow; null for one of too many digits for any. */
  readonly width: number | null;
}

const digitsOf = (c: CellModel): string => (c.input.kind === "number" && Math.abs(c.input.n) < 10 ** MOST ? String(Math.abs(c.input.n)) : "");
const cellsOf = (sheet: SheetModel): CellModel[] => sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter((c) => c.formula === null && c.input.kind === "number" && Number.isInteger(c.input.n)));

const isCut = (digits: string): boolean => digits.replace(/0+$/u, "").length > KEPT;

/** The numbers of a sheet that Excel shows in powers of ten. */
function inPowers(model: WorkbookModel, sheet: SheetModel): Long[] {
  return cellsOf(sheet).flatMap((cell): Long[] => {
    const digits = digitsOf(cell);
    if (digits.length < LONG || isCut(digits) || !plain(codeOf(model, cell))) return [];
    if (digits.length > SHOWN) return [{ cell, digits, width: null }];
    const need = cellNeed(model, sheet, cell)?.need ?? 0;
    return need - PADDING > columnWidth(sheet, cell.at.col) ? [{ cell, digits, width: widthFor(need) }] : [];
  });
}

const powers = (digits: string): string => {
  const [figure = "", power = ""] = Number(digits).toExponential(1).split("e+");
  return `"${figure}E+${power.padStart(2, "0")}"`;
};
const lengths = (all: readonly string[]): string => {
  const of = all.map((d) => d.length);
  const [least, most] = [Math.min(...of), Math.max(...of)];
  return least === most ? `${most}` : `${least} to ${most}`;
};

/** The line on some of them: on those of too many digits for any column, or on those whose own is too narrow. */
function powersFinding(sheet: SheetModel, all: readonly Long[]): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const many = all.length > 1;
  const [it, column] = [many ? "them" : "it", new Map(all.flatMap((l) => (l.width === null ? [] : [[l.cell.at.col, l.width] as const])))];
  const holds = `${many ? "they hold numbers" : "it holds a number"} of ${lengths(all.map((l) => l.digits))} digits`;
  const cols = [...column.keys()].toSorted((a, b) => a - b).map((c) => columnLetters(c));
  const why = column.size === 0
    ? `, which Excel shows in powers of ten, ${powers(first.digits)}, in ${many ? "cells" : "a cell"} without a number format, however wide the column is`
    : `, for which ${cols.length > 1 ? "columns" : "column"} ${listed(cols)} ${cols.length > 1 ? "are" : "is"} too narrow: Excel shows ${it} in powers of ten, ${powers(first.digits)}`;
  const widths = [...column].map(([col, width]) => `column ${columnLetters(col)} a width of ${width}`);
  return [{
    key: `powers of ten ${column.size === 0 ? "" : "narrow "}${sheet.name}`,
    at: cellsOn(sheet.name, all.map((l) => l.cell.at)),
    seen: `${holds}${why}`,
    fix: `Give ${it} the number format \`0\`, or \`#,##0\` where ${many ? "they are amounts" : "it is an amount"}${widths.length === 0 ? "" : `, and ${listed(widths)}`}`,
    rank: 1,
  }];
}

function cutFinding(sheet: SheetModel, cells: readonly CellModel[]): Finding[] {
  if (cells.length === 0) return [];
  const many = cells.length > 1;
  const digits = cells.map(digitsOf);
  const past = Math.max(...digits.map((d) => d.length)) - KEPT;
  return [{
    key: `digits lost ${sheet.name}`,
    at: cellsOn(sheet.name, cells.map((c) => c.at)),
    seen: `${many ? "they hold numbers" : "it holds a number"} of ${lengths(digits)} digits, and Excel keeps ${KEPT} of a number: the last ${past === 1 ? "reads" : `${past} read`} 0 there`,
    fix: `Write ${many ? "them" : "it"} as text (openpyxl: a string), from where ${many ? "they" : "it"} came from`,
    rank: 0,
  }];
}

/** The long numbers of each sheet, but those of a sheet that showed some so before, its owner's, and codes that are to be texts again. */
export function longNumbers(look: BookLook): Finding[] {
  const { was, now } = look;
  const codes = once(() => withoutZeros(look));
  return now.model.sheets.flatMap((sheet) => {
    const old = was?.model.sheets.find((s) => s.name === sheet.name) ?? null;
    const cut = cellsOf(sheet).filter((c) => isCut(digitsOf(c)));
    const all = inPowers(now.model, sheet);
    const some = all.length === 0 ? [] : all.filter((l) => !codes().has(l.cell));
    return [
      ...(old !== null && cellsOf(old).some((c) => isCut(digitsOf(c))) ? [] : cutFinding(sheet, cut)),
      ...(old !== null && was !== null && some.length > 0 && inPowers(was.model, old).length > 0 ? [] : [true, false].flatMap((isAny) => powersFinding(sheet, some.filter((l) => (l.width === null) === isAny)))),
    ];
  });
}
