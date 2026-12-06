// A find hit as a result prints it: the cell, its region, its row's label and its column's header, and its whole row,
// the match marked «» in the row line for X-A, and the hit's cell marked by X-B's renderer, so a write needs no read.
import type { FindHit, FindOutput, RowLine, ShownCell } from "@agentic-office/contracts";
import { regionKey } from "@agentic-office/contracts/sheet-view";
import { columnLetters, formatA1, quoteSheet } from "@agentic-office/types";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../sml/model.ts";
import { departureFlag } from "./columns.ts";
import { isFilled, textOf } from "./grid.ts";
import { regionsOf } from "./regions.ts";
import { shownCell, shownText } from "./shown.ts";

/** Where a match lies in a cell's shown text, or the whole text. */
export interface Mark {
  readonly from: number;
  readonly to: number;
}

const mark = (text: string, m: Mark | null): string =>
  m === null ? text : `${text.slice(0, m.from)}«${text.slice(m.from, m.to)}»${text.slice(m.to)}`;

export function regionAt(
  sheet: SheetModel,
  model: WorkbookModel,
  row: number,
  col: number,
): Region | undefined {
  return regionsOf(sheet, model).find(
    (r) =>
      row >= r.range.top && row <= r.range.bottom && col >= r.range.left && col <= r.range.right,
  );
}

/** The row's label: its key column's text, its label columns joined, or its first text. */
export function rowLabel(
  sheet: SheetModel,
  region: Region | undefined,
  row: number,
): string | null {
  const cols = region?.labelColumns ?? [];
  const texts = cols
    .map((c) => textOf(sheet.cells.get(row, c)))
    .filter((t): t is string => t !== null);
  if (texts.length > 0) return texts.join(" · ");
  for (const c of sheet.cells.row(row)) {
    const t = textOf(c);
    if (t !== null) return t;
  }
  return null;
}

function rowCells(sheet: SheetModel, region: Region | undefined, row: number): CellModel[] {
  const all = sheet.cells.row(row).filter(isFilled);
  return region === undefined
    ? all
    : all.filter((c) => c.at.col >= region.range.left && c.at.col <= region.range.right);
}

/** The hit's whole row as X-A prints it, the matched cell marked and each departing cell flagged. */
function rowLine(
  model: WorkbookModel,
  sheet: SheetModel,
  region: Region | undefined,
  row: number,
  hit: CellModel | null,
  m: Mark | null,
): RowLine {
  const cells = rowCells(sheet, region, row).map((c) => {
    const p = region?.columns.find((x) => x.col === c.at.col);
    const d = p?.departures.find((x) => x.at.row === row && x.at.col === c.at.col);
    const text = shownText(c, model).shown;
    const shown = c === hit ? (m === null ? `«${text}»` : mark(text, m)) : text;
    return {
      col: columnLetters(c.at.col),
      shown,
      flag: d === undefined || p === undefined ? null : departureFlag(d, p),
    };
  });
  return { row, cells, hidden: sheet.rows.get(row)?.hidden === true };
}

/** The hit's row as X-B prints it; the renderer marks the hit's cell, once it has quoted a text. */
function plainRow(
  model: WorkbookModel,
  sheet: SheetModel,
  region: Region | undefined,
  row: number,
): ShownCell[] {
  return rowCells(sheet, region, row).map((c) =>
    shownCell(c, { model, sheet, untrusted: new Set() }),
  );
}

export function cellHit(
  model: WorkbookModel,
  sheet: SheetModel,
  c: CellModel,
  m: Mark | null,
): FindHit {
  const region = regionAt(sheet, model, c.at.row, c.at.col);
  return {
    at: formatA1({ top: c.at.row, left: c.at.col, bottom: c.at.row, right: c.at.col }, sheet.name),
    sheet: sheet.name,
    region: region === undefined ? null : formatA1(region.range, null),
    label: rowLabel(sheet, region, c.at.row),
    header: region?.columns.find((p) => p.col === c.at.col)?.header ?? null,
    row: rowLine(model, sheet, region, c.at.row, c, m),
    cells: plainRow(model, sheet, region, c.at.row),
  };
}

/** A whole row a dependents query names: printed as a hit with its label, so a delete takes it as expect. */
export function lineHit(model: WorkbookModel, sheet: SheetModel, row: number): FindHit {
  const first = sheet.cells.row(row).find(isFilled);
  const region = first === undefined ? undefined : regionAt(sheet, model, row, first.at.col);
  return {
    at: `${quoteSheet(sheet.name)}!${row}:${row}`,
    sheet: sheet.name,
    region: region === undefined ? null : formatA1(region.range, null),
    label: rowLabel(sheet, region, row),
    header: null,
    row: rowLine(model, sheet, region, row, null, null),
    cells: plainRow(model, sheet, region, row),
  };
}

/** A whole column a dependents query names: printed as a hit with its header, so a delete takes it as expect. */
export function columnHit(model: WorkbookModel, sheet: SheetModel, col: number): FindHit {
  const regions = regionsOf(sheet, model).filter(
    (r) => r.source !== "form" && col >= r.range.left && col <= r.range.right,
  );
  const region =
    regions.find((r) => r.columns.some((p) => p.col === col && p.header !== null)) ?? regions[0];
  const letters = columnLetters(col);
  return {
    at: `${quoteSheet(sheet.name)}!${letters}:${letters}`,
    sheet: sheet.name,
    region: region === undefined ? null : formatA1(region.range, null),
    label: null,
    header: region?.columns.find((p) => p.col === col)?.header ?? null,
    row: { row: region?.headerRow ?? 1, cells: [], hidden: false },
    cells: [],
  };
}

/** "A "Fund" · B "Line" · C "FY26 actual" input · E "Change" =D5-C5": a region's columns, once per result. */
export function columnFormulaLine(
  sheet: SheetModel,
  region: Region,
): FindOutput["columnFormulas"][number] {
  const line = region.columns
    .map((p) => {
      const name =
        p.header === null ? columnLetters(p.col) : `${columnLetters(p.col)} "${p.header}"`;
      if (p.group !== null) return `${name} ${p.group.firstFormula}`;
      return p.role === "input" ? `${name} input` : name;
    })
    .join(" · ");
  return { region: regionKey(sheet.name, formatA1(region.range, null)), line };
}
