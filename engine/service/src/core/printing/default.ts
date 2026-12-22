// The print set-up a careful person leaves on a sheet the tools fill from nothing: one page wide, landscape when
// its columns are wider than a portrait page's printable width, and its header row repeated atop every page when
// it runs to more than one page down, which a set-up asked for that names no rows takes too. A sheet that held cells or
// a set-up of its own keeps it.
import type { PrintSetup, SheetKey } from "@agentic-office/types";
import { regionsOf } from "../regions/index.ts";
import { NO_PRINT, type PrintFacts, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { printEstimate } from "./estimate.ts";
import { newPaper } from "./new-paper.ts";

/** The rows a sheet repeats atop its pages: the header it freezes, or all it freezes where none reads as one; else its first. */
export function headerRows(model: WorkbookModel, sheet: SheetModel): PrintFacts["titleRows"] {
  const heads = regionsOf(sheet, model).flatMap((r) => (r.headerRow === null ? [] : [r.headerRow]));
  const frozen = sheet.frozen?.rows ?? 0;
  const row = frozen === 0 ? heads[0] : heads.find((h) => h <= frozen);
  if (row !== undefined) return { first: row, last: row };
  return frozen === 0 ? null : { first: 1, last: frozen };
}

/** `fresh` tells the sheets the turn fills from nothing (new-paper.ts). */
export function defaultPrint(
  model: WorkbookModel,
  sheet: SheetModel,
  fresh: (sheet: SheetKey) => boolean = () => false,
): PrintSetup {
  const size = newPaper(model, sheet, fresh);
  const paper = size === null ? sheet.paper : { ...sheet.paper, size };
  const flat = {
    ...sheet,
    paper,
    print: { ...NO_PRINT, page: sheet.print.page },
  };
  const portrait = printEstimate(model, flat);
  const landscape = portrait.across.length > 1;
  const fitted = printEstimate(model, {
    ...flat,
    print: { ...flat.print, fitWidth: true, landscape },
  });
  return {
    sheet: sheet.key,
    fitWidth: true,
    landscape,
    titleRows: fitted.down > 1 ? headerRows(model, sheet) : null,
    page: { paper: size },
  };
}

/**
 * Whether a set-up someone asks for says how the sheet lies on its pages, which the default then leaves to them: a
 * paper, margins, a header or a footer alone do not.
 */
export const laysPages = (p: PrintSetup): boolean =>
  [p.titleRows, p.titleCols, p.fitWidth, p.landscape].some((x) => x !== undefined) ||
  [p.page?.wide, p.page?.tall, p.page?.scale, p.page?.area].some((x) => x !== undefined);

/** A sheet that starts the turn with no cell and no print set-up of its own, or that the turn made. */
export const takesDefault = (was: SheetModel | undefined): boolean =>
  was === undefined ||
  (was.cells.count === 0 &&
    was.print.titleRows === null &&
    was.print.titleCols === null &&
    !was.print.fitWidth &&
    !was.print.landscape &&
    [was.print.page.wide, was.print.page.tall, was.print.page.scale, was.print.page.area].every((x) => x === null));
