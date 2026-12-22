// The print set-up a careful person leaves on a sheet the tools fill from nothing: one page wide, landscape when
// its columns are wider than a portrait page's printable width, and its header row repeated atop every page when
// it runs to more than one page down. A sheet that held cells or a set-up of its own keeps it.
import type { PrintSetup } from "@agentic-office/types";
import { regionsOf } from "../regions/index.ts";
import { NO_PRINT, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { printEstimate } from "./estimate.ts";

/**
 * The paper a sheet that names none takes with its print set-up: the paper most of the book's other sheets name, so a
 * sheet added to an A4 book prints on A4. With none, none: Excel prints a sheet that names no paper on the printer's
 * own, A4 where A4 is used, where naming Letter would print it on Letter there.
 */
export function newPaper(model: WorkbookModel, sheet: SheetModel): number | null {
  const count = new Map<number, number>();
  for (const s of model.sheets)
    if (s.key !== sheet.key && s.paper.fixed)
      count.set(s.paper.size, (count.get(s.paper.size) ?? 0) + 1);
  return [...count].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

export function defaultPrint(model: WorkbookModel, sheet: SheetModel): PrintSetup {
  const size = sheet.print.page.paper ?? newPaper(model, sheet);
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
  const header =
    fitted.down > 1
      ? (regionsOf(sheet, model).find((r) => r.headerRow !== null)?.headerRow ?? null)
      : null;
  return {
    sheet: sheet.key,
    fitWidth: true,
    landscape,
    titleRows: header === null ? null : { first: header, last: header },
    page: { paper: size },
  };
}

/** A sheet that starts the turn with no cell and no print set-up of its own, or that the turn made. */
export const takesDefault = (was: SheetModel | undefined): boolean =>
  was === undefined ||
  (was.cells.count === 0 &&
    was.print.titleRows === null &&
    was.print.titleCols === null &&
    !was.print.fitWidth &&
    !was.print.landscape &&
    [was.print.page.wide, was.print.page.tall, was.print.page.scale, was.print.page.area].every((x) => x === null));
