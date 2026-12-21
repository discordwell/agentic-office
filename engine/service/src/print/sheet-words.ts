// What a workbook's drawing lacks of the text its cells hold, cell by cell. Judged: the cells that print, those of a
// sheet's print area, or all of them, in a row and column that shows, with a text as its number format shows it.
import { shownText } from "../core/regions/shown.ts";
import type { SheetModel, WorkbookModel } from "../core/sml/index.ts";
import { lackingWords, shownOn, type Lacking } from "./held.ts";
import type { ReadPage } from "./pages-read.ts";
import { cellName, printedCells } from "./sheet-cells.ts";

/** One sheet that prints and its pages in the drawing. */
export interface SheetDrawn {
  readonly sheet: SheetModel;
  readonly pages: readonly ReadPage[];
}

export function sheetLacks(model: WorkbookModel, drawn: readonly SheetDrawn[]): Lacking[] {
  return drawn.flatMap(({ sheet, pages }) => {
    const shown = shownOn(pages);
    return printedCells(model, sheet).flatMap((c): Lacking[] => {
      const kind = c.cached?.kind ?? c.input.kind;
      if (kind !== "text") return [];
      const words = lackingWords([shownText(c, model).shown], shown);
      return words.length === 0 ? [] : [{ where: `${cellName(c.at)} of "${sheet.name}"`, words }];
    });
  });
}
