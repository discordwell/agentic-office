// What a workbook's drawing lacks of the text its cells hold, cell by cell, and the faces they are set in. Judged: the
// cells that print, those of a sheet's print area, or all of them, in a row and column that shows, with a text as its
// number format shows it.
import { shownText } from "../core/regions/shown.ts";
import type { SheetModel, WorkbookModel } from "../core/sml/index.ts";
import type { FaceText } from "./fonts.ts";
import { lackingWords, shownOn, type Lacking } from "./held.ts";
import type { ReadPage } from "./pages-read.ts";
import { cellName, printedCells } from "./sheet-cells.ts";

/** One sheet that prints and its pages in the drawing. */
export interface SheetDrawn {
  readonly sheet: SheetModel;
  readonly pages: readonly ReadPage[];
}

/** What the cells that print show, each with its style's face; no text with fonts of its own inside. */
export const sheetFaces = (model: WorkbookModel, drawn: readonly SheetDrawn[]): FaceText[] =>
  drawn.flatMap(({ sheet }) =>
    printedCells(model, sheet).flatMap((c) =>
      c.rich ? [] : [{ face: model.styles.classOf(c.xf)?.font.name ?? "", text: shownText(c, model).shown }],
    ),
  );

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
