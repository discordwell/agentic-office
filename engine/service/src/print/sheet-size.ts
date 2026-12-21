// How large a sheet's words come out, read from its drawing: the points most of them have, and the percent of their own
// size that is, which is the scale the sheet prints at.
import type { WorkbookModel } from "../core/sml/index.ts";
import { shownText } from "../core/regions/shown.ts";
import { printedCells } from "./sheet-cells.ts";
import type { SheetDrawn } from "./sheet-words.ts";

export interface DrawnSize {
  readonly percent: number;
  readonly pt: number;
}

const middle = (xs: readonly number[]): number | undefined =>
  [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)];

/** The size of a sheet's words; null when none of its cells' texts is found in the drawing. */
export function drawnSize(model: WorkbookModel, { sheet, pages }: SheetDrawn): DrawnSize | null {
  const sizes = new Map<string, number>();
  for (const c of printedCells(model, sheet)) {
    const text = shownText(c, model).shown.replace(/\s+/gu, "");
    if (text !== "") sizes.set(text, model.styles.classOf(c.xf)?.font.size ?? 11);
  }
  const found = pages.flatMap((p) =>
    p.pieces.flatMap(({ text, pt }) => {
      const own = sizes.get(text.replace(/\s+/gu, ""));
      return own === undefined ? [] : [{ pt, percent: (100 * pt) / own }];
    }),
  );
  const [pt, percent] = [middle(found.map((f) => f.pt)), middle(found.map((f) => f.percent))];
  return pt === undefined || percent === undefined ? null : { pt, percent };
}
