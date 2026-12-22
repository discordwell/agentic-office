// The words of a table's cells that are hard to read on a fill of the cell's own, as a row shaded in a dark colour under
// the table's dark words: by a row where every cell of it with words is so and the same colour mends them, else by a
// cell. A cell with no fill of its own stands on its table's style, whose colours are not read here.
import type { PieceView } from "@agentic-office/contracts";
import { cellFill } from "@agentic-office/service/ao/deck";
import { contrast } from "@agentic-office/service/core/checks";
import { drawColor, type ColorContext, type DeckModel, type PieceModel } from "@agentic-office/service/core/pml";
import { showing } from "./behind.ts";
import type { SlideFit } from "./drawn.ts";
import { inksOf, LEAST, type Faint } from "./faint.ts";

type Cell = Omit<Faint, "cells" | "flag"> & { readonly entry: string; readonly slot: string | null };

/** The cells of slide `slide`'s tables whose words are hard to read on their own fill. */
export function faintCells(
  deck: DeckModel,
  slide: number,
  sf: SlideFit,
  colors: ColorContext,
  xml: (part: string) => string,
  viewOf: (m: PieceModel) => PieceView | undefined,
): Faint[] {
  return sf.all.flatMap(([p, path]) => {
    const [v, table] = [viewOf(p), p.table];
    if (v === undefined || table === null) return [];
    return table.rows.flatMap((row, r) => {
      const worded = row.cells.flatMap((cell, c) => {
        const inks = inksOf(deck, sf, { piece: path, cell: [r, c] }, cell.text);
        return inks.length === 0 || cell.hMerge || cell.vMerge ? [] : [{ cell, c, inks }];
      });
      const faint = worded.flatMap(({ cell, c, inks }): Cell[] => {
        const fill = cellFill(xml(cell.src.part).slice(cell.src.from, cell.src.to));
        const anchor = v.table?.[r]?.[c]?.anchor;
        if (fill === null || fill === "none" || anchor === undefined) return [];
        const { rgb } = drawColor(fill, colors);
        const ink = inks.find((x) => contrast(x.rgb, rgb) < LEAST[x.size]);
        if (ink === undefined) return [];
        const best = showing(rgb, colors);
        const slot = best.ratio >= LEAST[ink.size] ? best.slot : null;
        const look = `table cells ${ink.rgb} on ${rgb}`;
        return [{ anchor: v.anchor, slide, look, ratio: contrast(ink.rgb, rgb), size: ink.size, entry: `{${anchor}}`, slot }];
      });
      return byRow(r, faint, worded.length);
    });
  });
}

/** Row `r`'s faint cells as one, where they are all of its `worded` cells in one look, else each alone. */
function byRow(r: number, faint: readonly Cell[], worded: number): Faint[] {
  const [first] = faint;
  if (first === undefined) return [];
  const one = faint.length === worded && faint.every((x) => x.look === first.look && x.size === first.size);
  const each = faint.map((x) => x.entry);
  const said = one ? [{ ...first, entry: `row ${r + 1}`, each }] : faint.map((x) => ({ ...x, each: [x.entry] }));
  return said.map(({ entry, slot, each: cells, ...f }) => ({
    ...f,
    flag: null,
    ...(slot === null ? {} : { cells: { entry, each: cells, slot } }),
  }));
}
