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

interface FaintCell {
  readonly row: number;
  readonly col: number;
  readonly ink: ReturnType<typeof inksOf>[number];
  /** The cell's own fill. */
  readonly fill: string;
}

/** The cells with words of a table, and those of them whose words are hard to read on a fill of the cell's own. */
export function cellsIn(
  deck: DeckModel,
  sf: SlideFit,
  colors: ColorContext,
  xml: (part: string) => string,
  p: PieceModel,
  path: readonly number[],
): { readonly worded: readonly number[]; readonly faint: readonly FaintCell[] } {
  const faint: FaintCell[] = [];
  const worded = (p.table?.rows ?? []).map((row, r) => {
    let n = 0;
    row.cells.forEach((cell, c) => {
      const inks = inksOf(deck, sf, { piece: path, cell: [r, c] }, cell.text);
      if (inks.length === 0 || cell.hMerge || cell.vMerge) return;
      n++;
      const own = cellFill(xml(cell.src.part).slice(cell.src.from, cell.src.to));
      if (own === null || own === "none") return;
      const { rgb } = drawColor(own, colors);
      const ink = inks.find((x) => contrast(x.rgb, rgb) < LEAST[x.size]);
      if (ink !== undefined) faint.push({ row: r, col: c, ink, fill: rgb });
    });
    return n;
  });
  return { worded, faint };
}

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
    const v = viewOf(p);
    if (v === undefined || p.table === null) return [];
    const { worded, faint } = cellsIn(deck, sf, colors, xml, p, path);
    return worded.flatMap((n, r) => {
      const cells = faint.flatMap(({ row, col, ink, fill }): Cell[] => {
        const anchor = v.table?.[r]?.[col]?.anchor;
        if (row !== r || anchor === undefined) return [];
        const best = showing(fill, colors);
        const slot = best.ratio >= LEAST[ink.size] ? best.slot : null;
        const look = `table cells ${ink.rgb} on ${fill}`;
        return [{ anchor: v.anchor, slide, look, ratio: contrast(ink.rgb, fill), size: ink.size, entry: `{${anchor}}`, slot }];
      });
      return byRow(r, cells, n);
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
