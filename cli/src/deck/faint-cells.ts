// The words of a table's cells that are hard to read on what they are drawn on, as a row shaded in a dark colour under the
// table's dark words: the cell's own fill, else the one its table's style gives it, else what the slide draws behind the
// table. By a row where every cell of it with words is so and the same colour mends them, else by a cell. A gradient, a
// picture and a style the file does not hold are judged on nothing.
import type { PieceView } from "@agentic-office/contracts";
import { contrast } from "@agentic-office/service/core/checks";
import { bandsOf, drawnFill, type ColorContext, type DeckModel, type PieceModel } from "@agentic-office/service/core/pml";
import { paintIn, showing, type BehindCtx } from "./behind.ts";
import type { SlideFit } from "./drawn.ts";
import { inksOf, LEAST, type Faint } from "./faint.ts";

type Table = NonNullable<PieceModel["table"]>;
type Cell = Omit<Faint, "cells" | "flag"> & { readonly entry: string; readonly slot: string | null; readonly bare: boolean };

interface FaintCell {
  readonly row: number;
  readonly col: number;
  readonly ink: ReturnType<typeof inksOf>[number];
  /** What the cell's words are on, and whether that is no fill of the cell's or its table's, but the slide's drawing. */
  readonly on: string;
  readonly bare: boolean;
}

/** A row or column its table sets apart in a style the file does not hold, whose words' colour is not known here. */
const unknownInk = (deck: DeckModel, t: Table, r: number, c: number): boolean =>
  t.style !== null &&
  !deck.tableStyles.styles.has(t.style.toUpperCase()) &&
  bandsOf(t, r, c).some((b) => b !== "wholeTbl" && !b.startsWith("band"));

/** The cells with words of the table at `at` of a slide's pieces, by row, and those whose words are hard to read. */
export function cellsIn(
  c: BehindCtx,
  sf: SlideFit,
  colors: ColorContext,
  at: number,
): { readonly worded: readonly number[]; readonly faint: readonly FaintCell[] } {
  const [p, path] = sf.all[at] ?? [];
  const table = p?.table ?? null;
  if (path === undefined || table === null) return { worded: [], faint: [] };
  const faint: FaintCell[] = [];
  const paint = paintIn(c, sf, colors);
  const boxes = new Map(sf.fit.bodies.flatMap((b) => (b.cell !== undefined && b.path.join() === path.join() ? [[b.cell.join(), b.box] as const] : [])));
  const worded = table.rows.map((row, r) => {
    let n = 0;
    row.cells.forEach((cell, col) => {
      const box = boxes.get(`${r},${col}`);
      if (box === undefined || inksOf(c.deck, sf, { piece: path, cell: [r, col] }, cell.text).length === 0) return;
      n++;
      const fill = drawnFill(c.deck, table, r, col);
      if (fill === null || (typeof fill === "string" && fill !== "none")) return;
      const { rgb: on, from } = paint(at, box, fill === "none" ? null : fill);
      if (on === null || from !== null) return;
      const unknown = unknownInk(c.deck, table, r, col);
      const ink = inksOf(c.deck, sf, { piece: path, cell: [r, col] }, cell.text, on).find(
        (x) => contrast(x.rgb, on) < LEAST[x.size] && (x.set || !unknown),
      );
      if (ink !== undefined) faint.push({ row: r, col, ink, on, bare: fill === "none" });
    });
    return n;
  });
  return { worded, faint };
}

/** The cells of slide `slide`'s tables whose words are hard to read on what they are drawn on. */
export function faintCells(
  c: BehindCtx,
  slide: number,
  sf: SlideFit,
  colors: ColorContext,
  viewOf: (m: PieceModel) => PieceView | undefined,
): Faint[] {
  return sf.all.flatMap(([p], at) => {
    const v = viewOf(p);
    if (v === undefined || p.table === null) return [];
    const { worded, faint } = cellsIn(c, sf, colors, at);
    return worded.flatMap((n, r) => {
      const cells = faint.flatMap(({ row, col, ink, on, bare }): Cell[] => {
        const anchor = v.table?.[r]?.[col]?.anchor;
        if (row !== r || anchor === undefined) return [];
        const best = showing(on, colors);
        const slot = best.ratio >= LEAST[ink.size] ? best.slot : null;
        const look = `table cells ${ink.rgb} on ${on}`;
        return [{ anchor: v.anchor, slide, look, ratio: contrast(ink.rgb, on), size: ink.size, entry: `{${anchor}}`, slot, bare }];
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
  return said.map(({ entry, slot, bare, each: cells, ...f }) => ({
    ...f,
    flag: null,
    ...(slot === null ? {} : { cells: { entry, each: cells, slot, bare } }),
  }));
}
