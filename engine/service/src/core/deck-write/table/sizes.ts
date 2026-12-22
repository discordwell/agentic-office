// A table's text at a new size, each row then free to be as tall as its text: every cell's at one, or, where the op
// keeps several apart, each run, break and end mark by the size it is drawn at, so a header stays larger than its rows.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AskedSize } from "../../pieces/text-sizes.ts";
import { sizedRuns } from "../../pieces/text-sizes.ts";
import { levelSize, type PieceModel, type SlideModel } from "../../pml/index.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { askedSize } from "../asked-size.ts";
import type { DeckWork } from "../work.ts";
import type { Grid, GridCell } from "./grid.ts";
import { cellAtSize, declarationsAt } from "./text-size.ts";

/** The size a cell's text takes: that which states a size, or that which takes its cell's (null). */
export type CellSizes = (cell: GridCell) => (stated: number | null) => number;

interface Table {
  readonly slide: SlideModel;
  readonly piece: PieceModel;
  readonly path: readonly number[];
}

interface SizeOp {
  readonly sizePt: number;
  readonly upTo?: AskedSize["upTo"] | undefined;
}

/** What the text of a table's cells takes of the size an op asks, or why it writes nothing. */
export function cellSizes(w: DeckWork, u: Table, op: SizeOp, index: number): CellSizes | RefusalReason {
  const { deck } = w.state;
  const at = (r: number, c: number) => ({ piece: u.path, cell: [r, c] as const });
  const runs = (u.piece.table?.rows ?? []).flatMap((row, r) =>
    row.cells.flatMap((c, k) => (c.hMerge || c.vMerge ? [] : sizedRuns(deck, u.slide, at(r, k), c.text))),
  );
  const asked = askedSize(runs, { pt: op.sizePt, upTo: op.upTo }, index, true);
  if ("code" in asked) return asked;
  const { becomes } = asked;
  if (becomes === null) return () => () => op.sizePt;
  return ({ origin }) => {
    const own = origin === null ? null : levelSize(deck, u.slide, at(...origin), 1);
    return (stated) => becomes(stated ?? own ?? op.sizePt);
  };
}

/** Every cell of the grid at its new text size. */
export function sizeText(grid: Grid, of: Table & { readonly t: XmlTokens; readonly a: string }, sizes: CellSizes): void {
  const declared = declarationsAt(of.t, of.piece.src.token);
  grid.rows = grid.rows.map((row) => ({
    ...row,
    h: 0,
    cells: row.cells.map((c) => ({ ...c, xml: cellAtSize(c.xml, of.a, declared, sizes(c)) })),
  }));
}
