// The cells an add_row or add_column op makes, each its text in a look copied whole, at the size that look states (on
// its runs and its end mark, as PowerPoint writes a table's cells, so an empty one keeps it): the cell's it is put
// beside, the cell's its `like` names, of the same table (one a batch's earlier op deleted too) or of another table of
// the deck (a row moved here keeps its cells' looks), or, for a null there, the plain look, the cell beside's with no
// fill and no words' colour of its own, which the table's style then gives. Its `colorsLike` names a cell of the deck
// whose fill and words' colour alone it takes in place of that look's (cell-colours.ts), and its `fills` and `colors` give
// each its own over both.
import type { Mark, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, TableOp } from "@agentic-office/types";
import { attrOf } from "../el.ts";
import { givenAt } from "../marks.ts";
import { unitAt } from "../units.ts";
import type { DeckWork } from "../work.ts";
import { cellXml } from "./cells.ts";
import type * as G from "./grid.ts";
import { coloursOf, lookElsewhere, lookIn, painted, PLAIN } from "./cell-colours.ts";
import type { CellLook } from "./look.ts";

type AddLine = Extract<TableOp, { op: "edit_table"; edit: "add_row" | "add_column" }>;

/**
 * The look a new cell takes: the one `like` names, of a cell of the grid now or as the batch read it, or of another
 * table of the deck; the plain look for null, or the cell beside's for none.
 */
function lookOf(
  w: DeckWork,
  rows: readonly G.GridRow[],
  like: AnchorId | null | undefined,
  beside: G.GridCell | undefined,
  at: { readonly a: string; readonly path: string },
): CellLook | null | RefusalReason {
  if (like === undefined) return beside?.look ?? null;
  if (like === null) return beside?.look == null ? null : lookIn(beside.look, PLAIN, at.a);
  const cell = rows.flatMap((r) => r.cells).find((x) => x.anchor === like);
  return cell === undefined ? lookElsewhere(w, like, at.a, at.path) : cell.look;
}

/** The look in the colours of the cell `like` names, or as it is for none. */
function inColours(
  w: DeckWork,
  look: CellLook | null,
  like: AnchorId | null | undefined,
  at: { readonly a: string; readonly path: string },
): CellLook | null | RefusalReason {
  if (like == null || look === null) return look;
  const from = lookElsewhere(w, like, at.a, at.path);
  return "code" in from ? from : lookIn(look, coloursOf(from), at.a);
}

/** The look in the fill and words' colour the op gives the new cell itself, `k`; as it is where it gives none. */
function inOwn(look: CellLook | null, op: AddLine, k: number, a: string): CellLook | null {
  const [fill, ink] = [op.fills?.[k] ?? null, op.colors?.[k] ?? null];
  if (fill === null && ink === null) return look;
  const on = look ?? { para: null, bodyPr: null, lstStyle: null, tcPr: null, props: null };
  const had = coloursOf(on);
  return lookIn(on, { fill: fill === null ? had.fill : painted(a, fill), ink: ink === null ? had.ink : painted(a, ink) }, a);
}

/** The marks the line of the cell `anchor` names leaves unprinted; null for no cell of the deck. */
function givenOf(w: DeckWork, anchor: AnchorId | null): readonly Mark[] | null {
  const u = anchor === null ? null : unitAt(w.bound, anchor);
  return u?.ok === true && u.value.kind === "cell" ? givenAt(w, u.value.body, 0) : null;
}

/**
 * The text size a cell's look states, in points: its paragraph's end mark's, else its first run's; null for none. A new
 * cell takes it on its runs and its end mark, so words a later save types into an empty one take it too.
 */
function sizeOf(look: CellLook | null): number | null {
  const p = look?.para;
  if (p == null) return null;
  const run = p.items.find((x) => x.kind === "run");
  const sz =
    (p.end === null ? undefined : attrOf(p.end, "sz")) ??
    (run?.kind === "run" && run.rPr !== null ? attrOf(run.rPr, "sz") : undefined);
  return sz === undefined ? null : Number(sz) / 100;
}

/**
 * The new cells of op `index` (`id`) in the grid `g`, whose rows the batch read as `read`, the k-th put beside
 * `beside[k]`, in DrawingML prefix `a`.
 */
export function newCells(
  w: DeckWork,
  g: G.Grid,
  a: string,
  op: AddLine,
  beside: readonly (G.GridCell | undefined)[],
  at: { readonly index: number; readonly id: OpId; readonly part: PartName; readonly read: readonly G.GridRow[] },
): G.GridCell[] | RefusalReason {
  const field = op.edit === "add_row" ? "addRow" : "addColumn";
  const out: G.GridCell[] = [];
  const rows = [...g.rows, ...at.read];
  for (const [k, text] of op.cells.entries()) {
    const base = lookOf(w, rows, op.like?.[k], beside[k], { a, path: `ops[${at.index}].like[${k}]` });
    if (base !== null && "code" in base) return base;
    const like = inColours(w, base, op.colorsLike?.[k], { a, path: `ops[${at.index}].colorsLike[${k}]` });
    if (like !== null && "code" in like) return like;
    const look = inOwn(like, op, k, a);
    // Its words with no mark keep the copied cell's unprinted marks only, not a lead-in's bold its line prints.
    const named = op.like?.[k];
    const given = givenOf(w, typeof named === "string" ? named : (beside[k]?.anchor ?? null));
    const spec = { text, part: at.part, look, right: false, sizePt: sizeOf(look), given };
    const x = cellXml(w, a, spec, at.index, `ops[${at.index}].${field}[${k}]`);
    if ("code" in x) return x;
    out.push({
      xml: x.xml,
      text: x.text,
      origin: null,
      anchor: w.mint(at.id),
      look,
      gridSpan: 1,
      rowSpan: 1,
      hMerge: false,
      vMerge: false,
    });
  }
  return out;
}
