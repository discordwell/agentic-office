// The cells an add_row or add_column op makes, each its text in a look copied whole, at the size that look states (on
// its runs and its end mark, as PowerPoint writes a table's cells, so an empty one keeps it): the cell's it is put
// beside, the cell's its `like` names, of the same table (one a batch's earlier op deleted too) or of another table of
// the deck (a row moved here keeps its cells' looks), or, for a null there, the plain look, the cell beside's with no
// fill and no words' colour of its own, which the table's style then gives.
import type { Mark, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, TableOp } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { A, R } from "../../pml/xml.ts";
import { attrOf } from "../el.ts";
import { givenAt } from "../marks.ts";
import { unitAt } from "../units.ts";
import type { DeckWork } from "../work.ts";
import { cellXml } from "./cells.ts";
import type * as G from "./grid.ts";
import { cellLookAt, plainLook, type CellLook } from "./look.ts";

type AddLine = Extract<TableOp, { op: "edit_table"; edit: "add_row" | "add_column" }>;

const notCell = (path: string, like: AnchorId, why: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path,
      problem: `{${like}} ${why}`,
      expected: "a cell of a table of this deck, or null for the plain look",
      didYouMean: null,
    },
  ],
});

/**
 * The look of a cell of another table of the deck, written in the DrawingML prefix `a` (with its colon) as the new
 * cell is; a look that names a part by relationship stays with its own slide.
 */
function lookElsewhere(w: DeckWork, like: AnchorId, a: string, path: string): CellLook | RefusalReason {
  const found = unitAt(w.bound, like);
  if (!found.ok || found.value.kind !== "cell") return notCell(path, like, "is no table cell");
  const u = found.value;
  const [r, c] = u.body.cell ?? [0, 0];
  const cell = u.piece.table?.rows[r]?.cells[c];
  const t = w.plan.tokens(u.slide.part);
  if (cell === undefined) return notCell(path, like, "is no table cell");
  const look = cellLookAt(t, cell);
  const rel = prefixFor(t, R);
  const linked =
    rel !== null && [look.tcPr, look.bodyPr, look.lstStyle].some((x) => x?.includes(` ${rel}:`) === true);
  if (`${prefixFor(t, A) ?? ""}:` !== a || linked)
    return notCell(path, like, "has a look written for its own slide alone, such as a picture fill");
  return look;
}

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
  if (like === null) return beside?.look == null ? null : plainLook(beside.look);
  const cell = rows.flatMap((r) => r.cells).find((x) => x.anchor === like);
  return cell === undefined ? lookElsewhere(w, like, at.a, at.path) : cell.look;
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
  at: { readonly index: number; readonly id: OpId; readonly read: readonly G.GridRow[] },
): G.GridCell[] | RefusalReason {
  const field = op.edit === "add_row" ? "addRow" : "addColumn";
  const out: G.GridCell[] = [];
  const rows = [...g.rows, ...at.read];
  for (const [k, text] of op.cells.entries()) {
    const look = lookOf(w, rows, op.like?.[k], beside[k], { a, path: `ops[${at.index}].like[${k}]` });
    if (look !== null && "code" in look) return look;
    // Its words with no mark keep the copied cell's unprinted marks only, not a lead-in's bold its line prints.
    const named = op.like?.[k];
    const given = givenOf(w, typeof named === "string" ? named : (beside[k]?.anchor ?? null));
    const spec = { text, look, right: false, sizePt: sizeOf(look), given };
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
