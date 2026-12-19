// The cells an add_row or add_column op makes, each its text in a look copied whole: the cell's it is put beside, the
// cell's of the same table its `like` names (one a batch's earlier op deleted too), or, for a null there, the plain
// look, the cell beside's with no fill of its own, which the table's style then fills.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, TableOp } from "@agentic-office/types";
import type { DeckWork } from "../work.ts";
import { cellXml } from "./cells.ts";
import type * as G from "./grid.ts";
import type { CellLook } from "./look.ts";

type AddLine = Extract<TableOp, { op: "edit_table"; edit: "add_row" | "add_column" }>;

const notCell = (path: string, like: AnchorId): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path,
      problem: `{${like}} is no cell of this table`,
      expected: "a cell of the table the new cells go in, or null for the plain look",
      didYouMean: null,
    },
  ],
});

/**
 * The look a new cell takes: the one `like` names, of a cell of the grid now or as the batch read it, the plain look
 * for null, or the cell beside's for none.
 */
function lookOf(
  rows: readonly G.GridRow[],
  like: AnchorId | null | undefined,
  beside: G.GridCell | undefined,
  path: string,
): CellLook | null | RefusalReason {
  if (like === undefined) return beside?.look ?? null;
  if (like === null) return beside?.look == null ? null : { ...beside.look, tcPr: beside.look.bare };
  const cell = rows.flatMap((r) => r.cells).find((x) => x.anchor === like);
  return cell === undefined ? notCell(path, like) : cell.look;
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
    const look = lookOf(rows, op.like?.[k], beside[k], `ops[${at.index}].like[${k}]`);
    if (look !== null && "code" in look) return look;
    const spec = { text, look, right: false, sizePt: null };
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
