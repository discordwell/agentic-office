// A new row's shape: one text per cell of the row it copies, a header row only when every row above it is one and the
// row below it is too (inference: a new row between the header and the body is body), and a cell that a vertical
// merge passes through continues the merge and holds no text of its own.
import type { RefusalReason } from "@agentic-office/contracts";
import type { MarkSpan, RowHeight } from "@agentic-office/types";
import type { GridRow, TableTarget } from "./table-grid.ts";
import { found, refuse, type Found } from "./targets.ts";

export type Merge = "restart" | "continue" | null;
export interface PlannedRow {
  /** One per cell of the copied row, "" for one whose column a pending change deletes. */
  readonly texts: readonly string[];
  /** Whether each cell is one of those: the new cell goes with its column. */
  readonly gone: readonly boolean[];
  /** The row whose properties and cells the new row copies. */
  readonly like: GridRow;
  readonly header: boolean;
  readonly merges: readonly Merge[];
  /** Each text's marked spans, as NewBlock.cellMarks gives them. */
  readonly marks?: readonly (readonly MarkSpan[])[];
  /** Each cell's fill, as NewBlock.fills gives them. */
  readonly fills?: readonly (string | null)[];
  /** The row whose cell in its place gives each cell's words their look, as NewBlock.cellsLike asks; null: `like`'s. */
  readonly cellsLike?: readonly (GridRow | "plain" | null)[];
  /** Its cells kept with the row after it, as NewBlock.kept asks. */
  readonly keep?: true;
  /** Its height, as NewBlock.heights gives it; absent: the copied row's. */
  readonly height?: RowHeight | null;
  /** A body row of the header row it copies, as NewBlock.body asks: no header, whatever is beside it. */
  readonly body?: true;
}

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** The rows on either side of the place a new row goes, in document order. */
function sides(
  t: TableTarget,
  at: GridRow,
  where: "before" | "after",
): { readonly above: readonly GridRow[]; readonly below: readonly GridRow[] } {
  const i = t.grid.rows.indexOf(at);
  const cut = where === "after" ? i + 1 : i;
  return { above: t.grid.rows.slice(0, cut), below: t.grid.rows.slice(cut) };
}

/** `xs`, one per cell a new row shows, as one per cell of the row it copies: `none` where its column is going. */
export function spread<T>(gone: PlannedRow["gone"], xs: readonly T[], none: T): T[] {
  let k = 0;
  return gone.map((g) => (g ? none : (xs[k++] ?? none)));
}

export function rowShapes(
  t: TableTarget,
  at: GridRow,
  where: "before" | "after",
  like: GridRow,
  given: readonly string[],
  path: string,
  body = false,
): Found<PlannedRow> {
  const gone = like.cells.map((s) => s.w.mark?.kind === "del");
  const shown = gone.filter((g) => !g).length;
  if (given.length !== shown)
    return refuse(
      issue(
        `${path}.cells`,
        `${given.length} texts`,
        `${shown}, one per cell of {${like.anchor ?? at.anchor ?? ""}}`,
      ),
    );
  const texts = spread(gone, given, "");
  const { above, below } = sides(t, at, where);
  const shownAbove = above.filter((r) => r.anchor !== null);
  const shownBelow = below.find((r) => r.anchor !== null);
  const header =
    !body &&
    (shownAbove.length === 0
      ? shownBelow?.w.header === true
      : shownAbove.every((r) => r.w.header) && (shownBelow === undefined || shownBelow.w.header));
  const next = below[0];
  const merges: Merge[] = [];
  for (const [k, slot] of like.cells.entries()) {
    const under = next?.cells.find((s) => s.column === slot.column && s.span === slot.span);
    const continues = under?.w.vmerge === "continue";
    if (continues && (texts[k] ?? "") !== "")
      return refuse(
        issue(
          `${path}.cells[${k}]`,
          "this cell continues the vertical merge of the cell above it, which holds the merged cell's text",
          '""',
        ),
      );
    merges.push(continues ? "continue" : null);
  }
  return found({ texts, gone, like, header, merges, ...(body ? { body } : {}) });
}
