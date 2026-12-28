// A new row's shape: one text per cell of the row it copies, a header row only when every row above it is one and the
// row below it is too (inference: a new row between the header and the body is body), and a cell that a vertical
// merge passes through continues the merge and holds no text of its own.
import type { RefusalReason } from "@agentic-office/contracts";
import type { MarkSpan, NewBlock, RowHeight } from "@agentic-office/types";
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
  /** The cells of a row merged across columns (NewBlock.covered), in place of the copied row's, one per text. */
  readonly made?: readonly MadeCell[];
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

/** A new cell of a row merged across columns: the cell of the copied row at its first column, and its own of the row's. */
export interface MadeCell {
  readonly like: number;
  readonly column: number;
  readonly span: number;
}

/** The cells of a row whose `covered` columns go to the cell before each. */
function madeCells(like: GridRow, covered: readonly boolean[]): MadeCell[] {
  const out: MadeCell[] = [];
  covered.forEach((x, k) => {
    const last = out.at(-1);
    if (x && last !== undefined) out[out.length - 1] = { ...last, span: last.span + 1 };
    else {
      const at = like.cells.findIndex((s) => s.column <= k + 1 && k + 1 < s.column + s.span);
      out.push({ like: at, column: k + 1, span: 1 });
    }
  });
  return out;
}

/** Whether a cell of the row `next` covers the same of the table's columns as one of a new row like `like`. */
const sameColumns = (
  next: GridRow,
  s: { readonly column: number; readonly span: number },
  like: GridRow,
  cell: { readonly column: number; readonly span: number },
): boolean => next.skipped + s.column === like.skipped + cell.column && s.span === cell.span;

/**
 * Each new cell's place in a vertical merge: the one `asked` for it (NewBlock.merges), else it goes on with the one the
 * row below it goes on with.
 */
function mergesOf(
  next: GridRow | undefined,
  like: GridRow,
  cells: readonly { readonly column: number; readonly span: number }[],
  texts: readonly string[],
  asked: readonly Merge[],
  path: string,
): Found<Merge[]> {
  const merges: Merge[] = [];
  for (const [k, cell] of cells.entries()) {
    const under = next?.cells.find((s) => sameColumns(next, s, like, cell));
    if (asked[k] === "restart") {
      merges.push("restart");
      continue;
    }
    const continues = asked[k] === "continue" || under?.w.vmerge === "continue";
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
  return found(merges);
}

/** The cells of a new row merged across columns, each text one of the table's columns', or why it cannot be. */
function acrossShape(
  like: GridRow,
  next: GridRow | undefined,
  given: readonly string[],
  covered: readonly boolean[],
  asked: readonly Merge[],
  path: string,
): Found<Pick<PlannedRow, "texts" | "gone" | "merges" | "made">> {
  const last = like.cells.at(-1);
  const width = last === undefined ? 0 : last.column + last.span - 1;
  const wrong = (problem: string, expected: string): RefusalReason =>
    issue(`${path}.covered`, problem, expected);
  if (given.length !== width || covered.length !== width)
    return refuse(wrong(`${given.length} texts`, `${width}, one per column of {${like.anchor ?? ""}}`));
  if (like.cells.some((s) => s.w.mark?.kind === "del"))
    return refuse(wrong("a row a pending change takes a cell from", "that change decided first"));
  if (covered[0] === true || covered.some((x, k) => x && (given[k] ?? "") !== ""))
    return refuse(wrong("a covered cell with words or none before it", "an empty cell after another"));
  const made = madeCells(like, covered);
  const texts = given.filter((_, k) => covered[k] !== true);
  const merges = mergesOf(next, like, made, texts, asked.filter((_, k) => covered[k] !== true), path);
  if (!merges.ok) return merges;
  const cut = next?.cells.some(
    (s) => s.w.vmerge === "continue" && !made.some((m) => sameColumns(next, s, like, m)),
  );
  if (cut === true) return refuse(wrong("a cell merged down the column it covers", "cells of this row alone"));
  return found({ texts, gone: texts.map(() => false), merges: merges.value, made });
}

export function rowShapes(
  t: TableTarget,
  at: GridRow,
  where: "before" | "after",
  like: GridRow,
  given: readonly string[],
  path: string,
  { body, covered, merges: asked = [] }: Pick<NewBlock, "body" | "covered" | "merges"> = {},
): Found<PlannedRow> {
  const { above, below } = sides(t, at, where);
  const shownAbove = above.filter((r) => r.anchor !== null);
  const shownBelow = below.find((r) => r.anchor !== null);
  const header =
    body !== true &&
    (shownAbove.length === 0
      ? shownBelow?.w.header === true
      : shownAbove.every((r) => r.w.header) && (shownBelow === undefined || shownBelow.w.header));
  const rest = { like, header, ...(body === true ? { body } : {}) };
  if (covered !== undefined) {
    const across = acrossShape(like, below[0], given, covered, asked, path);
    return across.ok ? found({ ...across.value, ...rest }) : across;
  }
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
  const merges = mergesOf(below[0], like, like.cells, texts, spread(gone, asked, null), path);
  return merges.ok ? found({ texts, gone, merges: merges.value, ...rest }) : merges;
}
