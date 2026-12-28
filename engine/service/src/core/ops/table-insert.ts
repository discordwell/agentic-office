// insert_blocks with `cells` or `rows`: rows at a row anchor, columns at a cell anchor, a new table at a paragraph
// anchor. Each is resolved against the draft the batch applies to and refused, typed, before any write.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, InsertBlocks, MarkSpan, NewBlock, OpId, PartName } from "@agentic-office/types";
import type { TableLook } from "../revisions/write/index.ts";
import { cellWidth, gridWidths, type WDoc } from "../wml/index.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";
import { anchorAtPath, placeBefore, type Place } from "./place.ts";
import { columnProblem, columnTexts, coveredProblem } from "./table-column.ts";
import { amongColumns, shownRows, tableTarget, type GridRow, type TableTarget } from "./table-grid.ts";
import { COLUMN_INSERT_LEAVES, pendingIn, ROW_COPY_LEAVES, shapesIn, spanOf } from "./table-guard.ts";
import type { Definition } from "../styles/define.ts";
import { lookOf } from "./table-look.ts";
import { lined } from "./table-lined.ts";
import { isMovedWhole, tableBlockProblem } from "./table-blocks.ts";
import { resolveRowMove, rowPlace, type RowMovePlan } from "./row-move.ts";
import { resolveTableMove, type TableMovePlan } from "./table-move.ts";
import { tableSpot, type TableSpot } from "./table-spot.ts";
import { fitsOnPage } from "./table-keep.ts";
import { textAt } from "./table-page.ts";
import { rowShapes, spread, type PlannedRow } from "./table-rows.ts";
import { columnNeeds } from "./column-needs.ts";
import { gridWithColumns } from "./table-widths.ts";
import { copiesOf, type FieldCopy } from "./field-copy.ts";

interface Base {
  readonly index: number;
  readonly op: OpId;
  readonly where: "before" | "after";
  readonly part: PartName;
  /** The markup of a copy of each field the new cells' texts name (NewBlock.fields, field-copy.ts). */
  readonly copies?: ReadonlyMap<string, FieldCopy>;
}
/** New rows beside a row, each shaped like that row or the row its `like` names. */
export interface RowsPlan extends Base {
  readonly k: "rows";
  readonly t: TableTarget;
  readonly rows: readonly PlannedRow[];
  readonly place: Place;
}
/** New columns beside a cell's grid columns: each one text per row from the top. */
export interface ColumnsPlan extends Base {
  readonly k: "columns";
  readonly t: TableTarget;
  /** The first grid column the new ones take, from 1: the columns at and after it move right. */
  readonly at: number;
  readonly columns: readonly (readonly string[])[];
  /** Each new column's texts' marked spans, by row from the top. */
  readonly marks?: readonly (readonly (readonly MarkSpan[])[] | undefined)[];
  /** Each new column's cells' fills and words' looks, as NewBlock.fills and cellsLike, by row from the top. */
  readonly looks: readonly (Pick<NewBlock, "fills"> & Pick<PlannedRow, "cellsLike">)[];
  /** Each new column's rows whose cell before it covers it too (NewBlock.covered), by row from the top. */
  readonly covered?: readonly (readonly boolean[] | undefined)[];
  /** Each new column's cells merged down it (NewBlock.merges), by row from the top. */
  readonly merges?: readonly NewBlock["merges"][];
  /** The rows that take no cell where they can be without (NewBlock.leaves), by row from the top. */
  readonly leaves?: readonly boolean[];
  /** The grid's widths after the edit, the new columns' among them (table-widths.ts). */
  readonly grid: readonly number[];
}
/** A new table beside a paragraph. */
export interface TablePlan extends Base, TableSpot {
  readonly k: "table";
  readonly target: Target;
  readonly rows: readonly (readonly string[])[];
  /** Each cell's marked spans, row by row. */
  readonly marks?: readonly (readonly MarkSpan[])[];
  /** Each cell's fill, row by row, as NewBlock.fills. */
  readonly fills?: readonly (string | null)[];
  /** The cells the one before each covers, row by row, as NewBlock.covered. */
  readonly covered?: readonly boolean[];
  /** The cells merged down their columns, row by row, as NewBlock.merges. */
  readonly merges?: NewBlock["merges"];
  readonly look: TableLook;
  /** The table it takes the place of (NewBlock.replaces), which the save deletes in this batch or in a later one. */
  readonly replaces?: number;
  /** What the receipt says of the new table's look. */
  readonly notes: readonly ReceiptNote[];
  /** A built-in table style it names, added untracked. */
  readonly defines?: readonly Definition[];
}
export type TableInsertPlan = RowsPlan | ColumnsPlan | TablePlan | TableMovePlan | RowMovePlan;

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** What the blocks' texts' tokens make in `t`'s part (copiesOf), or the refusal of one that makes none there. */
function copiesIn(
  c: Context,
  t: Target,
  blocks: readonly NewBlock[],
  path: string,
): Found<Pick<Base, "copies">> {
  const tokens = blocks.flatMap((b) => b.fields ?? []);
  const s = t.block.source;
  const rows = blocks.flatMap((b) => [...(b.cells === undefined ? [] : [b.cells]), ...(b.rows ?? [])]);
  // A new column's cells stand under one another, none after another in its row.
  const column = t.block.kind === "cell";
  const before = rows.flatMap((row) => row.map((_, k) => (column ? "" : (row[k - 1] ?? ""))));
  const at = s.k === "tbl" || s.k === "row" ? s.table.at : s.k === "sdt" ? s.sdt.at : s.para.at;
  const made = copiesOf(c, t, tokens, { at, cell: true, texts: rows.flat(), before }, path);
  if (!made.ok) return made;
  return found(made.value.size === 0 ? {} : { copies: made.value });
}

/** The row `like` names, which must be a row of the same table; or the anchor row. */
function likeRow(c: Context, t: TableTarget, b: NewBlock, path: string): Found<GridRow> {
  if (b.like === undefined)
    return t.row === null ? refuse(issue(path, "no row", "a row anchor")) : found(t.row);
  return rowNamed(c, t, b.like, `${path}.like`);
}

/** The row of the table that `like` names. */
function rowNamed(c: Context, t: TableTarget, like: AnchorId, path: string): Found<GridRow> {
  const located = locateTarget(c, like);
  if (!located.ok) return located;
  const row = t.grid.rows.find((r) => r.anchor === like);
  return row === undefined
    ? refuse(
        issue(
          path,
          `{${like}} is not a row of table {${t.grid.anchor}}`,
          "a row of the same table",
        ),
      )
    : found(row);
}

/** The rows whose cells give a new row's or column's words their looks (NewBlock.cellsLike). */
function cellRows(
  c: Context,
  t: TableTarget,
  b: NewBlock,
  path: string,
): Found<Pick<PlannedRow, "cellsLike">> {
  if (b.cellsLike === undefined) return found({});
  const rows: (GridRow | "plain" | null)[] = [];
  for (const [k, like] of b.cellsLike.entries()) {
    const own = like === null || like === "plain";
    const row = own ? null : rowNamed(c, t, like as AnchorId, `${path}.cellsLike[${k}]`);
    if (row !== null && !row.ok) return row;
    rows.push(row === null ? (like as "plain" | null) : row.value);
  }
  return found({ cellsLike: rows });
}

function resolveRows(
  c: Context,
  op: InsertBlocks,
  index: number,
  id: OpId,
  t: Target,
): Found<RowsPlan> {
  const tt = tableTarget(c, t);
  if (!tt.ok) return tt;
  const anchorRow = tt.value.row;
  if (anchorRow === null) return refuse(issue(`ops[${index}].anchor`, "no row", "a row anchor"));
  const copied = copiesIn(c, t, op.blocks, `ops[${index}].blocks`);
  if (!copied.ok) return copied;
  const rows: PlannedRow[] = [];
  for (const [k, b] of op.blocks.entries()) {
    const path = `ops[${index}].blocks[${k}]`;
    const like = likeRow(c, tt.value, b, path);
    if (!like.ok) return like;
    const { where } = op;
    const shaped = rowShapes(tt.value, anchorRow, where, like.value, b.cells ?? [], path, b);
    if (!shaped.ok) return shaped;
    const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
    if (n === undefined)
      return refuse({ code: "core_fault", guard: "post_write_check", id: "no part" });
    const spans = [spanOf(n, anchorRow.w.at), spanOf(n, like.value.w.at)];
    const stop =
      pendingIn(c, t.story.story.part, spans, t.anchor, ROW_COPY_LEAVES) ?? shapesIn(c, [t.anchor]);
    if (stop !== null) return refuse(stop);
    const words = cellRows(c, tt.value, b, path);
    if (!words.ok) return words;
    const { gone, made } = shaped.value;
    const { cellsLike } = words.value;
    // A row merged across columns gives a value a column, each of its cells that of its first.
    const each = <T>(xs: readonly T[], none: T): T[] =>
      made === undefined ? spread(gone, xs, none) : made.map((m) => xs[m.column - 1] ?? none);
    rows.push({
      ...shaped.value,
      ...(cellsLike === undefined ? {} : { cellsLike: each(cellsLike, null) }),
      ...(b.cellMarks === undefined ? {} : { marks: each(b.cellMarks, []) }),
      ...(b.fills === undefined ? {} : { fills: each(b.fills, null) }),
      ...(b.kept === true ? { keep: true as const } : {}),
      ...(b.heights?.[0] === undefined ? {} : { height: b.heights[0] }),
    });
  }
  const place = rowPlace(tt.value, anchorRow, op.where);
  return found({
    k: "rows",
    index,
    op: id,
    where: op.where,
    part: t.story.story.part,
    t: tt.value,
    rows,
    place,
    ...copied.value,
  });
}

function resolveColumns(
  c: Context,
  op: InsertBlocks,
  index: number,
  id: OpId,
  t: Target,
): Found<ColumnsPlan> {
  const own = tableTarget(c, t);
  if (!own.ok) return own;
  const tt = { value: amongColumns(own.value) };
  const leaves = op.blocks[0]?.leaves;
  const cell = tt.value.cell;
  if (cell === null) return refuse(issue(`ops[${index}].anchor`, "no cell", "a cell anchor"));
  const at = op.where === "after" ? cell.column + cell.span : cell.column;
  const columns: string[][] = [];
  const looks: ColumnsPlan["looks"][number][] = [];
  const marks = op.blocks.map((b) => b.cellMarks);
  const covered = op.blocks.map((b) => b.covered);
  for (const [k, b] of op.blocks.entries()) {
    const path = `ops[${index}].blocks[${k}]`;
    const texts = columnTexts(tt.value, at, b.cells ?? [], `${path}.cells`, leaves);
    if (!texts.ok) return texts;
    const no = coveredProblem(tt.value, at, k, b, path);
    if (no !== null) return refuse(no);
    columns.push(texts.value);
    const words = cellRows(c, tt.value, b, path);
    if (!words.ok) return words;
    looks.push({ ...words.value, ...(b.fills === undefined ? {} : { fills: b.fills }) });
  }
  const problem = columnProblem(c, tt.value, { from: at, to: at - 1 }, (part, spans, anchor) =>
    pendingIn(c, part, spans, anchor, COLUMN_INSERT_LEAVES),
  );
  if (problem !== null) return refuse(problem);
  const copied = copiesIn(c, t, op.blocks, `ops[${index}].blocks`);
  if (!copied.ok) return copied;
  return found({
    k: "columns",
    index,
    op: id,
    where: op.where,
    part: t.story.story.part,
    t: tt.value,
    at,
    columns,
    ...(marks.some((m) => m !== undefined) ? { marks } : {}),
    looks,
    ...(covered.some((x) => x !== undefined) ? { covered } : {}),
    ...(op.blocks.some((b) => b.merges !== undefined) ? { merges: op.blocks.map((b) => b.merges) } : {}),
    ...(leaves === undefined ? {} : { leaves }),
    grid: newGrid(c, tt.value, at, columns, marks, leaves),
    ...copied.value,
  });
}

/** The grid after new columns `columns` at grid column `at`, shared by what each column's text needs. */
function newGrid(
  c: Context,
  t: TableTarget,
  at: number,
  columns: readonly (readonly string[])[],
  marks: readonly (readonly (readonly MarkSpan[])[] | undefined)[],
  leaves?: readonly boolean[],
): number[] {
  const old = widthsOf(c.wdoc, t);
  const n = c.wdoc.stories.find((s) => s.part === t.target.story.story.part)?.named;
  return n === undefined ? old : gridWithColumns(old, columnNeeds(n, t, old, at, columns, marks, leaves));
}

/** The widths of a table's grid columns, from its w:tblGrid. */
/**
 * The widths of a table's columns: its grid's, and of those that a program's grid leaves out what a cell asks for, else
 * an even share.
 */
export function widthsOf(wdoc: WDoc, { target, grid: { w, rows } }: TableTarget): number[] {
  const n = wdoc.stories.find((s) => s.part === target.story.story.part)?.named;
  if (n === undefined) return [];
  const grid = gridWidths(n, w.at);
  const live = rows.map((r) => ({ ...r, cells: r.cells.filter((s) => s.w.mark?.kind !== "del") }));
  const wide = Math.max(0, ...live.map((r) => r.skipped + r.cells.reduce((all, s) => all + s.span, 0) + r.after));
  const asked = (column: number): number | undefined =>
    live
      .flatMap((r) => {
        let at = r.skipped;
        const cell = r.cells.find((s) => (at += s.span) > column);
        const own = cell?.span !== 1 ? null : cellWidth(n, cell.w.at);
        return own?.unit === "dxa" && own.value > 0 ? [own.value] : [];
      })
      .at(0);
  const even = Math.round(grid.length === 0 ? A4_TEXT / wide : grid.reduce((a, b) => a + b, 0) / grid.length);
  return [...grid, ...Array.from({ length: Math.max(0, wide - grid.length) }, (_, k) => asked(grid.length + k) ?? even)];
}
/** The width of the text on an A4 page with Word's margins, in twentieths of a point. */
const A4_TEXT = 9026;

function resolveTable(
  c: Context,
  op: InsertBlocks,
  index: number,
  id: OpId,
  t: Target,
): Found<TablePlan> {
  const b = op.blocks[0];
  if (op.blocks.length !== 1 || b?.rows === undefined)
    return refuse(
      issue(
        `ops[${index}].blocks`,
        `${op.blocks.length} blocks`,
        "one block of `rows`: a new table",
      ),
    );
  const spot = tableSpot(c, t, op, index);
  if (!spot.ok) return spot;
  const width = b.rows[0]?.length ?? 0;
  const problem = tableBlockProblem(b, index, width);
  if (problem !== null) return refuse(problem);
  const into = { ...c, text: textAt(c, t, op.where, index, b.page) };
  const asked = lookOf(into, t, op.where, b.like, b.rows, `ops[${index}].blocks[0].like`, b);
  if (!asked.ok) return asked;
  const look = lined(into, t, asked.value, b);
  const copied = copiesIn(c, t, op.blocks, `ops[${index}].blocks`);
  if (!copied.ok) return copied;
  const old = b.replaces === true && b.like !== undefined ? locateTarget(c, b.like) : null;
  const was = old?.ok === true ? old.value.block.source : null;
  // Each row's height as its line gives it, else that of the table it is made like.
  const theirs = look.look.heights;
  const given = b.heights?.map((h, k) => h ?? theirs?.[k] ?? null) ?? theirs;
  const heights = given === undefined ? {} : { heights: given };
  // A note kept with the table is about three lines more on its page.
  const kept =
    b.kept === true &&
    fitsOnPage(into, b.rows, { ...look.look, ...heights }, b.withNext === true ? 3 : 0);
  return found({
    ...copied.value,
    k: "table",
    index,
    op: id,
    where: op.where,
    part: t.story.story.part,
    target: t,
    ...spot.value,
    rows: b.rows,
    ...(was?.k === "tbl" ? { replaces: was.table.at } : {}),
    ...(b.cellMarks === undefined ? {} : { marks: b.cellMarks }),
    ...(b.fills === undefined ? {} : { fills: b.fills }),
    ...(b.covered === undefined ? {} : { covered: b.covered }),
    ...(b.merges === undefined ? {} : { merges: b.merges }),
    look: {
      ...look.look,
      kept,
      withNext: b.withNext === true,
      ...(b.layout === true ? { ownKeeps: true } : {}),
      ...(b.cellSpaceBefore === undefined
        ? {}
        : { cellBefore: Math.round(b.cellSpaceBefore * 20) }),
      ...(b.cellSpaceAfter === undefined ? {} : { cellAfter: Math.round(b.cellSpaceAfter * 20) }),
      ...heights,
    },
    notes: [...(look.added ?? []), look.note],
    ...(look.defines === undefined ? {} : { defines: look.defines }),
  });
}

/**
 * A section break's or a floating object's own paragraph, beside which a new table goes as a new paragraph does
 * (insert.ts positionOf); null for any other block.
 */
function paragraphOf(t: Target): Target | null {
  if (t.block.kind !== "section_mark" && t.block.kind !== "opaque") return null;
  const anchor = anchorAtPath(t, t.block.path.slice(0, -1));
  const i = anchor === null ? -1 : t.story.anchors.indexOf(anchor);
  const block = t.story.story.blocks[i];
  if (anchor === null || block?.source.k !== "p") return null;
  return { anchor, story: t.story, index: i, block };
}

/** An insert_blocks op whose blocks are rows, columns or a table, at `t`. */
export function resolveTableInsert(
  c: Context,
  op: InsertBlocks,
  index: number,
  id: OpId,
  t: Target,
): Found<TableInsertPlan> {
  const kind = t.block.kind;
  if (kind === "row") return (op.blocks.some(isMovedWhole) ? resolveRowMove : resolveRows)(c, op, index, id, t);
  if (kind === "cell") return resolveColumns(c, op, index, id, t);
  const resolve = op.blocks.some(isMovedWhole) ? resolveTableMove : resolveTable;
  if (t.block.source.k === "p" || t.block.source.k === "tbl") return resolve(c, op, index, id, t);
  // A text box or a picture on a paragraph of its own, which has no anchor, stands for it.
  const own = paragraphOf(t) ?? (t.block.source.k === "object" ? t : null);
  if (own !== null) return resolve(c, op, index, id, own);
  return refuse(
    issue(
      `ops[${index}].anchor`,
      `{${t.anchor}} is a ${t.block.kind}`,
      "a row or cell anchor for `cells`, a paragraph anchor for `rows`",
    ),
  );
}
