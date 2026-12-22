// insert_blocks with `cells` or `rows`: rows at a row anchor, columns at a cell anchor, a new table at a paragraph
// anchor. Each is resolved against the draft the batch applies to and refused, typed, before any write.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, InsertBlocks, MarkSpan, NewBlock, OpId, PartName } from "@agentic-office/types";
import type { TableLook } from "../revisions/write/index.ts";
import { gridWidths, type WDoc } from "../wml/index.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";
import { anchorAtPath, placeBefore, type Place } from "./place.ts";
import { columnProblem, columnTexts } from "./table-column.ts";
import { shownRows, tableTarget, type GridRow, type TableTarget } from "./table-grid.ts";
import { pendingIn, shapesIn, spanOf } from "./table-guard.ts";
import type { Definition } from "../styles/define.ts";
import { heldBreak, type HeldBreak } from "./held-break.ts";
import { lookOf, newTablePlace, type TableGap } from "./table-look.ts";
import { lined } from "./table-lined.ts";
import { tableBlockProblem } from "./table-blocks.ts";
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
  /** The grid's widths after the edit, the new columns' among them (table-widths.ts). */
  readonly grid: readonly number[];
}
/** A new table beside a paragraph. */
export interface TablePlan extends Base {
  readonly k: "table";
  readonly target: Target;
  readonly element: number;
  readonly rows: readonly (readonly string[])[];
  /** Each cell's marked spans, row by row. */
  readonly marks?: readonly (readonly MarkSpan[])[];
  /** Each cell's fill, row by row, as NewBlock.fills. */
  readonly fills?: readonly (string | null)[];
  readonly look: TableLook;
  readonly place: Place;
  readonly gap: TableGap;
  /** The section break its place's paragraph holds, which goes to a paragraph after the table (held-break.ts). */
  readonly holds?: HeldBreak;
  /** The empty paragraphs the insert asked for beside it (NewBlock.apart), as well as `gap`'s. */
  readonly apart?: NonNullable<NewBlock["apart"]>;
  /** What the receipt says of the new table's look. */
  readonly notes: readonly ReceiptNote[];
  /** A built-in table style it names, added untracked. */
  readonly defines?: readonly Definition[];
}
export type TableInsertPlan = RowsPlan | ColumnsPlan | TablePlan;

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
    const shaped = rowShapes(tt.value, anchorRow, where, like.value, b.cells ?? [], path, b.body);
    if (!shaped.ok) return shaped;
    const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
    if (n === undefined)
      return refuse({ code: "core_fault", guard: "post_write_check", id: "no part" });
    const spans = [spanOf(n, anchorRow.w.at), spanOf(n, like.value.w.at)];
    const stop = pendingIn(c, t.story.story.part, spans, t.anchor) ?? shapesIn(c, [t.anchor]);
    if (stop !== null) return refuse(stop);
    const words = cellRows(c, tt.value, b, path);
    if (!words.ok) return words;
    const { gone } = shaped.value;
    const { cellsLike } = words.value;
    rows.push({
      ...shaped.value,
      ...(cellsLike === undefined ? {} : { cellsLike: spread(gone, cellsLike, null) }),
      ...(b.cellMarks === undefined ? {} : { marks: spread(gone, b.cellMarks, []) }),
      ...(b.fills === undefined ? {} : { fills: spread(gone, b.fills, null) }),
      ...(b.kept === true ? { keep: true as const } : {}),
      ...(b.heights?.[0] === undefined ? {} : { height: b.heights[0] }),
    });
  }
  const shown = shownRows(tt.value.grid);
  const at = shown.findIndex((r) => r.w === anchorRow.w);
  const prior = shown[at - 1]?.anchor ?? null;
  const place: Place =
    op.where === "after"
      ? { after: t.anchor, into: null }
      : prior === null
        ? { after: null, into: tt.value.grid.anchor }
        : { after: prior, into: null };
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
  const tt = tableTarget(c, t);
  if (!tt.ok) return tt;
  const cell = tt.value.cell;
  if (cell === null) return refuse(issue(`ops[${index}].anchor`, "no cell", "a cell anchor"));
  const at = op.where === "after" ? cell.column + cell.span : cell.column;
  const columns: string[][] = [];
  const looks: ColumnsPlan["looks"][number][] = [];
  const marks = op.blocks.map((b) => b.cellMarks);
  for (const [k, b] of op.blocks.entries()) {
    const texts = columnTexts(tt.value, at, b.cells ?? [], `ops[${index}].blocks[${k}].cells`);
    if (!texts.ok) return texts;
    columns.push(texts.value);
    const words = cellRows(c, tt.value, b, `ops[${index}].blocks[${k}]`);
    if (!words.ok) return words;
    looks.push({ ...words.value, ...(b.fills === undefined ? {} : { fills: b.fills }) });
  }
  const problem = columnProblem(c, tt.value, { from: at, to: at - 1 });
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
    grid: newGrid(c, tt.value, at, columns, marks),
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
): number[] {
  const old = widthsOf(c.wdoc, t);
  const n = c.wdoc.stories.find((s) => s.part === t.target.story.story.part)?.named;
  return n === undefined ? old : gridWithColumns(old, columnNeeds(n, t, old, at, columns, marks));
}

/** The widths of a table's grid columns, from its w:tblGrid. */
export function widthsOf(wdoc: WDoc, t: TableTarget): number[] {
  const n = wdoc.stories.find((s) => s.part === t.target.story.story.part)?.named;
  return n === undefined ? [] : gridWidths(n, t.grid.w.at);
}

/**
 * The element a new table at `t` goes beside, and the paragraph it needs: beside a paragraph (newTablePlace), a text
 * box's or a picture's too, or beside a table, which it would touch, with an empty paragraph between unless the batch
 * puts one there.
 */
function tableSpot(
  c: Context,
  t: Target,
  where: "before" | "after",
  index: number,
): Found<{ readonly element: number; readonly gap: TableGap }> {
  const s = t.block.source;
  if (s.k === "tbl")
    return found({ element: s.table.at, gap: where === "after" ? "lead" : "trail" });
  const beside = s.k === "object" || (s.k === "p" && t.block.body.k === "text");
  if (!beside)
    return refuse(
      issue(`ops[${index}].anchor`, `{${t.anchor}} is a ${t.block.kind}`, "a paragraph anchor"),
    );
  const gap = newTablePlace(c, t, s.para.at, where);
  return gap.ok ? found({ element: s.para.at, gap: gap.value }) : gap;
}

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
  const spot = tableSpot(c, t, op.where, index);
  if (!spot.ok) return spot;
  const { element, gap } = spot.value;
  const width = b.rows[0]?.length ?? 0;
  const problem = tableBlockProblem(b, index, width);
  if (problem !== null) return refuse(problem);
  const into = { ...c, text: textAt(c, t, op.where, index, b.page) };
  const asked = lookOf(into, t, op.where, b.like, b.rows, `ops[${index}].blocks[0].like`, b);
  if (!asked.ok) return asked;
  const look = lined(into, t, asked.value, b);
  const place =
    op.where === "after" ? found<Place>({ after: t.anchor, into: null }) : placeBefore(t);
  if (!place.ok) return place;
  const holds = heldBreak(c, t, op, index);
  const copied = copiesIn(c, t, op.blocks, `ops[${index}].blocks`);
  if (!copied.ok) return copied;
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
    element,
    rows: b.rows,
    ...(b.cellMarks === undefined ? {} : { marks: b.cellMarks }),
    ...(b.fills === undefined ? {} : { fills: b.fills }),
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
    place: place.value,
    gap,
    ...(holds === undefined ? {} : { holds }),
    ...(b.apart === undefined ? {} : { apart: b.apart }),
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
  if (kind === "row") return resolveRows(c, op, index, id, t);
  if (kind === "cell") return resolveColumns(c, op, index, id, t);
  if (t.block.source.k === "p" || t.block.source.k === "tbl")
    return resolveTable(c, op, index, id, t);
  // A text box or a picture on a paragraph of its own, which has no anchor, stands for it.
  const own = paragraphOf(t) ?? (t.block.source.k === "object" ? t : null);
  if (own !== null) return resolveTable(c, op, index, id, own);
  return refuse(
    issue(
      `ops[${index}].anchor`,
      `{${t.anchor}} is a ${t.block.kind}`,
      "a row or cell anchor for `cells`, a paragraph anchor for `rows`",
    ),
  );
}
