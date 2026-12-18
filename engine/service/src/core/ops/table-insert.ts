// insert_blocks with `cells` or `rows`: rows at a row anchor, columns at a cell anchor, a new table at a paragraph
// anchor. Each is resolved against the draft the batch applies to and refused, typed, before any write.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type {
  BlockKind,
  InsertBlocks,
  MarkSpan,
  NewBlock,
  OpId,
  PartName,
} from "@agentic-office/types";
import type { TableLook } from "../revisions/write/index.ts";
import { gridWidths, type WDoc } from "../wml/index.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";
import { anchorAtPath, placeBefore, type Place } from "./place.ts";
import { columnProblem, columnTexts } from "./table-column.ts";
import { shownRows, tableTarget, type GridRow, type TableTarget } from "./table-grid.ts";
import { pendingIn, shapesIn, spanOf } from "./table-guard.ts";
import type { Definition } from "../styles/define.ts";
import { lookOf, newTablePlace, type TableGap } from "./table-look.ts";
import { lined, linedIssue } from "./table-lined.ts";
import { fitsOnPage } from "./table-keep.ts";
import { rowShapes, type PlannedRow } from "./table-rows.ts";
import { columnNeeds } from "./column-needs.ts";
import { gridWithColumns } from "./table-widths.ts";
import { markupIn } from "./text.ts";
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

/** True when the block is a row, a column or a table rather than a paragraph. */
export const isTableBlock = (b: NewBlock): boolean => b.cells !== undefined || b.rows !== undefined;

/**
 * Each block has exactly one of text, cells and rows, of the kind its anchor takes: `cells` at a row or cell anchor,
 * else `text` in every block or one block of `rows`; and no markup in a row's or a column's texts.
 */
export function blocksProblem(
  op: InsertBlocks,
  index: number,
  kind: BlockKind,
  literal?: boolean,
): RefusalReason | null {
  const cells = kind === "row" || kind === "cell";
  const want = cells ? "cells" : op.blocks.some((b) => b.rows !== undefined) ? "rows" : "text";
  for (const [k, b] of op.blocks.entries()) {
    const path = `ops[${index}].blocks[${k}]`;
    const given = (["text", "cells", "rows"] as const).filter((f) => b[f] !== undefined);
    if (given.length !== 1 || given[0] !== want)
      return issue(
        path,
        `has ${given.join(" and ") || "none of text, cells and rows"}`,
        cells ? "`cells` alone" : "`text` alone, or one block of `rows` for a new table",
      );
    if (want === "text") continue;
    if (b.links !== undefined)
      return issue(
        `${path}.links`,
        `a block of \`${want}\` has no text to link`,
        "links on a block of `text`",
      );
    const texts = want === "cells" ? (b.cells ?? []) : (b.rows ?? []).flat();
    // A copy's token is the one ⟦…⟧ a text may hold.
    const bare = (x: string): string =>
      (b.fields ?? []).reduce((s, f) => s.replaceAll(f, " ".repeat(f.length)), x);
    for (const [j, text] of texts.entries()) {
      const markup = markupIn(bare(text), index, `${path}.${want}[${j}]`, false, "", literal);
      if (markup !== null) return markup;
    }
  }
  return null;
}

/** What the blocks' texts' tokens make in `t`'s part (copiesOf), or the refusal of one that makes none there. */
function copiesIn(c: Context, t: Target, blocks: readonly NewBlock[]): Found<Pick<Base, "copies">> {
  const tokens = blocks.flatMap((b) => b.fields ?? []);
  const texts = blocks.flatMap((b) => [...(b.cells ?? []), ...(b.rows ?? []).flat()]);
  const s = t.block.source;
  const at = s.k === "tbl" || s.k === "row" ? s.table.at : s.k === "sdt" ? s.sdt.at : s.para.at;
  const { copies, missing } = copiesOf(c.wdoc, t.story.story.part, tokens, {
    at,
    cell: true,
    texts,
  });
  if (missing.length > 0)
    return refuse({ code: "would_drop_atom", anchor: t.anchor, atoms: missing, how: "added" });
  return found(copies.size === 0 ? {} : { copies });
}

/** The row `like` names, which must be a row of the same table; or the anchor row. */
function likeRow(c: Context, t: TableTarget, b: NewBlock, path: string): Found<GridRow> {
  if (b.like === undefined)
    return t.row === null ? refuse(issue(path, "no row", "a row anchor")) : found(t.row);
  const located = locateTarget(c, b.like);
  if (!located.ok) return located;
  const row = t.grid.rows.find((r) => r.anchor === b.like);
  return row === undefined
    ? refuse(
        issue(
          `${path}.like`,
          `{${b.like}} is not a row of table {${t.grid.anchor}}`,
          "a row of the same table",
        ),
      )
    : found(row);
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
  const copied = copiesIn(c, t, op.blocks);
  if (!copied.ok) return copied;
  const rows: PlannedRow[] = [];
  for (const [k, b] of op.blocks.entries()) {
    const path = `ops[${index}].blocks[${k}]`;
    const like = likeRow(c, tt.value, b, path);
    if (!like.ok) return like;
    const shaped = rowShapes(tt.value, anchorRow, op.where, like.value, b.cells ?? [], path);
    if (!shaped.ok) return shaped;
    const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
    if (n === undefined)
      return refuse({ code: "core_fault", guard: "post_write_check", id: "no part" });
    const spans = [spanOf(n, anchorRow.w.at), spanOf(n, like.value.w.at)];
    const stop = pendingIn(c, t.story.story.part, spans, t.anchor) ?? shapesIn(c, [t.anchor]);
    if (stop !== null) return refuse(stop);
    rows.push({
      ...shaped.value,
      ...(b.cellMarks === undefined ? {} : { marks: b.cellMarks }),
      ...(b.fills === undefined ? {} : { fills: b.fills }),
      ...(b.kept === true ? { keep: true as const } : {}),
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
  const marks = op.blocks.map((b) => b.cellMarks);
  for (const [k, b] of op.blocks.entries()) {
    const texts = columnTexts(tt.value, at, b.cells ?? [], `ops[${index}].blocks[${k}].cells`);
    if (!texts.ok) return texts;
    columns.push(texts.value);
  }
  const problem = columnProblem(c, tt.value, { from: at, to: at - 1 });
  if (problem !== null) return refuse(problem);
  const copied = copiesIn(c, t, op.blocks);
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

/** A new table's block that is not one: uneven or empty rows, tableStyle with like, widths of the wrong count. */
function tableBlockProblem(b: NewBlock, index: number, width: number): RefusalReason | null {
  const rows = b.rows ?? [];
  const bad = rows.findIndex((r) => r.length !== width || r.length === 0);
  if (rows.length === 0 || bad >= 0)
    return issue(
      `ops[${index}].blocks[0].rows`,
      bad >= 0 ? `row ${bad + 1} has ${rows[bad]?.length ?? 0} cells` : "no rows",
      `rows of ${width || 1} or more cells each, all of one length`,
    );
  if (b.tableStyle !== undefined && b.like !== undefined)
    return issue(
      `ops[${index}].blocks[0].tableStyle`,
      "tableStyle with like",
      "like to copy a table, or tableStyle to name a table style",
    );
  if (b.widths !== undefined && b.widths.length !== width)
    return issue(
      `ops[${index}].blocks[0].widths`,
      `${b.widths.length} widths for ${width} columns`,
      `${width} positive numbers, each column's share of the text width`,
    );
  return linedIssue(b.lined, index, width);
}

/**
 * The element a new table at `t` goes beside, and the paragraph it needs: beside a paragraph (newTablePlace), or beside
 * a table, which it would touch, with an empty paragraph between unless the batch puts one there.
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
  if (s.k !== "p" || t.block.body.k !== "text")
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
  const asked = lookOf(c, t, op.where, b.like, b.rows, `ops[${index}].blocks[0].like`, b);
  if (!asked.ok) return asked;
  const look = lined(c, t, asked.value, b.lined);
  const place =
    op.where === "after" ? found<Place>({ after: t.anchor, into: null }) : placeBefore(t);
  if (!place.ok) return place;
  const copied = copiesIn(c, t, op.blocks);
  if (!copied.ok) return copied;
  // A note kept with the table is about three lines more on its page.
  const kept =
    b.kept === true && fitsOnPage(c, b.rows, look.look, b.withNext === true ? 3 : 0);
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
      ...(b.cellSpaceAfter === undefined ? {} : { cellAfter: Math.round(b.cellSpaceAfter * 20) }),
    },
    place: place.value,
    gap,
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
  const own = paragraphOf(t);
  if (own !== null) return resolveTable(c, op, index, id, own);
  return refuse(
    issue(
      `ops[${index}].anchor`,
      `{${t.anchor}} is a ${t.block.kind}`,
      "a row or cell anchor for `cells`, a paragraph anchor for `rows`",
    ),
  );
}
