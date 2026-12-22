// What a table edit may not write over: a revision shape the core will not resolve, and another author's pending
// change in the rows, cells, properties or grid it touches. Both are found by the elements' places in the part, so
// an entry the registry merged across tables (Word's repeated w:tblGridChange w:id="0") is found in every table that
// holds one of its elements.
import type { PendingChange, RefusalReason, RevisionKind } from "@agentic-office/contracts";
import { ownStamp, type AnchorId, type PartName } from "@agentic-office/types";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import type { Named } from "../wml/index.ts";
import type { Context } from "./targets.ts";

/** Token ranges of elements in one part: [from, to] inclusive, a start tag's index to its end tag's. */
export interface Span {
  readonly from: number;
  readonly to: number;
}

export const spanOf = (n: Named, el: number): Span => ({ from: el, to: n.t.pair[el] ?? el });

/**
 * The refusal for writing over the elements in `spans`, or null: a pending revision there with a shape the core
 * refuses (unsafe_revision_shape, `duplicate_id` for a repeated id), or one of another author (overlaps_foreign_revision)
 * of a kind the write does not leave as it was (`beside`). `anchor`: the block the refusal names.
 */
export function pendingIn(
  c: Context,
  part: PartName,
  spans: readonly Span[],
  anchor: AnchorId,
  beside: ReadonlySet<RevisionKind> = new Set(),
): RefusalReason | null {
  const inside = (el: number): boolean => spans.some((s) => s.from <= el && el <= s.to);
  let foreign: PendingChange | null = null;
  for (const e of revisionsOf(c.state.doc).entries) {
    if (!e.elements.some((f) => f.part === part && inside(f.el))) continue;
    if (e.shape !== null)
      return { code: "unsafe_revision_shape", anchor, shape: e.shape, rev: e.key };
    // The author's own pending change from an earlier turn is no other author's: ao runs each command as a turn, and
    // an agent's second save must reach the table its first save made.
    if (foreign === null && e.author !== c.stamp.author && !beside.has(e.kind))
      foreign = {
        key: e.key,
        kind: e.kind,
        author: e.author,
        date: e.date,
        yours: false,
        text: e.text,
      };
  }
  return foreign === null ? null : { code: "overlaps_foreign_revision", anchor, revision: foreign };
}

/** A row's own insertion or deletion mark: a change of the row's properties goes beside it in its w:trPr. */
export const ROW_MARKS: ReadonlySet<RevisionKind> = new Set<RevisionKind>(["row_insertion", "row_deletion"]);

/** What a row deletion leaves as it was inside another author's change: their content, mark, row and cell changes. */
export const ROW_DELETE_KEEPS: ReadonlySet<RevisionKind> = new Set<RevisionKind>([
  "insertion",
  "deletion",
  "format",
  "para_mark_insertion",
  "para_mark_deletion",
  "paragraph_format",
  "numbering",
  "row_insertion",
  "row_format",
  "cell_insertion",
  "cell_deletion",
  "cell_merge",
  "cell_format",
  "table_format",
  "grid_format",
]);
/**
 * What a new row leaves as it was in the rows it goes beside and is made like: it copies their looks and none of their
 * words or marks. A column someone else adds, takes out or merges is not here, as the new row's cell would need its mark.
 */
export const ROW_COPY_LEAVES: ReadonlySet<RevisionKind> = new Set<RevisionKind>([
  "insertion",
  "deletion",
  "move",
  "format",
  "para_mark_insertion",
  "para_mark_deletion",
  "paragraph_format",
  "numbering",
  "row_insertion",
  "row_deletion",
  "row_format",
  "cell_format",
  "table_format",
]);
/** What a column deletion leaves as it was: the cells' content and their rows' marks. It marks the cells and the grid. */
export const COLUMN_DELETE_KEEPS: ReadonlySet<RevisionKind> = new Set<RevisionKind>([
  "insertion",
  "deletion",
  "format",
  "para_mark_insertion",
  "para_mark_deletion",
  "paragraph_format",
  "numbering",
  ...ROW_MARKS,
]);
/** What a new column leaves as it was: that, and words moved in the cells it goes beside, whose looks alone it copies. */
export const COLUMN_INSERT_LEAVES: ReadonlySet<RevisionKind> = new Set<RevisionKind>([...COLUMN_DELETE_KEEPS, "move"]);

/**
 * pendingIn for a deletion: another author's pending change of a kind the deletion leaves as it
 * was is written over, their insertion taking our deletion inside it. One it would have to change, such as a
 * cell that can hold one cell mark, or a move, is still refused.
 */
export function deletableIn(
  c: Context,
  part: PartName,
  spans: readonly Span[],
  anchor: AnchorId,
  keeps: ReadonlySet<RevisionKind>,
): RefusalReason | null {
  const inside = (el: number): boolean => spans.some((s) => s.from <= el && el <= s.to);
  for (const e of revisionsOf(c.state.doc).entries) {
    if (!e.elements.some((f) => f.part === part && inside(f.el))) continue;
    if (e.shape !== null)
      return { code: "unsafe_revision_shape", anchor, shape: e.shape, rev: e.key };
    if (e.kind === "move")
      return { code: "unsafe_revision_shape", anchor, shape: "span_crosses_move", rev: e.key };
    const own = ownStamp(c.stamp, e.author, e.date);
    if (!own && !keeps.has(e.kind))
      return {
        code: "overlaps_foreign_revision",
        anchor,
        revision: {
          key: e.key,
          kind: e.kind,
          author: e.author,
          date: e.date,
          yours: false,
          text: e.text,
        },
      };
  }
  return null;
}

/** The first shape the reader or the registry found in any of these blocks (revisions/read/refusal.ts). */
export function shapesIn(c: Context, anchors: readonly AnchorId[]): RefusalReason | null {
  for (const a of anchors) {
    const shape = unsafeShape(c.state, a);
    if (shape !== null) return shape;
  }
  return null;
}
