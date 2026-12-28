// The cut rules for the agent's save. A batch of the core's operations takes them all or none, and the core
// refuses some groupings: a comment write beside text (`mixed`, core/ops/plan.ts), a review beside anything but reviews
// (core/ops/apply.ts), a construct beside a format of its block (`formatOverlap`). So: the threads it deletes, whose
// markers would keep the paragraph they stand in when the text goes (core/ops/delete.ts), with the answers to comments
// of a paragraph the text moves, then the decisions of other
// authors' insertions whose words the text takes out (decided.ts), then a save's text operations in one batch, then
// its format operations in line order, then the bookmarks its links lead to, then its links and other constructs,
// then the document's language, then its comment writes, then its reviews together, then its comments on words a
// reject brings back (restored.ts), then a section's own header or footer; a saved line put back is its own
// batch first, since apply routes a batch by its first operation. At most DOC_MAX_OPS operations go in one batch.
// Batch k's base is the folder's draft plus k, the draft the batches before it leave: on the folder's draft itself, a
// later batch that touches a block an earlier one changed is refused stale_target by your_op.
import { DOC_MAX_OPS, type OpBatch } from "@agentic-office/contracts";
import type { DocOp, DraftRev } from "@agentic-office/types";
import { PARAGRAPH_BREAK } from "@agentic-office/contracts/marks";
import { HEADING_TAG } from "../diff/block.ts";
import { isPending } from "./pending.ts";

export type Cut =
  | "revert"
  | "make"
  | "uncomment"
  | "decide"
  | "spaced"
  | "text"
  | "words"
  | "columns"
  | "rows"
  | "join"
  | "into"
  | "style"
  | "start"
  | "faces"
  | "spacedLast"
  | "format"
  | "named"
  | "mark"
  | "keep"
  | "cells"
  | "across"
  | "away"
  | "place"
  | "construct"
  | "language"
  | "comment"
  | "review"
  | "restored"
  | "own"
  | "moves"
  | "lead";

/**
 * The batches' order. A new list's start, a line's cleared formatting and a style's spacing go in a batch of their own,
 * since the core judges each operation of a batch on the draft before it: a set_list that joins the new list, the
 * marks put back on the cleared line, and a paragraph's own spacing, judged against its style's new spacing (such as
 * a table's cells set to 0 pt after in a save that spaces Normal), go in the next. A join across a paragraph break
 * (cells.ts) goes after the text batch, which deletes the paragraphs between the two it joins. The engine's keep of a
 * table's row before the last (SetParagraph.rule) follows the formats, since a line's own look on a cell of that row is
 * a format of the same paragraph, which one batch refuses beside it (formatOverlap). So does an empty paragraph's mark. A
 * style changed by its name (SetParagraph.ofStyle) follows them too, since a list of the save's may define it. So does a
 * line numbered by hand leaving the list a format of the batch before joined it to (diff/lettered.ts). A table's
 * cells' fills and merges follow its own look, since two set_table operations on one table in one batch overlap. The language
 * rewrites runs the batch's links and fills may rewrite too, so it goes after them. A set_section that gives a section
 * its own header or footer goes last: its copy is of the part as the batch's draft has it, so every other edit of the
 * save to that header or footer, the language included, goes before it; but for one whose words the save writes into
 * the part copied (diff/own-made.ts ownShown), which goes before the text. Every line takes its new style in one batch
 * before the clears, so the core sees the look each paragraph had and decides a new heading's look from all of them
 * (ops/first-look.ts); one that joins, starts or leaves a list takes it in the format batch, since its list change
 * reads its style, but for a heading's, which its list keeps. An insert beside a cell paragraph a new row or table makes names it pending, so it follows the text
 * batch that makes it. A paragraph moved into a new cell is deleted after the formats that copy its style and list.
 * A style's new typeface or size follows the clears, since it rewrites runs all over the text, which a clear may too.
 * The words the agent changed in a paragraph it moved, or gave a header the save makes, go after the batch that puts
 * the paragraph there.
 * A set_section that makes a header or footer goes before the text, whose words go into it, each in a batch of its
 * own, since two set_section operations of one section in one batch would each rewrite its properties.
 * A table's columns edited at several places go one a batch after the text, since the core lets a batch edit a
 * table's columns once; its rows added and deleted in the same save go after them, a new one as wide as they leave the
 * table. A table's look on its cells' paragraphs, [cells 6 pt after], goes in a batch of its own, since
 * a cell paragraph's own words are a format of the same paragraph and go over it: before the text, so a row or column
 * the save adds copies a cell that has it and one the save deletes is still there to take it; where changes are
 * tracked, after it, since a paragraph added at a cell's end takes over the last one's properties, a tracked change of
 * them not (diff/looks.ts). A table moved whole goes last, with every edit of it, and of the lines it goes beside, made
 * where it stood: tracked, its copy reads as they leave it. A reference is led to the clause its typed number names
 * after all else, since every other batch can change a number.
 */
export const CUTS: readonly Cut[] = [
  "revert",
  "make",
  "uncomment",
  "decide",
  "spaced",
  "text",
  "words",
  "columns",
  "rows",
  "join",
  "into",
  "style",
  "start",
  "faces",
  "spacedLast",
  "format",
  "named",
  "mark",
  "keep",
  "cells",
  "across",
  "away",
  "place",
  "construct",
  "language",
  "comment",
  "review",
  "restored",
  "own",
  "moves",
  "lead",
];

const CUT_OF: { readonly [K in DocOp["op"]]: Cut } = {
  revert_ops: "revert",
  replace_text: "text",
  insert_blocks: "text",
  delete_blocks: "text",
  set_style: "format",
  set_list: "format",
  format_runs: "format",
  set_paragraph: "format",
  set_table: "format",
  set_section: "format",
  set_link: "construct",
  insert_note: "construct",
  fill_slot: "construct",
  fill_place: "construct",
  set_field: "construct",
  repeat_item: "construct",
  set_control: "construct",
  add_bookmark: "place",
  set_custom_xml: "construct",
  set_check: "construct",
  set_alt: "construct",
  set_picture: "construct",
  make_style: "construct",
  set_chart: "construct",
  set_equation: "construct",
  set_ref: "lead",
  set_box: "construct",
  set_properties: "construct",
  // The folder never writes it: ao updates a table of contents after a save's own batches (ao/contents.ts).
  update_toc: "construct",
  add_comment: "comment",
  reply_comment: "comment",
  resolve_comment: "comment",
  delete_comment: "uncomment",
  reword_comment: "comment",
  review_revisions: "review",
};

export function cutOf(op: DocOp): Cut {
  if (op.op === "replace_text" && isPending(op.anchor)) return "words";
  if (op.op === "replace_text" && op.expect.includes(PARAGRAPH_BREAK)) return "join";
  if (op.op === "insert_blocks" && isPending(op.anchor)) return "into";
  if (op.op === "set_paragraph" && op.ofStyle !== undefined) return "named";
  // A style's new typeface or size takes along the runs that copied its old one, on any line (core/ops/style-copies.ts).
  if (op.op === "set_paragraph" && op.toStyle === true && [op.font, op.fonts, op.size].some((x) => x !== undefined))
    return "faces";
  const start =
    (op.op === "set_list" && op.kind !== undefined) ||
    (op.op === "format_runs" && op.clear === true && op.expect === undefined) ||
    (op.op === "set_paragraph" && op.toStyle === true);
  if (op.op === "set_table" && op.cells !== undefined)
    return op.cells.some((c) => c.span !== undefined) ? "across" : "cells";
  if (op.op === "format_runs" && op.mark === true) return "mark";
  if (op.op === "set_paragraph" && op.rule === true) return "keep";
  if (op.op === "set_list" && op.keepIndent === true) return "keep";
  if (op.op === "set_section" && op.make !== undefined) return "make";
  if (op.op === "set_section" && op.own !== undefined) return "own";
  if (
    op.op === "set_properties" &&
    (op.language !== undefined || op.unmark !== undefined || op.editing !== undefined)
  )
    return "language";
  return start ? "start" : CUT_OF[op.op];
}

/** A new line's block, by the change that inserts it and its index there (pending.ts); no cell's paragraph. */
const NEW_LINE = /^@\d+\.\d+$/u;

/**
 * One batch alone for each of these: apply reads a revert as the batch's only operation. Reviews share batches of
 * DOC_MAX_OPS, which the core decides in one pass each, since a review alone in each batch is slow on a long document.
 */
const ALONE: ReadonlySet<Cut> = new Set(["revert", "make", "columns"]);

/**
 * The ops cut into batches in CUTS' order, each on the draft the batches before it leave, and where each input op
 * went, as its index in the batches flattened. `late`: the indexes of deletions of paragraphs moved into new cells;
 * `columns`: of a table's column edits at several places, or beside rows added or deleted; `spaced`: of those rows, of
 * a table's look on its cells' paragraphs and of answers to a moved paragraph's comments, each with its cut; `first`:
 * of decisions written before the text (decided.ts); `restored`: of comments written after the reviews (restored.ts).
 */
export function cutBatches(
  ops: readonly DocOp[],
  draft: DraftRev,
  late: ReadonlySet<number>,
  columns: ReadonlySet<number>,
  spaced: ReadonlyMap<number, Cut>,
  first: ReadonlySet<number>,
  restored: ReadonlySet<number>,
): { readonly batches: readonly OpBatch[]; readonly placed: readonly number[] } {
  const batches: OpBatch[] = [];
  const placed: number[] = Array.from({ length: ops.length }, () => -1);
  const listed = new Set(ops.flatMap((op) => (op.op === "set_list" ? [op.anchor] : [])));
  // A heading keeps its style in a list (core/ops/format.ts), so a numbered heading takes it before its number. So
  // does a new item of the body its [tag]'s, whose own list the new one copies; but Normal, which a list's own style
  // replaces.
  const styled = (op: DocOp): boolean =>
    op.op === "set_style" &&
    (!listed.has(op.anchor) ||
      HEADING_TAG.test(op.style) ||
      (NEW_LINE.test(op.anchor) && op.style !== "Normal"));
  // A cleared line's links take their look over the marks put back on it (diff/block.ts clearOps).
  const cleared = new Set(
    ops.flatMap((op) =>
      op.op === "format_runs" && op.clear === true && op.expect === undefined ? [op.anchor] : [],
    ),
  );
  const relinked = (op: DocOp): boolean =>
    op.op === "format_runs" && op.link !== undefined && cleared.has(op.anchor);
  const cutAt = (op: DocOp, i: number): Cut =>
    first.has(i)
      ? "decide"
      : restored.has(i)
        ? "restored"
        : late.has(i)
          ? "away"
          : columns.has(i)
            ? "columns"
            : (spaced.get(i) ?? (styled(op) ? "style" : relinked(op) ? "mark" : cutOf(op)));
  let flat = 0;
  for (const cut of CUTS) {
    const mine = ops.flatMap((op, i) => (cutAt(op, i) === cut ? [i] : []));
    // No batch past DOC_MAX_OPS: the session journals each batch, and OpBatch holds at most that many, so a larger batch
    // would leave a state ao cannot read again. A decision an earlier batch took is done (trial.ts).
    const size = ALONE.has(cut) ? 1 : DOC_MAX_OPS;
    for (let from = 0; from < mine.length; from += size) {
      const chunk = mine.slice(from, from + size);
      batches.push({
        base: (draft + batches.length) as DraftRev,
        ops: chunk.map((i) => ops[i] as DocOp),
      });
      for (const i of chunk) placed[i] = flat++;
    }
  }
  return { batches, placed };
}
