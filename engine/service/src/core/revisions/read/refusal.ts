import type { DocState, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindAnchors } from "../../anchors/bind.ts";
import type { ViewSource } from "../../projection/model.ts";
import { viewOf } from "../../projection/view.ts";
import { registryOf } from "../registry/index.ts";
import type { ShapeProblem, WBlock, WPara } from "../../wml/index.ts";

export type UnsafeShape = Extract<RefusalReason, { readonly code: "unsafe_revision_shape" }>;

function paragraphs(blocks: readonly WBlock[]): WPara[] {
  return blocks.flatMap((b) =>
    b.k === "p"
      ? [b]
      : b.k === "sdt"
        ? paragraphs(b.blocks)
        : b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphs(c.blocks))),
  );
}

function sourceParagraphs(source: ViewSource): WPara[] {
  switch (source.k) {
    case "p":
    case "sect":
    case "object":
      return [source.para];
    case "tbl":
      return paragraphs([source.table]);
    case "row":
      return (source.cell === undefined ? source.row.cells : [source.cell]).flatMap((c) =>
        paragraphs(c.blocks),
      );
    case "sdt":
      return paragraphs(source.sdt.blocks);
  }
}

/** Every shape problem in the block an anchor names, in document order. */
export function shapeProblems(state: DocState, anchor: AnchorId): readonly ShapeProblem[] {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const at = bound.at.get(anchor);
  const block = at === undefined ? undefined : bound.stories[at.story]?.story.blocks[at.block];
  return block === undefined ? [] : sourceParagraphs(block.source).flatMap((p) => p.shapes);
}

/**
 * The refusal a write in this block gets for its revision markup, or null when the markup is sound: a shape the reader
 * found in its paragraphs, or one the registry found on a revision the block shows (a shared w:id, a move without its
 * other half, a misplaced revision element, a custom XML move range).
 */
export function unsafeShape(state: DocState, anchor: AnchorId): UnsafeShape | null {
  const first = shapeProblems(state, anchor)[0];
  if (first !== undefined) return { code: "unsafe_revision_shape", anchor, shape: first.shape };
  const reg = registryOf(state);
  const entry = reg.entries.find((e) => e.anchor === anchor && e.shape !== null);
  if (entry?.shape !== undefined && entry.shape !== null)
    return { code: "unsafe_revision_shape", anchor, shape: entry.shape, rev: entry.key };
  const problem = reg.problems.find((p) => p.anchor === anchor);
  return problem === undefined
    ? null
    : { code: "unsafe_revision_shape", anchor, shape: problem.shape };
}
