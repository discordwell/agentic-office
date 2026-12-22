// The author's own pending moves, and an operation no move holds: one that deletes the line at its new place, moves it
// on, links its words or takes the table it stands in. Each such move is written first as a deletion and an insertion
// (revisions/write/cut-moves.ts), which every operation can go on from.
import type { DocState, RefusalReason } from "@agentic-office/contracts";
import { ownStamp, type AnchorId, type TurnStamp } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import { replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { moveAsCut } from "../revisions/write/index.ts";
import { spliceXml } from "../xml/index.ts";

/** The paragraph an anchor stands for, by its part and token; null for any other block. */
function paragraphAt(
  state: DocState,
  anchor: AnchorId | null,
): { part: string; at: number } | null {
  if (anchor === null) return null;
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const at = bound.at.get(anchor);
  const story = at === undefined ? undefined : bound.stories[at.story]?.story;
  const source = at === undefined ? undefined : story?.blocks[at.block]?.source;
  return story === undefined || source?.k !== "p" ? null : { part: story.part, at: source.para.at };
}

/**
 * `state` with the author's own move that `reason` refuses an operation for written as a deletion and an insertion;
 * null where it refuses it for anything else.
 */
export function withMoveCut(
  state: DocState,
  reason: RefusalReason,
  stamp: TurnStamp,
): DocState | null {
  if (reason.code !== "unsafe_revision_shape" || reason.shape !== "span_crosses_move") return null;
  const p = paragraphAt(state, reason.anchor);
  const entry = revisionsOf(state.doc).entries.find(
    (e) =>
      e.kind === "move" &&
      e.shape === null &&
      ownStamp(stamp, e.author, e.date) &&
      (e.key === reason.rev ||
        (p !== null && e.elements.some((f) => f.part === p.part && f.para === p.at))),
  );
  const name = entry?.elements.find((f) => f.moveName !== null)?.moveName ?? null;
  const story = viewOf(state.doc).wdoc.stories.find((s) => s.part === entry?.part);
  if (entry === undefined || name === null || story === undefined) return null;
  const n = story.named;
  const halves = entry.elements.map((f) => f.el);
  const text = spliceXml(n.t.source, moveAsCut(n, name, halves));
  const r = replaceParts(state.doc, [{ part: story.part, text }]);
  return r.ok ? { ...state, doc: r.doc } : null;
}
