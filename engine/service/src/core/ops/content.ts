// What deleting a paragraph may not take: a unit, a section break, a note's own number, or a pending move. Deleting a
// table row or column takes the same test for every paragraph it holds. Another person's pending change is no reason
// to refuse: their insertion takes our deletion inside it and their deletion stays theirs. Atoms but a note's own
// number go into the deletion as Word writes them, a note reference too, whose note Accept takes, and a comment's
// markers stay where they are with its reference run deleted.
import type { RefusalReason } from "@agentic-office/contracts";
import { present } from "../projection/present.ts";
import type { Piece, Revision, WPara } from "../wml/index.ts";
import type { Context, Target } from "./targets.ts";

const MOVES = new Set<Revision["kind"]>(["moveFrom", "moveTo"]);

/** Every revision a paragraph's content carries. */
function revisionsIn(pieces: readonly Piece[]): Revision[] {
  return pieces.flatMap((p): Revision[] => {
    if (p.k === "mark") return [];
    if (p.k === "link") return revisionsIn(p.children);
    if (p.k === "control") return [...p.revs, ...revisionsIn(p.children)];
    if (p.k === "field") return [...p.revs, ...revisionsIn(p.result)];
    return [...p.revs];
  });
}

/** A note's own number, which a deletion may not take: without it the note has none. */
function ownNumber(pieces: readonly Piece[], wdoc: Context["wdoc"]): string[] {
  return pieces.flatMap((p): string[] => {
    if (p.k === "object" && p.note?.own === true) return [present([p], wdoc).text];
    if (p.k === "link" || p.k === "control") return ownNumber(p.children, wdoc);
    return p.k === "field" ? ownNumber(p.result, wdoc) : [];
  });
}

/**
 * What deleting the paragraph would take that it may not: a unit, a section break, a note's number, a pending move.
 * `breakGoes`: the batch deletes its section break's line too.
 */
export function contentProblem(
  c: Context,
  t: Target,
  para: WPara,
  breakGoes = false,
): RefusalReason | null {
  if (para.sect >= 0 && !breakGoes)
    return { code: "protected_part", anchor: t.anchor, part: "section_properties" };
  const unit = present(para.pieces, c.wdoc).units[0];
  if (unit !== undefined)
    return { code: "opaque_target", anchor: t.anchor, construct: unit.construct };
  const atoms = ownNumber(para.pieces, c.wdoc);
  if (atoms.length > 0) return { code: "would_drop_atom", anchor: t.anchor, atoms, how: "missing" };
  const revs = [para.mark, ...revisionsIn(para.pieces)];
  if (revs.some((r) => r !== null && MOVES.has(r.kind)))
    return { code: "unsafe_revision_shape", anchor: t.anchor, shape: "span_crosses_move" };
  return null;
}
