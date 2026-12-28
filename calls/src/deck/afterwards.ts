// What a call asks of what no line of the folder holds, a diagram's words and the deck's comments, written onto the file
// its other edits gave.
import { DEFAULT_LIMITS, openPackage, savePackage } from "@agentic-office/service/core";
import { writeDeckComment } from "@agentic-office/service/core/deck-comments";
import { writeDiagramPoint } from "@agentic-office/service/core/deck-diagrams";
import { readDeck, type PieceModel } from "@agentic-office/service/core/pml";
import { faultSaid } from "../said.ts";
import type { ChangeOptions, Refusal } from "../types.ts";
import type { Written } from "./edits.ts";

function shapeIn(pieces: readonly PieceModel[], id: number | null): PieceModel | undefined {
  return pieces.find((p) => p.fileId === id) ?? pieces.flatMap((p) => shapeIn(p.children, id) ?? [])[0];
}

export type Afterwards =
  /** `remarks`: each comment and answer that an edit made or changed, by its id. */
  | { readonly ok: true; readonly bytes: Uint8Array; readonly remarks: ReadonlyMap<string, number> }
  | { readonly ok: false; readonly refused: readonly Refusal[] };

export function madeAfterwards(bytes: Uint8Array, { comments, diagrams }: Written, { author, now = new Date() }: ChangeOptions): Afterwards {
  const remarks = new Map<string, number>();
  if (comments.length + diagrams.length === 0) return { ok: true, bytes, remarks };
  const failed = (edit: number | null, code: string, said: string): Afterwards => ({ ok: false, refused: [{ edit, code, said }] });
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) return failed(null, "check_failed", faultSaid("the deck does not read back"));
  let { doc } = opened;
  for (const { edit, line, text } of diagrams) {
    const slide = deck.model.slides.find((s) => s.key === line.slideId);
    const piece = slide === undefined ? undefined : shapeIn(slide.pieces, line.shape);
    const made = piece === undefined ? null : writeDiagramPoint(doc, piece, line.point ?? "", text);
    if (made === null || !made.ok)
      return made?.why === "drawn_otherwise"
        ? failed(edit, "diagram_fixed", "The picture of the diagram that the file keeps shows other words than its data there, so the words are left as they are.")
        : failed(edit, "check_failed", faultSaid(made === null ? "the diagram is gone" : made.detail));
    doc = made.doc;
  }
  for (const { edit, op } of comments) {
    const made = writeDeckComment(doc, deck.model, op, { author, now });
    if (!made.ok)
      return made.why === "older_kind"
        ? failed(edit, "comment_kind", "The deck's comments are of the kind that PowerPoint wrote before 2021, which has no settled one: `answer` it, or take it out with `uncomment`.")
        : failed(edit, "check_failed", faultSaid(made.detail));
    doc = made.doc;
    remarks.set(made.id ?? (op.op === "comment" ? "" : op.id), edit);
  }
  return { ok: true, bytes: savePackage(doc), remarks };
}
