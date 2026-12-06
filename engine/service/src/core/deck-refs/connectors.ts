// The connectors holder: a connector's a:stCxn and a:endCxn name the ids of the pieces it joins. A piece deleted
// while a connector that stays is attached to it refuses with connected_piece, which lists the connectors so the
// call can delete them too; none is ever rerouted.
import type { AnchorId } from "@agentic-office/types";
import type { PieceModel } from "../pml/index.ts";
import {
  inSlide,
  NOTHING,
  type DeckReferenceHolder,
  type HolderContext,
  type HolderResult,
  type SlideChange,
} from "./holders.ts";

function connectors(pieces: readonly PieceModel[]): PieceModel[] {
  return pieces.flatMap((p) => [...(p.kind === "connector" ? [p] : []), ...connectors(p.children)]);
}

function rewrite(ctx: HolderContext, change: SlideChange): HolderResult {
  if (change.deleted.length === 0) return NOTHING;
  const gone = new Set(change.deleted.flatMap((d) => d.ids));
  for (const d of change.deleted) {
    const attached = connectors(change.slide.pieces).filter(
      (c) =>
        !gone.has(c.fileId) &&
        (d.ids.includes(c.connector?.start ?? -1) || d.ids.includes(c.connector?.end ?? -1)),
    );
    if (attached.length > 0)
      return {
        ok: false,
        reason: {
          code: "connected_piece",
          anchor: d.anchor,
          connectors: attached.flatMap((c): AnchorId[] => {
            const a = ctx.anchorOfId(c.fileId);
            return a === null ? [] : [a];
          }),
        },
      };
  }
  return NOTHING;
}

export const CONNECTORS: DeckReferenceHolder = inSlide("connectors", ["piece_deleted"], rewrite);
