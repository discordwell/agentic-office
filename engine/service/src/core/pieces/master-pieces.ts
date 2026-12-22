// The pieces a slide master holds beside its placeholders, which every slide whose layout shows them draws, each with
// an anchor. A master is no slide, so the anchor map has no entry for it: a master piece's anchor is made of its part,
// its shape id and its name, so every read of one file gives the same ones, and a move or a new alt text keeps them.
import type { AnchorId, OpId, ProposalId } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import { partKey } from "../opc/index.ts";
import type { DeckModel, MasterModel, PieceModel } from "../pml/index.ts";

export interface MasterPiece {
  readonly master: MasterModel;
  readonly piece: PieceModel;
  readonly anchor: AnchorId;
}

/** Each master's own pieces, master by master, from back to front. */
export function masterPieces(deck: DeckModel): MasterPiece[] {
  const issued = new Set<AnchorId>();
  const seen = new Map<string, number>();
  return deck.masters.flatMap((master) =>
    master.shapes.map((piece) => {
      const key = `master:${partKey(master.part)}\u0000${piece.fileId}\u0000${piece.name}`;
      const nth = seen.get(key) ?? 0;
      seen.set(key, nth + 1);
      const anchor = mintForOp(key as ProposalId, 0 as OpId, nth, issued);
      issued.add(anchor);
      return { master, piece, anchor };
    }),
  );
}
