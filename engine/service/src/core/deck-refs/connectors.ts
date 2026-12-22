// The connectors holder: a connector's a:stCxn and a:endCxn name the ids of the pieces it joins. A piece deleted while a
// connector that stays is glued to it takes that end's glue with it, as PowerPoint does: the connector stays where it
// is drawn, its end joined to nothing. Which of two pieces with one id an end is glued to is told by where it is drawn.
import type { AnchorId } from "@agentic-office/types";
import { joinedOn, stoodOf, type Tie } from "../connect/index.ts";
import type { PieceModel } from "../pml/index.ts";
import { A, kid, P } from "../pml/xml.ts";
import { inSlide, NOTHING, type DeckReferenceHolder, type DeletedPiece, type HolderContext, type HolderResult, type SlideChange } from "./holders.ts";

const withMembers = (p: PieceModel): PieceModel[] => [p, ...p.children.flatMap(withMembers)];

function rewrite(ctx: HolderContext, { deleted, slide, t }: SlideChange): HolderResult {
  if (deleted.length === 0) return NOTHING;
  const owner = new Map(deleted.flatMap((d) => withMembers(d.piece).map((p) => [p, d] as const)));
  const stays = new Set(slide.pieces.flatMap(withMembers).filter((p) => !owner.has(p)).map((p) => p.fileId));
  // An end glued to a group by the group's own number is tied to no piece: the number says what it named.
  const lostBy = (tie: Tie | null, id: number | null): DeletedPiece | undefined =>
    tie !== null ? owner.get(tie.on.piece) : id === null || stays.has(id) ? undefined : deleted.find((d) => d.ids.includes(id));
  const glueIn = (c: PieceModel, local: "stCxn" | "endCxn"): number[] => {
    const nv = kid(t, c.src.token, "nvCxnSpPr", P);
    const props = nv === undefined ? undefined : kid(t, nv, "cNvCxnSpPr", P);
    const glue = props === undefined ? undefined : kid(t, props, local, A);
    return glue === undefined ? [] : [glue];
  };
  const lost = joinedOn(stoodOf(slide.pieces))
    .filter(({ c }) => !owner.has(c.piece))
    .flatMap(({ c: { piece }, start, end }) =>
      ([["stCxn", start, piece.connector?.start], ["endCxn", end, piece.connector?.end]] as const).flatMap(([local, tie, id]) => {
        const by = lostBy(tie, id ?? null);
        return by === undefined ? [] : glueIn(piece, local).map((remove) => ({ remove, piece, by: by.anchor }));
      }),
    );
  const removed = lost.flatMap(({ piece, by }) => {
    const anchor = ctx.anchorOfId(piece.fileId);
    return anchor === null ? [] : [joinLost(anchor, by)];
  });
  return { ok: true, edits: lost.map(({ remove }) => ({ remove })), removed: [...new Set(removed)], said: [] };
}

/** What a receipt says went with a deleted piece: its join with a connector that stays. */
const joinLost = (connector: AnchorId, piece: AnchorId): string => `the join of connector {${connector}} with {${piece}}`;

export const CONNECTORS: DeckReferenceHolder = inSlide("connectors", ["piece_deleted"], rewrite);
