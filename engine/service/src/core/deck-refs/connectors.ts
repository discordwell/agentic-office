// The connectors holder: a connector's a:stCxn and a:endCxn name the ids of the pieces it joins. A piece deleted while a
// connector that stays is glued to it takes that end's glue with it, as PowerPoint does: the connector stays where it
// is drawn, its end joined to nothing. Which of two pieces with one id an end is glued to is told by where it is drawn.
import { joinedOn, stoodOf, type Tie } from "../connect/index.ts";
import type { PieceModel } from "../pml/index.ts";
import { A, kid, P } from "../pml/xml.ts";
import { inSlide, NOTHING, type DeckReferenceHolder, type HolderContext, type HolderResult, type SlideChange } from "./holders.ts";

const withMembers = (p: PieceModel): PieceModel[] => [p, ...p.children.flatMap(withMembers)];

function rewrite(_: HolderContext, { deleted, slide, t }: SlideChange): HolderResult {
  if (deleted.length === 0) return NOTHING;
  const gone = new Set(deleted.flatMap((d) => withMembers(d.piece)));
  const glueIn = (c: PieceModel, local: "stCxn" | "endCxn"): number[] => {
    const nv = kid(t, c.src.token, "nvCxnSpPr", P);
    const props = nv === undefined ? undefined : kid(t, nv, "cNvCxnSpPr", P);
    const glue = props === undefined ? undefined : kid(t, props, local, A);
    return glue === undefined ? [] : [glue];
  };
  const loose = (tie: Tie | null): boolean => tie !== null && gone.has(tie.on.piece);
  const edits = joinedOn(stoodOf(slide.pieces))
    .filter(({ c }) => !gone.has(c.piece))
    .flatMap(({ c, start, end }) => [
      ...(loose(start) ? glueIn(c.piece, "stCxn") : []),
      ...(loose(end) ? glueIn(c.piece, "endCxn") : []),
    ])
    .map((remove) => ({ remove }));
  return { ok: true, edits, removed: [], said: [] };
}

export const CONNECTORS: DeckReferenceHolder = inSlide("connectors", ["piece_deleted"], rewrite);
