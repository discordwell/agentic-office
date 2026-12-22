// The pictures a deck's layouts draw on their slides beside the placeholders, a logo most of all, and the groups that
// hold a picture or a drawn outline, as a logo made of shapes is. One picture drawn on several layouts is one entry, as
// a person changes it: once, for every slide that shows it. A master's own pictures are its pieces (master-pieces.ts).
import type { AnchorId, OpId, PartName, ProposalId } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import { partKey } from "../opc/index.ts";
import type { DeckModel, PieceModel } from "../pml/index.ts";

export interface PicturePlace {
  readonly part: PartName;
  /** The label of the master whose layout it is, and the layout's name. */
  readonly master: string;
  readonly layout: string;
  readonly piece: PieceModel;
}
export interface DrawnPicture {
  readonly anchor: AnchorId;
  readonly name: string;
  readonly alt: string;
  readonly at: readonly PicturePlace[];
}

const CUSTOM: ReadonlySet<string | null> = new Set(["custom"]);
const drawsPicture = (p: PieceModel): boolean =>
  p.picture !== null || (p.kind === "group" && p.children.some((c) => drawsPicture(c) || CUSTOM.has(c.geometry)));

/** What makes two one picture: their images, or a group's shapes. */
const imageOf = (p: PieceModel): string =>
  p.kind === "group" ? `(${p.children.map(imageOf).join(" ")})` : (p.picture?.media ?? `${p.kind} ${p.geometry ?? ""}`);

export function drawnPictures(deck: DeckModel): DrawnPicture[] {
  const { cx, cy } = deck.size;
  const by = new Map<string, PicturePlace[]>();
  for (const m of deck.masters)
    for (const l of m.layouts)
      for (const piece of l.shapes) {
        const b = piece.box;
        const seen = !piece.hidden && !piece.alternate && b.x < cx && b.y < cy && b.x + b.w > 0 && b.y + b.h > 0;
        if (piece.placeholder !== null || !seen || !drawsPicture(piece)) continue;
        const key = imageOf(piece);
        by.set(key, [...(by.get(key) ?? []), { part: l.part, master: m.label, layout: l.name, piece }]);
      }
  const issued = new Set<AnchorId>();
  return [...by.values()].flatMap((at) => {
    const [first] = at;
    if (first === undefined) return [];
    const key = `picture:${partKey(first.part)}\u0000${first.piece.fileId}`;
    const anchor = mintForOp(key as ProposalId, 0 as OpId, 0, issued);
    issued.add(anchor);
    return [{ anchor, name: first.piece.name, alt: at.find((x) => (x.piece.alt ?? "") !== "")?.piece.alt ?? "", at }];
  });
}
