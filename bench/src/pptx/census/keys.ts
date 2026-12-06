// Census keys: a unit by its slide's place in p:sldIdLst and its spTree path, never by a shape id, a part name or a
// relationship id, which writers renumber.
import type { PieceRead } from "../reader/index.ts";

export const slideKey = (slide: number): string => `s${slide + 1}`;
export const pieceKey = (slide: number, path: readonly number[]): string =>
  `${slideKey(slide)}/${path.join(".")}`;

/** Every piece with its path, members of groups after their group, in spTree order. */
export function walkPieces(
  pieces: readonly PieceRead[],
  base: readonly number[] = [],
): { path: number[]; piece: PieceRead }[] {
  return pieces.flatMap((piece, i) => {
    const path = [...base, i];
    return [{ path, piece }, ...walkPieces(piece.children, path)];
  });
}

/** Shape id to census key, for a slide's timing and connectors; an id two pieces share resolves to neither. */
export function idsToKeys(
  slide: number,
  pieces: readonly PieceRead[],
): ReadonlyMap<number, string> {
  const out = new Map<number, string>();
  const twice = new Set<number>();
  for (const { path, piece } of walkPieces(pieces)) {
    if (out.has(piece.id)) twice.add(piece.id);
    out.set(piece.id, pieceKey(slide, path));
  }
  for (const id of twice) out.set(id, `duplicate id`);
  return out;
}
