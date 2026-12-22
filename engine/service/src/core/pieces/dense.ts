// Pieces packed so tight their words are small: a slide deck.shapes composed whose text came out under the deck's floor
// (house.ts): SMALLEST_BODY_PT, the smallest body text a starter sets (its cover kicker, its body levels run 24, 20),
// or the least the deck's own cards take. The fix is fewer pieces a slide: split it, or drop a row.
import type { PieceModel, SlideModel } from "../pml/index.ts";
import type { LookFlag } from "./look.ts";

/** In points: composed text under this reads small on a slide 7.5 in high (house.ts gives the deck its own). */
export const SMALLEST_BODY_PT = 14;
/** The groups deck.shapes names: our own composed pieces. */
export const COMPOSED: ReadonlySet<string> = new Set(["Pieces", "Timeline"]);

/** The size most of a group's words are set at, in hundredths of a point; null when none sets one. */
function wordsSize(group: PieceModel): number | null {
  const chars = new Map<number, number>();
  const visit = (ps: readonly PieceModel[]): void => {
    for (const p of ps) {
      for (const r of p.text?.paragraphs.flatMap((x) => x.runs) ?? [])
        if (r.kind === "text" && r.props.size !== undefined)
          chars.set(r.props.size, (chars.get(r.props.size) ?? 0) + r.text.trim().length);
      visit(p.children);
    }
  };
  visit(group.children);
  const [most] = [...chars].sort((a, b) => b[1] - a[1] || a[0] - b[0]);
  return most === undefined ? null : most[0];
}

/** The first composed group on the slide whose words are set under `floor` points, by its index. */
export function densePieces(
  slide: SlideModel,
  floor: number,
): { readonly index: number; readonly flag: LookFlag } | null {
  for (const [index, p] of slide.pieces.entries()) {
    if (p.kind !== "group" || !COMPOSED.has(p.name) || p.hidden) continue;
    const size = wordsSize(p);
    if (size !== null && size < floor * 100)
      return { index, flag: { flag: "dense_pieces", pt: size / 100, floor } };
  }
  return null;
}
