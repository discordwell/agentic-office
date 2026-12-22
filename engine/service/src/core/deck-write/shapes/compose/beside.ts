// Whether the chips of a part laid tight stand at the end of their cards' first lines, where they take no height: every
// one or none, as cards side by side read as one set.
import { chipBox, openingOf, openingPt, type Frame, type Look } from "./card.ts";
import { IN } from "./looks.ts";
import type { Piece } from "./pieces.ts";
import { lineWidth, ONE_LINE } from "./widths.ts";

/** The space between a first line and the chip at its end. */
const BEFORE_CHIP = 0.15 * IN;

/** Whether every chip of a tight part stands at the end of its card's first line, which each leaves room for. */
export function chipsBeside(pieces: readonly Piece[], looks: readonly Look[], frames: readonly Frame[], cell: number, face: string): boolean {
  const chipped = pieces.flatMap((q, i) => (frames[i]?.chip ? [{ q, look: looks[i] as Look, f: frames[i] as Frame }] : []));
  return (
    chipped.length > 0 &&
    chipped.every(({ q, look, f }) => {
      const first = openingOf(q.s, q.slots);
      if (!look.tight || look.side > 0 || first === null || first === "label") return false;
      const said = first === "text" ? q.s.paragraphs[0]?.text : q.slots[first]?.text;
      const line = lineWidth(face, said ?? "", { bold: first !== "text", pt: openingPt(first, look) });
      const chip = chipBox(look.k, lineWidth(face, q.slots.chip?.text ?? "", { bold: true, pt: 100 })).w;
      return f.lead + line / ONE_LINE + BEFORE_CHIP + chip <= cell - f.left - f.right;
    })
  );
}
