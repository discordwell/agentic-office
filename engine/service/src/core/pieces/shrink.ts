// A stored shrink that draws a box's words smaller than a reader takes in: a body or content placeholder's words
// under 18 pt, the floor Microsoft's accessibility guidance gives slide text, any other box's under 12 pt,
// small_type's floor. PowerPoint draws a file at its stored scale until someone edits the box, so a shrink the text no
// longer needs stays, such as one kept after its slide was split.
import { effectiveRun, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";

const BODY_FLOOR = 18;
const OTHER_FLOOR = 12;
const BODIES: ReadonlySet<string> = new Set(["body", "obj"]);

export interface SmallShrink {
  /** The stored scale, in percent. */
  readonly pct: number;
  /** The smallest size its words are drawn at, in points to one decimal. */
  readonly pt: number;
}

/** The box's stored shrink when it draws the box's smallest words under their floor; null otherwise. */
export function smallShrink(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  path: readonly number[],
): SmallShrink | null {
  const a = p.text?.bodyPr.autofit;
  if (a?.kind !== "shrink" || a.fontScale === null || a.fontScale >= 100) return null;
  let smallest = Number.POSITIVE_INFINITY;
  for (const [i, para] of (p.text?.paragraphs ?? []).entries())
    for (const [j, r] of para.runs.entries())
      if (r.kind === "text" && r.text.trim() !== "")
        smallest = Math.min(smallest, effectiveRun(deck, slide, { piece: path }, i, j).sizePt);
  if (!Number.isFinite(smallest)) return null;
  const pt = Math.round(smallest * a.fontScale) / 100;
  const body = p.placeholder !== null && BODIES.has(p.placeholder.type);
  return pt < (body ? BODY_FLOOR : OTHER_FLOOR)
    ? { pct: a.fontScale, pt: Math.round(pt * 10) / 10 }
    : null;
}
