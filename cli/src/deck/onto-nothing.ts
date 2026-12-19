// Words that run past their box onto nothing: the piece draws no fill or outline that shows the box, and what runs
// past it meets no other piece's ink and stays on the slide. A viewer sees nothing wrong there, so on a piece no save
// changed (the deck's author's, as at ao open) its overflow is no ⚑ to answer (departs.ts).
import { intersect, isBackground } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import type { Box, Emu } from "@agentic-office/types";
import type { SlideFit } from "./drawn.ts";

/** The parts of `text` above and below `box`. */
function past(text: Box, box: Box): Box[] {
  const [top, bottom] = [box.y, box.y + box.h];
  const out: Box[] = [];
  if (text.y < top) out.push({ ...text, h: (top - text.y) as Emu });
  if (text.y + text.h > bottom)
    out.push({ ...text, y: bottom as Emu, h: (text.y + text.h - bottom) as Emu });
  return out;
}

/** Whether path `a` is `b` or holds it: a group and its members are one piece's kin. */
const within = (a: readonly number[], b: readonly number[]): boolean =>
  a.length <= b.length && a.every((x, i) => b[i] === x);

/** The pieces of a fitted slide whose words run past their box onto nothing. */
export function ontoNothing(deck: DeckModel, sf: SlideFit): Set<PieceModel> {
  const size = { cx: deck.size.cx, cy: deck.size.cy };
  const out = new Set<PieceModel>();
  for (const [p, path, e] of sf.all) {
    if (e === undefined || e.text === null || e.opaque || p.outline) continue;
    const parts = past(e.text, e.box);
    const on = parts.every((b) => b.y >= 0 && b.y + b.h <= size.cy);
    const others = sf.all.flatMap(([, q, f]) => {
      const kin = within(q, path) || within(path, q);
      return f === undefined || f.ink === null || kin || isBackground(f, size) ? [] : [f.ink];
    });
    if (parts.length > 0 && on && parts.every((b) => others.every((o) => intersect(b, o) === null)))
      out.add(p);
  }
  return out;
}
