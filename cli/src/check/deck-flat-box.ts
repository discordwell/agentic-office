// A piece that its layout places and that a script gave one measure of its own, as python-pptx's `title.width = …`
// does: the file then states its whole place, with 0 for the rest of it. Its words run out of a box with no height in
// the slide's corner, and no text size mends that.
import type { StillFault } from "@agentic-office/service/ao/found";
import type { Slide } from "@agentic-office/deck/found/drawn-slide";

const RUNS = /^its words run [\d.]+ in past (?:their box|the slide's \w+ edge)$/u;

/** The fault of such a piece with what mends it; null for any other. */
export function flatBox(s: Slide | null, f: StillFault): StillFault | null {
  const path = s?.at.get(f.key.split(">")[0] ?? "");
  const [piece] = s?.fit.all.find(([, at]) => at === path) ?? [];
  if (path === undefined || piece == null || piece.placeholder == null || piece.box.h !== 0 || !RUNS.test(f.seen)) return null;
  return { ...f, seen: "its box is 0 in high, so its words stand outside it", fix: "set its left, top, width and height, all four: a script that sets one of them on a piece that its layout places leaves the others at 0" };
}
