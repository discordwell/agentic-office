// The most a line added one level down may stand at. A deck's lines set to a size of their own leave the level under
// them at its class's size, which may be the larger: a line added there is no larger than the line it is under, nor than
// the nearest line of its own level.
import { levelSize } from "../pml/index.ts";
import { attrOf } from "./el.ts";
import { levelOf, onRuns, paraText, type Para } from "./para.ts";
import type { BodyLoc } from "./units.ts";
import type { DeckWork } from "./work.ts";

/** The size in points a line of the body draws its words at: its first worded run's own, else its level's. */
function sizeOf(w: DeckWork, loc: BodyLoc, para: Para): number | null {
  const run = onRuns(para).items.find((x) => x.kind === "run" && x.text.trim() !== "");
  const own = run?.kind === "run" && run.rPr !== null ? attrOf(run.rPr, "sz") : undefined;
  return own === undefined ? levelSize(w.state.deck, loc.slide, loc.at, levelOf(para)) : Number(own) / 100;
}

/**
 * The most points a line added at `level` stands at, `above` and `below` the lines on each side of its place, the
 * nearest first; null for a line under no other.
 */
export function mostSize(
  w: DeckWork,
  loc: BodyLoc,
  level: number,
  above: readonly Para[],
  below: readonly Para[],
): number | null {
  const worded = (p: Para): boolean => paraText(p).trim() !== "";
  const under = above.find((p) => worded(p) && levelOf(p) < level);
  if (under === undefined) return null;
  const beside = [...above, ...below].find((p) => worded(p) && levelOf(p) === level);
  const sizes = [under, ...(beside === undefined ? [] : [beside])].map((p) => sizeOf(w, loc, p));
  return sizes.reduce((a, b) => (a === null || b === null ? (a ?? b) : Math.min(a, b)), null);
}
