// Why a drawing shows words fit that run out in PowerPoint: Cambria's place is taken by Caladea where it is not there,
// and the Caladea that Debian and Ubuntu install is narrower (core/fit/fonts.ts). Whoever looks at such a drawing takes
// the line for wrong.
import type { Finding } from "@agentic-office/service/ao/check";
import { effectiveRun, type DeckModel } from "@agentic-office/service/core/pml";
import type { StillFault } from "@agentic-office/service/ao/found";
import { ownOf } from "./deck-once.ts";
import type { Slide } from "@agentic-office/deck/found/drawn-slide";

const RUNS = /^its words run [\d.]+ in past /u;

function isInCambria(deck: DeckModel, s: Slide, anchor: string): boolean {
  const path = s.at.get(anchor);
  const [piece] = s.fit.all.find(([, at]) => at === path) ?? [];
  if (path === undefined || piece === undefined) return false;
  const runs = piece.text?.paragraphs.flatMap((p, k) => p.runs.flatMap((r, n) => (r.kind === "text" && r.text.trim() !== "" ? [[k, n] as const] : []))) ?? [];
  return runs.some(([k, n]) => effectiveRun(deck, s.fit.slide, { piece: path }, k, n).face.toLowerCase() === "cambria");
}

/** The finding, with why a drawing may not show it. `f`: the fault it was made of, on `s`. */
export function besideDrawing(said: Finding, f: StillFault, s: Slide | null, deck: DeckModel | undefined): Finding {
  if (!RUNS.test(f.seen) || s === null || deck === undefined || !isInCambria(deck, s, ownOf(f))) return said;
  return { ...said, seen: `${said.seen}, in Cambria's own widths: the Caladea that Debian and Ubuntu draw in its place is narrower, so a drawing made there may show them fit` };
}
