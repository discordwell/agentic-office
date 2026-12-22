// A line of the body moved whose paragraph holds a note, a picture or another object, which no new line can hold: in a
// direct save the paragraph itself goes to its place, with every edit of its line made in it where it stood
// (core/ops/paragraph-move.ts), as a table moved whole does (table-moved.ts).
import type { BaseView } from "./base.ts";
import { isSectionLine } from "./sections.ts";
import type { Entry, Seq } from "./seq.ts";

/** Whether a save without tracked changes takes the paragraph of this line elsewhere as it stands. */
export function canGoAsIs(view: BaseView, e: Entry): boolean {
  const a = e.base?.anchor;
  if (a === undefined || e.line.kind !== "block" || view.base.asItIs?.has(a) !== true) return false;
  // A floating object's own line is above its paragraph's, and would not go with it.
  return ![...(view.base.standsOn?.values() ?? [])].includes(a);
}

/** Whether this save takes the paragraph of the line at `k` to where the line stands: no row, and no section's end. */
export function goesAsIs(view: BaseView, seq: Seq, k: number): boolean {
  const e = seq.entries[k];
  if (view.tracked === true || e === undefined || !canGoAsIs(view, e)) return false;
  const [above, below] = [seq.entries[k - 1], seq.entries[k + 1]];
  if (above?.line.kind === "row" && below?.line.kind === "row") return false;
  return below === undefined || !isSectionLine(below.line);
}
