// Which of the copies' changes to one paragraph are written, in the copies' order, the file's own pending changes
// first. A character carries one deletion only, so two deletions of it cannot both show. Rules (the step's Log): the
// same change twice is written once; two insertions at one place, alone or after one same deletion, are written side
// by side, each under its author, the deletion once; any other overlap writes the first and leaves the other out
// whole; a change that touches the file's own pending change is left out. Every one of these is named.
import { isInsertion } from "./atoms.ts";
import type { Change } from "./changes.ts";
import { deletionOf, type Laid } from "./slots.ts";

/** whole: written; insertion: its insertion written beside another's same deletion; none: left out. */
export type Fate = "whole" | "insertion" | "none";

export interface Clash {
  readonly k: "same" | "beside" | "clash" | "pending";
  readonly change: Change;
  /** The change it meets: an earlier copy's, or null for the file's own pending change. */
  readonly other: Change | null;
}

const deletes = (c: Change): boolean => c.from < c.to;
const sameDeletion = (x: Change, y: Change): boolean => x.from === y.from && x.to === y.to;
const strictlyIn = (s: number, c: Change): boolean => c.from < s && s < c.to;
const overlap = (x: Change, y: Change): boolean => Math.max(x.from, y.from) < Math.min(x.to, y.to);

/** True when the change deletes or types inside the file's own pending change. */
function touchesFile(x: Change, file: Laid): boolean {
  const n = file.r.length;
  const fileDeletes = (i: number): boolean => {
    const a = file.r[i];
    return a !== undefined && deletionOf(a) !== null;
  };
  for (let i = x.from; i < Math.min(x.to, n); i++) if (fileDeletes(i)) return true;
  const pendingAt = (s: number): boolean =>
    (file.slots[s] ?? []).some((a) =>
      a.k === "split" ? a.p.mark !== null : a.chain.some(isInsertion),
    );
  for (let s = x.from + 1; s < Math.min(x.to, n + 1); s++) if (pendingAt(s)) return true;
  return x.slots.some((s) => fileDeletes(s - 1) && fileDeletes(s));
}

/** How the later change `x` stands to the earlier written `y`, or null when they do not meet. */
function meet(x: Change, y: Change): { fate: Fate; k: Clash["k"] } | null {
  if (
    sameDeletion(x, y) &&
    x.inserted === y.inserted &&
    (x.inserted === "" || x.slots.join() === y.slots.join())
  )
    return { fate: "none", k: "same" };
  if (deletes(x) && deletes(y) && sameDeletion(x, y))
    return x.inserted === "" ? { fate: "none", k: "clash" } : { fate: "insertion", k: "beside" };
  if (deletes(x) && deletes(y) && overlap(x, y)) return { fate: "none", k: "clash" };
  if (x.slots.some((s) => strictlyIn(s, y)) || y.slots.some((s) => strictlyIn(s, x)))
    return { fate: "none", k: "clash" };
  if (!deletes(x) && !deletes(y) && x.slots.some((s) => y.slots.includes(s)))
    return { fate: "whole", k: "beside" };
  return null;
}

/** The fate of each change of one paragraph, and the meetings the receipt names. */
export function resolve(
  changes: readonly Change[],
  file: Laid,
): { fates: Map<Change, Fate>; clashes: Clash[] } {
  const fates = new Map<Change, Fate>();
  const clashes: Clash[] = [];
  const written: Change[] = [];
  const order = [...changes].sort((a, b) => a.copy - b.copy || a.from - b.from);
  for (const x of order) {
    if (touchesFile(x, file)) {
      fates.set(x, "none");
      clashes.push({ k: "pending", change: x, other: null });
      continue;
    }
    let fate: Fate = "whole";
    for (const y of written) {
      if (y.copy === x.copy) continue;
      const m = meet(x, y);
      if (m === null) continue;
      clashes.push({ k: m.k, change: x, other: y });
      fate = m.fate;
      if (fate !== "whole") break;
    }
    fates.set(x, fate);
    if (fate !== "none") written.push(x);
  }
  return { fates, clashes };
}
