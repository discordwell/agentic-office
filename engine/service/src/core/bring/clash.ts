// Which of the copies' changes to one paragraph are written, in the copies' order, the file's own pending changes
// first. A character carries one deletion only, so two deletions of it cannot both show. Rules (the step's Log): the
// same change twice is written once; two insertions at one place, alone or after one same deletion, are written side
// by side, each under its author, the deletion once; an insertion inside words another change deletes is written
// inside that deletion, as Word writes a deletion over another author's insertion, so that both stand and Accept or
// Reject of either gives its own words; any other overlap writes the first and leaves the other's words in a comment
// under its own author and date on the words both change, which the folder can turn into that change later. Every
// one of these is named.
import { isInsertion, type Atom } from "./atoms.ts";
import type { Change } from "./changes.ts";
import { deletionOf, type Laid } from "./slots.ts";

/** whole: written; insertion: its insertion written beside another's same deletion; none: left out. */
export type Fate = "whole" | "insertion" | "none";

/** The places, from and to, around the words a left-out change's comment sits on, and whose change it clashes with. */
export interface Noted {
  readonly from: number;
  readonly to: number;
  readonly by: string;
}

export interface Clash {
  readonly k: "same" | "beside" | "clash" | "pending" | "inside";
  readonly change: Change;
  /** The change it meets: an earlier copy's, or null for the file's own pending change. */
  readonly other: Change | null;
  /** For a left-out change whose words go in a comment: where the comment sits; else null. */
  readonly noted: Noted | null;
}

const deletes = (c: Change): boolean => c.from < c.to;
const sameDeletion = (x: Change, y: Change): boolean => x.from === y.from && x.to === y.to;
const strictlyIn = (s: number, c: Change): boolean => c.from < s && s < c.to;
const overlap = (x: Change, y: Change): boolean => Math.max(x.from, y.from) < Math.min(x.to, y.to);
/** A change of words alone: no move half, no new paragraph. */
const plain = (c: Change): boolean => c.links.size === 0;
/** Words a comment can say and a later save can write back as characters: no tab, break, note or field. */
const SAYABLE = /^[^\t\n\u2011\u00ad⟦⟧¶]*$/u;

/**
 * Where the comment of a change left out beside `y` sits, or beside the file's own deletion of its words (null), or
 * null when its words cannot be said in one.
 */
function notedOf(x: Change, file: Laid, y: Change | null): Noted | null {
  const n = file.r.length;
  if (!plain(x) || !deletes(x) || x.to > n || !SAYABLE.test(x.deleted) || !SAYABLE.test(x.inserted))
    return null;
  for (let i = x.from; i < x.to; i++) {
    const a = file.r[i];
    if (a?.k !== "char" || a.code || a.result === true) return null;
  }
  let from = Math.min(x.from, y?.from ?? n);
  let to = Math.max(x.to, Math.min(y?.to ?? 0, n));
  // The file's own deletion the change meets, whole.
  const fileDeletes = (a: Atom | undefined): boolean => a !== undefined && deletionOf(a) !== null;
  while (from > 0 && fileDeletes(file.r[from - 1])) from--;
  while (to < n && fileDeletes(file.r[to])) to++;
  const struck = file.r.slice(x.from, x.to).find(fileDeletes);
  const by = y?.author ?? (struck === undefined ? undefined : deletionOf(struck)?.rev?.author);
  return by === undefined ? null : { from, to, by };
}

/** How a change meets the file's own pending change: deletes words it deletes, sits inside it, or neither. */
function meetsFile(x: Change, file: Laid): "overlap" | "inside" | "split" | null {
  const n = file.r.length;
  const fileDeletes = (i: number): boolean => {
    const a = file.r[i];
    return a !== undefined && deletionOf(a) !== null;
  };
  for (let i = x.from; i < Math.min(x.to, n); i++) if (fileDeletes(i)) return "overlap";
  let met: "inside" | "split" | null = null;
  for (let s = x.from + 1; s < Math.min(x.to, n + 1); s++)
    for (const a of file.slots[s] ?? []) {
      if (a.k === "split" && a.p.mark !== null) return "split";
      if ((a.k === "char" || a.k === "item") && a.chain.some(isInsertion)) met = "inside";
    }
  if (met !== null) return plain(x) ? met : "split";
  const within = x.slots.some((s) => {
    const [l, r] = [file.r[s - 1], file.r[s]];
    const [dl, dr] = [
      l === undefined ? null : deletionOf(l),
      r === undefined ? null : deletionOf(r),
    ];
    return dl !== null && dr !== null;
  });
  return within ? (plain(x) ? "inside" : "split") : null;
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
  // One types inside words the other deletes; the typist's change deletes nothing (it would overlap).
  if (x.slots.some((s) => strictlyIn(s, y)) || y.slots.some((s) => strictlyIn(s, x)))
    return plain(x) && plain(y) ? { fate: "whole", k: "inside" } : { fate: "none", k: "clash" };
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
    const withFile = meetsFile(x, file);
    if (withFile === "overlap" || withFile === "split") {
      fates.set(x, "none");
      const noted = withFile === "overlap" ? notedOf(x, file, null) : null;
      clashes.push({ k: "pending", change: x, other: null, noted });
      continue;
    }
    if (withFile === "inside") clashes.push({ k: "inside", change: x, other: null, noted: null });
    let fate: Fate = "whole";
    for (const y of written) {
      if (y.copy === x.copy) continue;
      const m = meet(x, y);
      if (m === null) continue;
      const noted = m.k === "clash" ? notedOf(x, file, y) : null;
      clashes.push({ k: m.k, change: x, other: y, noted });
      fate = m.fate;
      if (fate !== "whole") break;
    }
    fates.set(x, fate);
    if (fate !== "none") written.push(x);
  }
  return { fates, clashes };
}
