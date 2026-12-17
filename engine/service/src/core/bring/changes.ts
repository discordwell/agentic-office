// A copy's new atoms in one paragraph, as the changes its reviewer made: a run of characters one revision deletes,
// with that author's insertions at its ends or inside it (a rewrite: one deletion and one insertion), or an insertion
// alone. A deleted last paragraph mark belongs to the deletion that reaches it. Marks are no change: they go with
// their comment.
import { isInsertion, type Atom, type Rev, type Wrap } from "./atoms.ts";
import type { Laid, UnitEdits } from "./slots.ts";

export interface Change {
  /** Its copy's index, and the file's unit it lands in. */
  readonly copy: number;
  readonly unit: number;
  readonly author: string;
  readonly date: string;
  readonly kind: Rev["kind"];
  /** The characters it deletes, [from, to); to is the count of characters plus one when it deletes the last mark. */
  readonly from: number;
  readonly to: number;
  /** The places its inserted atoms sit in. */
  readonly slots: readonly number[];
  readonly deleted: string;
  readonly inserted: string;
  /** The keys of the copy's revision elements it is written from. */
  readonly wraps: ReadonlySet<string>;
  /** Its deletion of the last paragraph mark, as the copy dates it, or null. */
  readonly mark: Rev | null;
}

const stamp = (r: Rev): string => `${r.author}\u0000${r.date}`;
const words = (a: Atom): string =>
  a.k === "char" ? (a.code ? "" : a.ch) : a.k === "item" ? a.key : a.k === "split" ? "¶" : "";

/** The innermost insertion an atom sits in: a w:ins or w:moveTo, or an inserted paragraph mark's. */
function insertionOf(a: Atom): { rev: Rev; key: string } | null {
  if (a.k === "split") return a.p.mark === null ? null : { rev: a.p.mark, key: `split:${a.p.at}` };
  const w = a.chain.findLast(isInsertion);
  return w?.rev == null ? null : { rev: w.rev, key: w.key };
}

interface Draft {
  author: string;
  date: string;
  kind: Rev["kind"];
  from: number;
  to: number;
  slots: number[];
  deleted: string;
  inserted: string;
  wraps: Set<string>;
  mark: Rev | null;
}

/** The deletions: runs of characters one author and date delete, the last mark joined to the run that reaches it. */
function deletions(e: UnitEdits, file: Laid, mark: Rev | null): Draft[] {
  const out: Draft[] = [];
  e.dels.forEach((w: Wrap | null, i) => {
    if (w?.rev == null) return;
    const last = out.at(-1);
    const ch = words(file.r[i] as Atom);
    if (
      last !== undefined &&
      last.to === i &&
      `${last.author}\u0000${last.date}` === stamp(w.rev)
    ) {
      last.to = i + 1;
      last.deleted += ch;
      last.wraps.add(w.key);
    } else
      out.push({
        ...w.rev,
        from: i,
        to: i + 1,
        slots: [],
        deleted: ch,
        inserted: "",
        wraps: new Set([w.key]),
        mark: null,
      });
  });
  if (mark !== null) {
    const n = file.r.length;
    const last = out.at(-1);
    if (last !== undefined && last.to === n && `${last.author}\u0000${last.date}` === stamp(mark)) {
      last.to = n + 1;
      last.mark = mark;
      last.deleted += "¶";
    } else
      out.push({
        ...mark,
        from: n,
        to: n + 1,
        slots: [],
        deleted: "¶",
        inserted: "",
        wraps: new Set(),
        mark,
      });
  }
  return out;
}

/** The changes of one copy in one unit. `mark`: the copy's deletion of the last paragraph mark the file keeps. */
export function changesOf(
  copy: number,
  unit: number,
  e: UnitEdits,
  file: Laid,
  mark: Rev | null,
): Change[] {
  const drafts = deletions(e, file, mark);
  const alone: Draft[] = [];
  e.added.forEach((placed, s) => {
    for (const { atom } of placed) {
      const ins = insertionOf(atom);
      if (ins === null) continue;
      const host =
        drafts.find(
          (d) =>
            d.from <= s &&
            s <= Math.min(d.to, file.r.length) &&
            `${d.author}\u0000${d.date}` === stamp(ins.rev),
        ) ??
        alone.find((d) => d.slots.includes(s) && `${d.author}\u0000${d.date}` === stamp(ins.rev));
      const into = host ?? {
        ...ins.rev,
        from: s,
        to: s,
        slots: [],
        deleted: "",
        inserted: "",
        wraps: new Set<string>(),
        mark: null,
      };
      if (host === undefined) alone.push(into);
      if (!into.slots.includes(s)) into.slots.push(s);
      into.inserted += words(atom);
      into.wraps.add(ins.key);
    }
  });
  return [...drafts, ...alone]
    .sort((a, b) => a.from - b.from || a.to - b.to)
    .map((d) => ({ ...d, copy, unit }));
}
