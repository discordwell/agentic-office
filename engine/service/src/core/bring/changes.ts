// A copy's new atoms in one paragraph, as the changes its reviewer made: a run of characters one revision deletes,
// with that author's insertions at its ends or inside it (a rewrite: one deletion and one insertion), or an insertion
// alone. A deleted last paragraph mark belongs to the deletion that reaches it. Marks are no change: they go with
// their comment, or a move range's with its move.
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
  /**
   * What it is written or left out with: the move it is half of ("move:" and the copy's move name), and the new
   * paragraph it makes or sits in ("para:" and that paragraph's mark).
   */
  readonly links: ReadonlySet<string>;
}

/** The name of the move a revision of the copy is half of, by its w:id; null for none. */
export type MoveOf = (id: string) => string | null;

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
  links: Set<string>;
}

/** The link of a revision that is half of a move, or none. */
const moveLinks = (rev: Rev, moveOf: MoveOf): string[] => {
  const name = rev.kind === "moveFrom" || rev.kind === "moveTo" ? moveOf(rev.id) : null;
  return name === null ? [] : [`move:${name}`];
};

/**
 * The deletions: runs of characters one author and date delete, the last mark joined to the run that reaches it. A run
 * goes on over characters the file's own pending change deletes too (`over`), which it writes nothing for, so that a
 * later bring meets that change as the clash it is (clash.ts).
 */
function deletions(e: UnitEdits, file: Laid, mark: Rev | null, moveOf: MoveOf): Draft[] {
  const out: Draft[] = [];
  e.dels.forEach((d: Wrap | null, i) => {
    const w = d ?? e.over[i] ?? null;
    if (w?.rev == null) return;
    const keys = d === null ? [] : [w.key];
    const last = out.at(-1);
    const ch = words(file.r[i] as Atom);
    if (
      last !== undefined &&
      last.to === i &&
      `${last.author}\u0000${last.date}` === stamp(w.rev)
    ) {
      last.to = i + 1;
      last.deleted += ch;
      for (const k of keys) last.wraps.add(k);
      for (const l of moveLinks(w.rev, moveOf)) last.links.add(l);
    } else
      out.push({
        ...w.rev,
        from: i,
        to: i + 1,
        slots: [],
        deleted: ch,
        inserted: "",
        wraps: new Set(keys),
        mark: null,
        links: new Set(moveLinks(w.rev, moveOf)),
      });
  });
  if (mark !== null) {
    const n = file.r.length;
    const last = out.at(-1);
    if (last !== undefined && last.to === n && `${last.author}\u0000${last.date}` === stamp(mark)) {
      last.to = n + 1;
      last.mark = mark;
      last.deleted += "¶";
      for (const l of moveLinks(mark, moveOf)) last.links.add(l);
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
        links: new Set(moveLinks(mark, moveOf)),
      });
  }
  return out;
}

/**
 * The changes of one copy in one unit. `mark`: the copy's deletion of the last paragraph mark the file keeps. A change
 * typed inside a new paragraph another change makes is linked to it, as the words cannot stand without the paragraph.
 */
export function changesOf(
  copy: number,
  unit: number,
  e: UnitEdits,
  file: Laid,
  mark: Rev | null,
  moveOf: MoveOf,
): Change[] {
  const drafts = deletions(e, file, mark, moveOf);
  const alone: Draft[] = [];
  const of = new Map<Atom, Draft>();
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
        links: new Set<string>(),
      };
      if (host === undefined) alone.push(into);
      if (!into.slots.includes(s)) into.slots.push(s);
      into.inserted += words(atom);
      into.wraps.add(ins.key);
      for (const l of moveLinks(ins.rev, moveOf)) into.links.add(l);
      of.set(atom, into);
    }
    // The atoms before an inserted mark, back to the one before it, are in the paragraph that mark ends.
    let para: string | null = null;
    for (const { atom } of [...placed].reverse()) {
      if (atom.k === "split") para = atom.p.mark === null ? null : `para:${atom.p.at}`;
      if (para !== null) of.get(atom)?.links.add(para);
    }
  });
  return [...drafts, ...alone]
    .sort((a, b) => a.from - b.from || a.to - b.to)
    .map((d) => ({ ...d, copy, unit }));
}
