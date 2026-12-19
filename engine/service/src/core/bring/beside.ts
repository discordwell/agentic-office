// Changes side by side at one place, as ao bring writes two reviewers' replacements of the same words: one deletion,
// under the first, and each one's insertion after it in turn. Setting one of them aside (leave.ts) keeps the others as
// they read: a replacement set aside leaves its deletion to the next reviewer's insertion, under that reviewer's name
// and date; an insertion set aside alone is that reviewer's replacement of the words the deletion strikes.
import { isDeletion, isInsertion, type Atom, type Rev, type Wrap } from "./atoms.ts";
import type { Group } from "./blocks.ts";

const revOf = (a: Atom, kind: "ins" | "del"): Rev | null =>
  a.chain.find((w) => w.rev?.kind === kind)?.rev ?? null;

/** Another author's insertion, with no deletion over it: one that can stand side by side with others. */
const otherInsertion = (a: Atom, author: string): Rev | null => {
  const r = revOf(a, "ins");
  return r !== null && r.author !== author && revOf(a, "del") === null ? r : null;
};

/** The first of the other authors' insertions written right after atom `e`, or null when none is. */
export function nextBeside(g: Group, e: number, author: string): Rev | null {
  for (let i = e + 1; i < g.atoms.length; i++) {
    const a = g.atoms[i] as Atom;
    if (a.k !== "mark") return otherInsertion(a, author);
  }
  return null;
}

/**
 * The deletion an insertion at atom `s` stands beside, past other authors' insertions before it: the span of its
 * atoms; null when the insertion follows no deletion so.
 */
export function sharedDeletion(
  g: Group,
  s: number,
  author: string,
): { readonly s: number; readonly e: number } | null {
  let i = s - 1;
  const skip = (): void => {
    while (i >= 0 && (g.atoms[i] as Atom).k === "mark") i--;
  };
  skip();
  while (i >= 0 && otherInsertion(g.atoms[i] as Atom, author) !== null) {
    i--;
    skip();
  }
  const last = i >= 0 ? revOf(g.atoms[i] as Atom, "del") : null;
  if (last === null || revOf(g.atoms[i] as Atom, "ins") !== null) return null;
  const e = i;
  while (i - 1 >= 0) {
    const a = g.atoms[i - 1] as Atom;
    if (a.k !== "mark" && revOf(a, "del")?.id !== last.id) break;
    i--;
  }
  return { s: i, e };
}

/** The atoms with the deletion of these ids written under `to`'s name and date instead. */
export function deletionTo(atoms: readonly Atom[], ids: ReadonlySet<string>, to: Rev): Atom[] {
  const wrap: Wrap = {
    name: "w:del",
    open: "",
    close: "</w:del>",
    key: "beside|del",
    rev: { kind: "del", author: to.author, date: to.date, id: "" },
  };
  return atoms.map((a) =>
    a.chain.some((w) => w.rev?.kind === "del" && ids.has(w.rev.id))
      ? ({ ...a, chain: a.chain.map((w) => (w.rev?.kind === "del" ? wrap : w)) } as Atom)
      : a,
  );
}

/** A word's character no change touches. */
const keptWord = (a: Atom | undefined): boolean =>
  a !== undefined &&
  a.k === "char" &&
  /\S/u.test(a.ch) &&
  !a.chain.some(isDeletion) &&
  !a.chain.some(isInsertion);

/** Whether Word shows a comment on atoms s to e: one of them is a word no deletion strikes. */
const shown = (atoms: readonly Atom[], s: number, e: number): boolean =>
  atoms.slice(s, e + 1).some((a) => (a.k === "char" || a.k === "item") && !a.chain.some(isDeletion));

/**
 * A comment's range of atoms s to e, which Word shows: on deleted words alone it takes in the insertions written
 * after them, and with none, the next word, else the word before.
 */
export function shownRange(atoms: readonly Atom[], s: number, e: number): { s: number; e: number } {
  if (shown(atoms, s, e)) return { s, e };
  let to = e;
  while (to + 1 < atoms.length) {
    const a = atoms[to + 1] as Atom;
    if (a.k !== "mark" && !(a.chain.some(isInsertion) && !a.chain.some(isDeletion))) break;
    to++;
  }
  while (to > e && (atoms[to] as Atom).k === "mark") to--;
  if (shown(atoms, s, to)) return { s, e: to };
  let j = to + 1;
  while (j < atoms.length && (atoms[j] as Atom).k !== "split" && !keptWord(atoms[j])) j++;
  if (keptWord(atoms[j])) {
    while (keptWord(atoms[j + 1])) j++;
    return { s, e: j };
  }
  let i = s - 1;
  while (i >= 0 && (atoms[i] as Atom).k !== "split" && !keptWord(atoms[i])) i--;
  if (!keptWord(atoms[i])) return { s, e: to };
  while (keptWord(atoms[i - 1])) i--;
  return { s: i, e: to };
}
