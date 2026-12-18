// What a copy's paragraph holds that the file's same paragraph lacks. Both are read with their tracked changes
// rejected and hold the same characters there, so a deletion is new where the copy deletes a character the file
// keeps, and an insertion or a mark is new where the copy's place between two such characters holds what the file's
// does not, matched as the longest common run of what each holds, by the words and who wrote them, never by run.
import {
  inRejected,
  isDeletion,
  isInsertion,
  isResult,
  type Atom,
  type Rev,
  type Wrap,
} from "./atoms.ts";

/** A group's atoms as the rejected view's characters and the places before, between and after them. */
export interface Laid {
  readonly r: readonly Atom[];
  /** slots[i] is what lies before r[i]; slots[r.length] what lies after the last. */
  readonly slots: readonly (readonly Atom[])[];
}

export function laid(atoms: readonly Atom[]): Laid {
  const r: Atom[] = [];
  const slots: Atom[][] = [[]];
  for (const a of atoms) {
    if (inRejected(a)) {
      r.push(a);
      slots.push([]);
    } else slots.at(-1)?.push(a);
  }
  return { r, slots };
}

const revWords = (rev: Rev): string => `${rev.kind}/${rev.author}/${rev.date}`;
const revsOf = (chain: readonly Wrap[]): string =>
  chain.flatMap((w) => (w.rev === null ? [] : [revWords(w.rev)])).join(",");

/** The innermost deletion an atom sits in, or null. */
export const deletionOf = (a: Atom): Wrap | null => a.chain.findLast(isDeletion) ?? null;

/** Who a comment is, the same in the file and in each copy: the file's id for one the file has. */
export type CommentKey = (id: string) => string;

/**
 * What an atom of a place between characters is, the same in the file and a copy, or null for one that is not
 * content: a bookmark, a proofing or permission mark, a rendered page break. `bare`: without its innermost deletion.
 */
export function identity(a: Atom, comment: CommentKey, bare = false): string | null {
  const chain = bare ? a.chain.filter((w) => w !== deletionOf(a)) : a.chain;
  const revs = revsOf(chain);
  if (isResult(a) && !a.chain.some(isInsertion)) return null;
  switch (a.k) {
    case "char":
      return `c${a.code ? 1 : 0}${a.ch}|${revs}`;
    case "item":
      return a.key === "" ? null : `i${a.key}|${revs}`;
    case "mark":
      if (a.kind === "bookmark" || a.kind === "other") return null;
      // A move range's mark by its kind, author and date: a copy Word saved again numbers and names it anew.
      if (a.kind === "move")
        return `v${/^<([^\s/>]+)/u.exec(a.xml)?.[1] ?? ""}|${/\sw:author="([^"]*)"/u.exec(a.xml)?.[1] ?? ""}|${/\sw:date="([^"]*)"/u.exec(a.xml)?.[1] ?? ""}|${revs}`;
      return `m${a.kind}${comment(a.id ?? "")}|${revs}`;
    case "split":
      return `s|${a.p.mark === null ? "" : revWords(a.p.mark)}|${revs}`;
  }
}

/** A copy's atom the file lacks, and the gap among the file's atoms of its place that it goes in. */
export interface Placed {
  readonly gap: number;
  readonly atom: Atom;
}

export interface UnitEdits {
  /** By character: the copy's deletion of it, which the file lacks; else null. */
  readonly dels: readonly (Wrap | null)[];
  /** By character: the copy's deletion of it where the file's own pending change, another, deletes it too; else null. */
  readonly over: readonly (Wrap | null)[];
  /** By place: the copy's atoms the file lacks there. */
  readonly added: readonly (readonly Placed[])[];
  /** The file's pending changes and comment marks the copy does not hold as the file does. */
  readonly lost: readonly Atom[];
  /** The copy's atoms that delete words the file's own pending insertion holds. */
  readonly struck: readonly Atom[];
}

/** The longest common run of two lists of identities, as pairs of indexes. */
function common(a: readonly string[], b: readonly string[]): [number, number][] {
  const w = b.length + 1;
  const dp = new Uint32Array((a.length + 1) * w);
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      dp[i * w + j] =
        a[i] === b[j]
          ? (dp[(i + 1) * w + j + 1] ?? 0) + 1
          : Math.max(dp[(i + 1) * w + j] ?? 0, dp[i * w + j + 1] ?? 0);
  const out: [number, number][] = [];
  for (let i = 0, j = 0; i < a.length && j < b.length;) {
    if (a[i] === b[j]) out.push([i++, j++]);
    else if ((dp[(i + 1) * w + j] ?? 0) >= (dp[i * w + j + 1] ?? 0)) i++;
    else j++;
  }
  return out;
}

interface Placing {
  readonly added: Placed[];
  readonly lost: Atom[];
  readonly struck: Atom[];
}

/** One place: the copy's atoms the file's lack, by the gap they go in, and the file's the copy lacks. */
function place(
  file: readonly Atom[],
  copy: readonly Atom[],
  fileKey: CommentKey,
  copyKey: CommentKey,
): Placing {
  const fx = file.flatMap((a, k) => {
    const id = identity(a, fileKey);
    return id === null ? [] : [{ k, id }];
  });
  const cx = copy.flatMap((a) => {
    const id = identity(a, copyKey);
    return id === null ? [] : [{ a, id }];
  });
  const pairs = common(
    fx.map((x) => x.id),
    cx.map((x) => x.id),
  );
  const matchedF = new Set(pairs.map(([i]) => i));
  const at = new Map(pairs.map(([i, j]) => [j, fx[i]?.k ?? 0] as const));
  const added: Placed[] = [];
  let gap = 0;
  cx.forEach((x, j) => {
    const k = at.get(j);
    if (k !== undefined) gap = k + 1;
    else added.push({ gap, atom: x.a });
  });
  const lost: Atom[] = [];
  const struck: Atom[] = [];
  fx.forEach((x, i) => {
    if (matchedF.has(i)) return;
    const by = added.find(
      (p) => !struck.includes(p.atom) && identity(p.atom, copyKey, true) === x.id,
    );
    if (by !== undefined && deletionOf(by.atom) !== null) struck.push(by.atom);
    else lost.push(file[x.k] as Atom);
  });
  return { added: added.filter((p) => !struck.includes(p.atom)), lost, struck };
}

/** What the copy's group holds that the file's lacks; both hold the same rejected view. */
export function unitEdits(
  file: Laid,
  copy: Laid,
  fileKey: CommentKey,
  copyKey: CommentKey,
): UnitEdits {
  const dels = file.r.map((f, i) => {
    const c = copy.r[i];
    const fd = deletionOf(f);
    const cd = c === undefined ? null : deletionOf(c);
    if (fd !== null || cd === null) return null;
    return cd;
  });
  const over = file.r.map((f, i) => {
    const c = copy.r[i];
    const fd = deletionOf(f)?.rev ?? null;
    const cd = c === undefined ? null : deletionOf(c);
    return fd === null || cd?.rev == null || revWords(cd.rev) === revWords(fd) ? null : cd;
  });
  const lost: Atom[] = file.r.filter((f, i) => {
    const fd = deletionOf(f)?.rev ?? null;
    const c = copy.r[i];
    const cd = c === undefined ? null : (deletionOf(c)?.rev ?? null);
    return fd !== null && (cd === null || revWords(cd) !== revWords(fd));
  });
  const struck: Atom[] = [];
  const added = file.slots.map((fs, s) => {
    const p = place(fs, copy.slots[s] ?? [], fileKey, copyKey);
    lost.push(...p.lost);
    struck.push(...p.struck);
    return p.added;
  });
  return { dels, over, added, lost, struck };
}
