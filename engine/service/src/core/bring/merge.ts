// One paragraph group of the file with what the copies bring into it: the file's characters, with each written
// deletion around those it deletes, and at each place the file's atoms with each copy's new atoms in the gap the copy
// gives them, in the copies' order. A copy's atom keeps the copy's wrappers: a container it shares with the file is
// the file's, a revision of a written change is a new element of its own, one of a change left out is dropped (an
// insertion with its words, a deletion around a mark), and one the file has already is the file's.
import {
  isDeletion,
  isInsertion,
  isResult,
  type Atom,
  type Para,
  type Rev,
  type Wrap,
} from "./atoms.ts";
import type { Change } from "./changes.ts";
import type { Fate } from "./clash.ts";
import { newWrap } from "./emit.ts";
import type { Laid, UnitEdits } from "./slots.ts";

/** One copy's part in a group: what it adds there, its changes' fates, and how its marks are written. */
export interface CopyPart {
  readonly copy: number;
  readonly edits: UnitEdits;
  readonly changes: readonly Change[];
  /** A comment mark's new XML, or null when the mark is not brought. */
  readonly mark: (a: Extract<Atom, { k: "mark" }>) => string | null;
  /** A paragraph an inserted mark of the copy ends, with new ids. */
  readonly para: (p: Para) => Para;
}

const revWords = (r: Rev): string => `${r.kind}/${r.author}/${r.date}`;

/** The fate of a copy's revision element: its change's, but that a deletion of a change written beside goes. */
function fateOf(
  part: CopyPart,
  fates: ReadonlyMap<Change, Fate>,
  w: Wrap | string,
): Fate | undefined {
  const key = typeof w === "string" ? w : w.key;
  const c = part.changes.find((x) => x.wraps.has(key));
  if (c === undefined) return undefined;
  const fate = fates.get(c) ?? "none";
  return fate === "insertion" && typeof w !== "string" && isDeletion(w) ? "none" : fate;
}

/** The wrappers the file's atoms on both sides of a gap share: the place a copy's atom there sits in. */
function context(before: Atom | undefined, after: Atom | undefined): readonly Wrap[] {
  const a = before?.chain ?? after?.chain ?? [];
  const b = after?.chain ?? a;
  const out: Wrap[] = [];
  for (let d = 0; d < Math.min(a.length, b.length) && a[d]?.key === b[d]?.key; d++)
    out.push(a[d] as Wrap);
  return out;
}

/** What an atom's XML names that the copy alone holds: a relationship's part (a picture, a link), or a note. */
const RELATED = /\sr:(?:id|embed|link|pict|dm|lo|qs|cs)\s*=|<w:(?:foot|end)noteReference\b/u;

/** The change a copy's atom belongs to: its insertion's, or the inserted mark's. */
const changeOf = (a: Atom, part: CopyPart): Change | undefined => {
  const key = a.k === "split" ? `split:${a.p.at}` : a.chain.findLast(isInsertion)?.key;
  return key === undefined ? undefined : part.changes.find((c) => c.wraps.has(key));
};

/**
 * A copy's atom with its wrappers as written in the file; "skip" when its change is left out or it is not content;
 * "fail" when it cannot be written here: it sits in a container the file has not at that place, or names a part.
 */
export function mapped(
  a: Atom,
  part: CopyPart,
  fates: ReadonlyMap<Change, Fate>,
  ctx: readonly Wrap[],
): Atom | "skip" | "fail" {
  const chain: Wrap[] = [];
  let d = 0;
  let fresh = false;
  for (const w of a.chain) {
    const at = ctx[d];
    const fate = w.rev === null ? undefined : fateOf(part, fates, w);
    if (fate !== undefined) {
      fresh = true;
      if (fate === "whole" || (fate === "insertion" && isInsertion(w)))
        chain.push(newWrap(part.copy, w));
      else if (isInsertion(w)) return "skip";
    } else if (
      !fresh &&
      at !== undefined &&
      at.name === w.name &&
      (w.rev === null || (at.rev !== null && revWords(at.rev) === revWords(w.rev)))
    ) {
      chain.push(at);
      d++;
    } else if (w.rev === null) return "fail";
    else if (isInsertion(w)) return "skip";
    // A deletion of words inside a brought insertion, such as a reviewer's within a paragraph they moved, comes too.
    else if (fresh) chain.push(newWrap(part.copy, w));
  }
  if (a.k === "split") {
    const fate = fateOf(part, fates, `split:${a.p.at}`);
    return fate === "whole" || fate === "insertion" ? { ...a, p: part.para(a.p) } : "skip";
  }
  if (a.k === "mark") {
    if (a.kind === "bookmark" || a.kind === "other") return "skip";
    const xml = part.mark(a);
    if (xml === null) return "skip";
    // A brought move range starts inside its first paragraph, after its properties, as Word writes it.
    const { outside, ...mark } = a;
    return { ...mark, xml, chain, ...(outside === "after" ? { outside } : {}) };
  }
  if (a.k === "item" && (RELATED.test(a.xml) || (a.run !== null && RELATED.test(a.run.rPr))))
    return "fail";
  return { ...a, chain };
}

export interface Merged {
  readonly atoms: Atom[];
  /** The written deletion of the group's last paragraph mark, or null. */
  readonly markDel: { readonly copy: number; readonly rev: Rev } | null;
  /** True when anything of a copy is written in the group. */
  readonly touched: boolean;
  /** The changes an atom of which cannot be written here. */
  readonly failed: Set<Change>;
}

/** A comment the merge writes on the words between two places: its start mark, and its end and reference marks. */
export interface NoteMarks {
  readonly id: string;
  readonly from: number;
  readonly to: number;
  readonly start: Atom;
  readonly end: readonly Atom[];
}

/** A written deletion of one character: its wrapper, and the copy and change it is of. */
interface Del {
  readonly wrap: Wrap;
  readonly copy: number;
  readonly change: Change;
}

const content = (a: Atom): boolean => a.k === "char" || a.k === "item";
const struckIn = (a: Atom, by: Wrap): Atom => ({ ...a, chain: [...a.chain, by] });
const freshIns = (a: Atom, copy: number): boolean =>
  a.chain.some((w) => isInsertion(w) && w.key.startsWith(`${copy}|`));

/** The file's own deletion on both sides of a place, as a new element of that revision; else undefined. */
function fileDeletion(l: Atom | undefined, r: Atom | undefined): Wrap | undefined {
  const [a, b] = [l?.chain.findLast(isDeletion), r?.chain.findLast(isDeletion)];
  if (
    a?.rev == null ||
    b?.rev == null ||
    a.rev.kind !== "del" ||
    revWords(a.rev) !== revWords(b.rev)
  )
    return undefined;
  return { name: a.name, open: "", close: a.close, key: `f|${a.key}`, rev: a.rev };
}

/**
 * The group's atoms with every written change of the copies, and the deletion of its last mark if one is written. An
 * insertion inside words another change deletes takes that deletion inside it (clash.ts "inside"): one of another
 * copy, or the file's own where the inserting copy lacks it, as Word writes a deletion over another author's words.
 */
export function mergedAtoms(
  file: Laid,
  parts: readonly CopyPart[],
  fates: ReadonlyMap<Change, Fate>,
  notes: readonly NoteMarks[] = [],
): Merged {
  const out: Atom[] = [];
  const failed = new Set<Change>();
  let touched = notes.length > 0;
  const n = file.r.length;
  const delAt = (s: number): Del | undefined => {
    for (const part of parts) {
      const w = part.edits.dels[s];
      const c = w == null ? undefined : part.changes.find((x) => x.wraps.has(w.key));
      if (w != null && c !== undefined && fateOf(part, fates, w) === "whole")
        return { wrap: newWrap(part.copy, w), copy: part.copy, change: c };
    }
    return undefined;
  };
  const dels = file.r.map((_, s) => delAt(s));
  const lacks = (copy: number, a: Atom | undefined): boolean =>
    a !== undefined && parts.some((p) => p.copy === copy && p.edits.lost.includes(a));
  const containers = (s: number): Wrap[] =>
    context(file.r[s - 1], file.r[s]).filter((w) => w.rev === null);
  for (let s = 0; s <= n; s++) {
    for (const note of notes)
      if (note.from === s) out.push({ ...note.start, chain: containers(s) });
    // Between two characters one written deletion takes: a field's result goes with them, the field whole; an
    // insertion of another copy, or the file's own one the deleting copy lacks, is struck inside its insertion.
    const around = dels[s - 1];
    const struck = around !== undefined && dels[s]?.change === around.change ? around : undefined;
    const filed = s > 0 && s < n ? fileDeletion(file.r[s - 1], file.r[s]) : undefined;
    const own = (file.slots[s] ?? []).map((a) =>
      struck !== undefined &&
      !a.chain.some(isDeletion) &&
      (isResult(a) || (content(a) && a.chain.some(isInsertion) && lacks(struck.copy, a)))
        ? struckIn(a, struck.wrap)
        : a,
    );
    const before = (g: number): Atom | undefined => (g > 0 ? own[g - 1] : file.r[s - 1]);
    const after = (g: number): Atom | undefined => (g < own.length ? own[g] : file.r[s]);
    const inside = (m: Atom, copy: number): Atom => {
      if (!content(m) || !freshIns(m, copy) || m.chain.some(isDeletion)) return m;
      if (struck !== undefined && struck.copy !== copy) return struckIn(m, struck.wrap);
      return filed !== undefined && lacks(copy, file.r[s]) ? struckIn(m, filed) : m;
    };
    for (let g = 0; g <= own.length; g++) {
      const ctx = context(before(g), after(g));
      for (const part of parts)
        for (const p of part.edits.added[s] ?? []) {
          if (p.gap !== g) continue;
          const m = mapped(p.atom, part, fates, ctx);
          if (m === "fail") {
            const c = changeOf(p.atom, part);
            if (c !== undefined) failed.add(c);
          } else if (m !== "skip") {
            out.push(inside(m, part.copy));
            touched = true;
          }
        }
      if (g < own.length) out.push(own[g] as Atom);
    }
    for (const note of notes)
      if (note.to === s) out.push(...note.end.map((a) => ({ ...a, chain: containers(s) })));
    const r = file.r[s];
    if (r === undefined) continue;
    const del = dels[s];
    if (del !== undefined) touched = true;
    out.push(del === undefined ? r : { ...r, chain: [...r.chain, del.wrap] });
  }
  const markDel =
    parts.flatMap((part) =>
      part.changes.flatMap((c) =>
        c.mark !== null && fates.get(c) === "whole" ? [{ copy: part.copy, rev: c.mark }] : [],
      ),
    )[0] ?? null;
  return { atoms: out, markDel, touched: touched || markDel !== null, failed };
}
