// A brought comment that lands on deleted words only, as one reviewer's comment on words another reviewer's copy
// deletes does: Word draws no comment there, so a reader of the merged file would miss it. Its range takes in the kept
// word before the deletion (else the kept word after it) and its end and reference go directly after the deletion,
// the form ao gives its own comment on struck words (comments/end-after.ts). The one place a bring changes a range.
import { isDeletion, isInsertion, type Atom, type Wrap } from "./atoms.ts";

type Mark = Extract<Atom, { k: "mark" }>;

const content = (a: Atom): boolean =>
  (a.k === "char" || a.k === "item") && (a.k === "char" || a.key !== "");
const deleted = (a: Atom): boolean => a.chain.some(isDeletion);
const kept = (a: Atom): boolean => content(a) && !deleted(a) && !a.chain.some(isInsertion);
const space = (a: Atom): boolean => a.k === "char" && /\s/u.test(a.ch);
const containers = (a: Atom | undefined): readonly Wrap[] =>
  (a?.chain ?? []).filter((w) => w.rev === null);
const idOf = (xml: string): string => /\sw:id=(["'])([^"']*)\1/u.exec(xml)?.[2] ?? "";
const words = (atoms: readonly Atom[]): string =>
  atoms
    .map((a) => (a.k === "char" ? a.ch : ""))
    .join("")
    .trim();

/** The comment's start, end and reference in `atoms`, or null when it has not one of each, in that order. */
function marksOf(atoms: readonly Atom[], id: string): [number, number, number] | null {
  const at = (kind: Mark["kind"]): number[] =>
    atoms.flatMap((a, i) => (a.k === "mark" && a.kind === kind && idOf(a.xml) === id ? [i] : []));
  const [s, e, r] = [at("start"), at("end"), at("ref")];
  if (s.length !== 1 || e.length !== 1 || r.length !== 1) return null;
  const [start = -1, end = -1, ref = -1] = [s[0], e[0], r[0]];
  return start < end && end < ref ? [start, end, ref] : null;
}

/** Where its marks go: [start before, end and reference after], and the kept words the range takes in; or null. */
function place(
  atoms: readonly Atom[],
  start: number,
  end: number,
): { at: [number, number]; words: string } | null {
  const inside = atoms.slice(start + 1, end).filter(content);
  if (
    inside.length === 0 ||
    !inside.every(deleted) ||
    inside.some((a) => a.chain.some(isInsertion))
  )
    return null;
  // The deletion's whole run around the range: content atoms that are deleted, marks passed over.
  let from = start;
  while (
    from > 0 &&
    atoms[from - 1]?.k !== "split" &&
    !(content(atoms[from - 1] as Atom) && !deleted(atoms[from - 1] as Atom))
  )
    from--;
  let to = end;
  while (
    to < atoms.length - 1 &&
    atoms[to + 1]?.k !== "split" &&
    !(content(atoms[to + 1] as Atom) && !deleted(atoms[to + 1] as Atom))
  )
    to++;
  // The kept word before: its white space, then its other characters.
  let w = from - 1;
  while (w >= 0 && atoms[w]?.k === "mark") w--;
  while (w >= 0 && kept(atoms[w] as Atom) && space(atoms[w] as Atom)) w--;
  const wordEnd = w;
  while (w >= 0 && kept(atoms[w] as Atom) && !space(atoms[w] as Atom)) w--;
  if (wordEnd > w) return { at: [w + 1, to], words: words(atoms.slice(w + 1, wordEnd + 1)) };
  // Else the kept word after.
  let v = to + 1;
  while (v < atoms.length && atoms[v]?.k === "mark") v++;
  while (v < atoms.length && kept(atoms[v] as Atom) && space(atoms[v] as Atom)) v++;
  const wordStart = v;
  while (v < atoms.length && kept(atoms[v] as Atom) && !space(atoms[v] as Atom)) v++;
  return v > wordStart ? { at: [from, v - 1], words: words(atoms.slice(wordStart, v)) } : null;
}

/** The group's atoms with each comment of `ids` that holds deleted words only widened; the kept words each takes in. */
export function widened(
  atoms: readonly Atom[],
  ids: Iterable<string>,
): { atoms: Atom[]; widened: Map<string, string> } {
  let out = [...atoms];
  const done = new Map<string, string>();
  for (const id of ids) {
    const marks = marksOf(out, id);
    const p = marks === null ? null : place(out, marks[0], marks[1]);
    if (marks === null || p === null) continue;
    const [startAt, endAt] = p.at;
    const moved = new Set(marks);
    const [s, e, r] = marks.map((i) => out[i] as Atom);
    const next: Atom[] = [];
    out.forEach((a, i) => {
      if (i === startAt && s !== undefined) next.push({ ...s, chain: containers(a) });
      if (!moved.has(i)) next.push(a);
      if (i === endAt && e !== undefined && r !== undefined)
        next.push({ ...e, chain: containers(a) }, { ...r, chain: containers(a) });
    });
    out = next;
    done.set(id, p.words);
  }
  return { atoms: out, widened: done };
}
