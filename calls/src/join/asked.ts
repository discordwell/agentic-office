// Which changes a join takes over: all that `theirs` has otherwise than `base`, or those that ids name. An id says what
// its change says, so it is found in either order of the two files; and where `change` knew two lines for one that
// read too unlike for a compare to pair them, it is found by the two texts, which then pair them.
import { changeId } from "../change-id.ts";
import { changesBetween, pairsOf, type Difference, type Pairs } from "../compare/compare.ts";
import type { Laid, Layout } from "../layout.ts";
import type { WordChange } from "../types.ts";

/** The lines whose changes are asked for whole, and the revisions that are asked for alone. */
export interface Chosen {
  readonly base: ReadonlySet<Laid>;
  readonly theirs: ReadonlySet<Laid>;
  readonly revisions: ReadonlySet<string>;
  readonly styles: ReadonlySet<string>;
  readonly pages: boolean;
  /** The changes themselves, as `compare(base, theirs)` tells them. */
  readonly changes: readonly WordChange[];
}
export interface Asked {
  readonly did: Difference;
  readonly pairs: Pairs;
  /** null: everything. */
  readonly only: Chosen | null;
}

/** What `accept` and `reject` take names a change here too. */
const PENDING = /^\d+(?:\+\d+)*$/u;
const bare = (id: string): string => id.replace(/-\d+$/u, "");

/** `only`: the ids; null for everything. Or the first id that names no change of the two files. */
export function askedIn(B: Layout, T: Layout, only: readonly string[] | null): Asked | string {
  const pairs = pairsOf(B, T);
  const did = changesBetween(B, T, pairs);
  if (only === null) return { did, pairs, only: null };
  const back = changesBetween(T, B, turned(pairs));
  const has = (id: string): boolean => PENDING.test(id) || [did, back].some((d) => d.changes.some((c) => c.id === id));
  const lost = only.filter((id) => !has(id));
  if (lost.length > 0) {
    const [known, apart] = told(B, T, did.changes, lost);
    if (known.length + apart.length === 0) return lost[0] ?? "";
    const again = pairsOf(B, T, known, new Set(apart));
    const differ = changesBetween(B, T, again);
    const still = lost.find((id) => !differ.changes.some((c) => bare(c.id) === bare(id)));
    if (still !== undefined) return still;
    return { did: differ, pairs: again, only: chosen(B, T, differ, changesBetween(T, B, turned(again)), only) };
  }
  return { did, pairs, only: chosen(B, T, did, back, only) };
}

const turned = (p: Pairs): Pairs => ({ was: p.nowOf, nowOf: p.was, moved: new Set([...p.moved].flatMap((l) => p.was.get(l) ?? [])), units: p.units });

/** The two lines that each id's texts are, among those that a compare took for others. */
function told(B: Layout, T: Layout, changes: readonly WordChange[], ids: readonly string[]): [(readonly [string, string])[], string[]] {
  const [gone, came] = [new Set(changes.map((c) => c.oldLine)), new Set(changes.map((c) => (c.now === null ? null : c.line)))];
  const [xs, ys] = [B.lines.filter((l) => gone.has(l.line)), T.lines.filter((l) => came.has(l.line))];
  const known: (readonly [string, string])[] = [];
  const apart: string[] = [];
  for (const id of ids) {
    const says = (part: string, was: string | null, now: string | null): boolean => changeId({ part, was, now }) === bare(id);
    for (const x of xs) {
      const y = ys.find((l) => l.part === x.part && says(x.part, x.text, l.text));
      if (y !== undefined) known.push([x.line, y.line]);
      else if (says(x.part, x.text, null)) apart.push(x.line);
    }
    for (const y of ys) if (says(y.part, null, y.text)) apart.push(y.line);
  }
  return [known, apart];
}

function chosen(B: Layout, T: Layout, did: Difference, back: Difference, only: readonly string[]): Chosen {
  const [base, theirs, revisions, styles] = [new Set<Laid>(), new Set<Laid>(), new Set<string>(), new Set<string>()];
  let pages = false;
  const changes: WordChange[] = [];
  const [inB, inT] = [B, T].map((l) => new Map(l.lines.map((x) => [x.line as string, x] as const))) as [Map<string, Laid>, Map<string, Laid>];
  const take = (c: WordChange, atB: string | null, atT: string | null): void => {
    changes.push(c);
    if (c.comment !== undefined) return;
    const name = c.kind === "style" ? /^(.*?): /u.exec(c.now ?? "")?.[1] : undefined;
    if (name !== undefined) styles.add(name);
    if (c.kind === "pages" && c.line === null) pages = true;
    // Of a line that has revisions besides, those alone are taken and not what was written there directly.
    if (c.revisions.length > 0) for (const r of c.revisions) revisions.add(String(r));
    if (c.revisions.length > 0 && c.was !== null && c.now !== null && c.kind !== "moved") return;
    const [x, y] = [inB.get(atB ?? ""), inT.get(atT ?? "")];
    if (x !== undefined) base.add(x);
    if (y !== undefined) theirs.add(y);
  };
  for (const id of only) {
    if (PENDING.test(id)) {
      for (const r of id.split("+")) revisions.add(r);
      for (const c of [...did.changes, ...back.changes])
        if (c.revisions.length > 0 && c.revisions.every((r) => id.split("+").includes(String(r)))) take(c, back.changes.includes(c) ? c.line : c.oldLine, back.changes.includes(c) ? c.oldLine : c.line);
      continue;
    }
    // Several pending changes of one line, decided, are one change seen from the other side: that is the one it was.
    const whole = back.changes.find((c) => c.id === id && c.revisions.length > 0 && c.kind !== "accepted" && c.kind !== "rejected");
    if (whole !== undefined) take(whole, whole.now === null ? null : whole.line, whole.oldLine);
    else for (const c of did.changes) if (c.id === id || (bare(c.id) === bare(id) && !did.changes.some((x) => x.id === id))) take(c, c.oldLine, c.now === null ? null : c.line);
  }
  return { base, theirs, revisions, styles, pages, changes };
}
