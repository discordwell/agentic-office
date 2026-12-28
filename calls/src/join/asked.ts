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
  /** The page heads that one of the files has not, all lines of which are named. */
  readonly heads: { readonly base: ReadonlySet<Laid["scope"]>; readonly theirs: ReadonlySet<Laid["scope"]> };
  /** The ids named that do nothing alone, each with those it comes and goes with. */
  readonly apart: readonly (readonly [string, readonly string[]])[];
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
    return { did: differ, pairs: again, only: chosen(B, T, again, differ, changesBetween(T, B, turned(again)), only) };
  }
  return { did, pairs, only: chosen(B, T, pairs, did, back, only) };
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

function chosen(B: Layout, T: Layout, pairs: Pairs, did: Difference, back: Difference, only: readonly string[]): Chosen {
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
  const heads = { base: new Set<Laid["scope"]>(), theirs: new Set<Laid["scope"]>() };
  const apart: (readonly [string, readonly string[]])[] = [];
  for (const c of [...changes]) {
    if (c.was !== null && c.now !== null) continue;
    const added = c.was === null;
    const [there, to] = added ? [inT, pairs.was] : [inB, pairs.nowOf];
    const l = there.get((added ? c.line : c.oldLine) ?? "");
    if (l === undefined) continue;
    const kin = (o: WordChange): Laid | undefined => (o.kind === c.kind ? there.get((added ? o.line : o.oldLine) ?? "") : undefined);
    if (l.scope.startsWith("hdr") || l.scope.startsWith("ftr")) {
      if ([...there.values()].some((o) => o.scope === l.scope && to.has(o))) continue;
      const others = did.changes.filter((o) => kin(o)?.scope === l.scope && !changes.includes(o));
      if (others.length === 0) heads[added ? "theirs" : "base"].add(l.scope);
      else apart.push([c.id, others.map((o) => o.id)]);
    } else if (l.scope === "fn" || l.scope === "en") {
      // A note goes where its mark goes: a line that changed by the mark alone is taken with it.
      const mark = /^\[\^[^\]]+\](?=: )/u.exec(l.text)?.[0];
      const holds = mark === undefined ? undefined : did.changes.find((o) => (added ? o.now : o.was)?.includes(mark) === true && o.part !== l.part);
      if (mark === undefined || holds === undefined || changes.includes(holds)) continue;
      const bare = (text: string | null): string => (text ?? "").replace(/\[\^[^\]]+\]/gu, "[^]");
      const [other, own] = added ? [holds.was, holds.now] : [holds.now, holds.was];
      if (other !== null && bare(other) === bare((own ?? "").replace(mark, ""))) take(holds, holds.oldLine, holds.line);
      else apart.push([c.id, [holds.id]]);
    } else if (l.kind === "row") {
      const table = did.changes.find((o) => {
        const x = kin(o);
        return x?.kind === "table" && x.scope === l.scope && x.path.join(".") === l.path.slice(0, -1).join(".");
      });
      if (table !== undefined && !changes.includes(table)) apart.push([c.id, [table.id]]);
    }
  }
  return { base, theirs, revisions, styles, pages, heads, apart, changes };
}
