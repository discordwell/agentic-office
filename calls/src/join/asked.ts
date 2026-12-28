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
  readonly changes: readonly Taken[];
}
/** A change that is asked for, and its lines in `base` and in `theirs`. */
export interface Taken {
  readonly c: WordChange;
  readonly base: Laid | undefined;
  readonly theirs: Laid | undefined;
  /** What it was and what it is, `theirs` as the newer file: a change can be told from the other side. */
  readonly was: string | null;
  readonly is: string | null;
}
export interface Asked {
  readonly did: Difference;
  readonly pairs: Pairs;
  /** null: everything. */
  readonly only: Chosen | null;
  /** The ids that name no change of the two files. */
  readonly unknown: readonly string[];
}

/** What `accept` and `reject` take names a change here too. */
const PENDING = /^\d+(?:\+\d+)*$/u;
const bare = (id: string): string => id.replace(/-\d+$/u, "");

/** `only`: the ids; null for everything. */
export function askedIn(B: Layout, T: Layout, only: readonly string[] | null): Asked {
  const pairs = pairsOf(B, T);
  const did = changesBetween(B, T, pairs);
  if (only === null) return { did, pairs, only: null, unknown: [] };
  const asked = (by: Pairs, d: Difference): Asked => {
    const back = changesBetween(T, B, turned(by));
    const unknown = only.filter((id) => !PENDING.test(id) && ![d, back].some((x) => x.changes.some((c) => c.id === id || (by !== pairs && bare(c.id) === bare(id)))));
    return { did: d, pairs: by, only: chosen(B, T, by, d, back, only.filter((id) => !unknown.includes(id))), unknown };
  };
  // Whoever names every change asks for all of it, and parted lines come over as the one thing they are.
  // What a tracked change is on is told on more lines than one, as a struck row on its table: it is named with any of them.
  const named = new Set(did.changes.flatMap((c) => (only.includes(c.id) ? c.revisions : [])));
  if (did.changes.length > 0 && did.changes.every((c) => c.followed === true || only.includes(c.id) || (c.revisions.length > 0 && c.revisions.every((r) => named.has(r))))) {
    // The same is told in other changes from the other side, as a strike that comes back was one that somebody accepted.
    const known = (some: readonly WordChange[]): boolean => only.every((id) => did.changes.some((c) => c.id === id) || some.some((c) => c.id === id));
    if (known([]) || known(changesBetween(T, B, turned(pairs)).changes)) return { did, pairs, only: null, unknown: [] };
  }
  const first = asked(pairs, did);
  if (first.unknown.length === 0) return first;
  const [known, apart] = told(B, T, did.changes, first.unknown);
  if (known.length + apart.length === 0) return first;
  const again = pairsOf(B, T, known, new Set(apart));
  const second = asked(again, changesBetween(B, T, again));
  return second.unknown.length < first.unknown.length ? second : first;
}

const letters = (text: string | null): string => (text ?? "").replace(/[^\p{L}\p{N}]+/gu, "");
/**
 * The changes that are one with another, as Enter and Backspace make them: a line that lost words, and the new one beside
 * it that has them, or a line that got those of one which is gone. By each, the others.
 */
function parted(B: Layout, T: Layout, changes: readonly WordChange[]): Map<WordChange, Set<WordChange>> {
  const out = new Map<WordChange, Set<WordChange>>();
  const tie = (a: WordChange, b: WordChange): void => {
    for (const [x, y] of [[a, b], [b, a]] as const) out.set(x, (out.get(x) ?? new Set()).add(y));
  };
  const reworded = changes.filter((c) => c.kind === "text" && c.was !== null && c.now !== null && c.revisions.length === 0);
  for (const [layout, isNew] of [[T, true], [B, false]] as const) {
    const at = new Map(layout.lines.map((l, k) => [l.line as string, k] as const));
    const place = (c: WordChange): number => at.get((isNew ? c.line : c.oldLine) ?? "") ?? -1;
    const alone = new Map(changes.filter((c) => (isNew ? c.was : c.now) === null && (isNew ? c.now : c.was) !== null && c.comment === undefined && c.revisions.length === 0).map((c) => [place(c), c] as const));
    for (const c of reworded)
      for (const step of [1, -1]) {
        // The side that the words were on, and the one that has them no more.
        const [with_, without] = (isNew ? [c.was, c.now] : [c.now, c.was]).map(letters) as [string, string];
        for (let k = place(c) + step; ; k += step) {
          const other = alone.get(k);
          const words = letters((isNew ? other?.now : other?.was) ?? null);
          if (other === undefined || (words !== "" && (!with_.includes(words) || without.includes(words)))) break;
          if (words !== "") tie(c, other);
        }
      }
  }
  return out;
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
  const changes: Taken[] = [];
  const [inB, inT] = [B, T].map((l) => new Map(l.lines.map((x) => [x.line as string, x] as const))) as [Map<string, Laid>, Map<string, Laid>];
  const take = (c: WordChange, turned = false): void => {
    const [was, is] = turned ? [c.now, c.was] : [c.was, c.now];
    const [atB, atT] = [turned ? c.line : c.oldLine, turned ? c.oldLine : c.line];
    const [x, y] = [was === null ? undefined : inB.get(atB ?? ""), is === null ? undefined : inT.get(atT ?? "")];
    changes.push({ c, base: x, theirs: y, was, is });
    if (c.comment !== undefined) return;
    const name = c.kind === "style" ? /^(.*?): /u.exec(c.now ?? "")?.[1] : undefined;
    if (name !== undefined) styles.add(name);
    if (c.kind === "pages" && c.line === null) pages = true;
    // Of a line that has revisions besides, those alone are taken and not what was written there directly.
    if (c.revisions.length > 0) for (const r of c.revisions) revisions.add(String(r));
    if (c.revisions.length > 0 && c.was !== null && c.now !== null && c.kind !== "moved") return;
    if (x !== undefined) base.add(x);
    if (y !== undefined) theirs.add(y);
  };
  for (const id of only) {
    if (PENDING.test(id)) {
      for (const r of id.split("+")) revisions.add(r);
      for (const c of [...did.changes, ...back.changes])
        if (c.revisions.length > 0 && c.revisions.every((r) => id.split("+").includes(String(r)))) take(c, back.changes.includes(c));
      continue;
    }
    // Several pending changes of one line, decided, are one change seen from the other side: that is the one it was.
    const whole = back.changes.find((c) => c.id === id && c.revisions.length > 0 && c.kind !== "accepted" && c.kind !== "rejected");
    if (whole !== undefined) take(whole, true);
    else for (const c of did.changes) if (c.id === id || (bare(c.id) === bare(id) && !did.changes.some((x) => x.id === id))) take(c);
  }
  const heads = { base: new Set<Laid["scope"]>(), theirs: new Set<Laid["scope"]>() };
  const apart: (readonly [string, readonly string[]])[] = [];
  const together = parted(B, T, did.changes);
  for (const { c, base: x, theirs: y } of [...changes]) {
    const missing = [...(together.get(c) ?? [])].filter((o) => !changes.some((t) => t.c === o));
    if (missing.length > 0) {
      apart.push([c.id, missing.map((o) => o.id)]);
      if (x !== undefined) base.delete(x);
      if (y !== undefined) theirs.delete(y);
      continue;
    }
    const l = x ?? y;
    if (l === undefined || (x !== undefined && y !== undefined)) continue;
    const side = x === undefined ? ("theirs" as const) : ("base" as const);
    const [there, to] = side === "theirs" ? [inT, pairs.was] : [inB, pairs.nowOf];
    /** The line of a change that puts a line in, or takes one out, as this one does. */
    const kin = (o: WordChange, turned: boolean): Laid | undefined => {
      const [was, is] = turned ? [o.now, o.was] : [o.was, o.now];
      if ((side === "theirs" ? was : is) !== null) return undefined;
      return there.get((side === (turned ? "base" : "theirs") ? o.line : o.oldLine) ?? "");
    };
    const all = [...did.changes.map((o) => [o, kin(o, false)] as const), ...back.changes.map((o) => [o, kin(o, true)] as const)];
    const named = (o: WordChange): boolean => changes.some((t) => bare(t.c.id) === bare(o.id));
    if (l.scope.startsWith("hdr") || l.scope.startsWith("ftr")) {
      if ([...there.values()].some((o) => o.scope === l.scope && to.has(o))) continue;
      const others = did.changes.filter((o) => kin(o, false)?.scope === l.scope && !named(o));
      if (others.length === 0) heads[side].add(l.scope);
      else apart.push([c.id, others.map((o) => o.id)]);
    } else if (l.scope === "fn" || l.scope === "en") {
      // A note goes where its mark goes: a line that changed by the mark alone is taken with it.
      const mark = /^\[\^[^\]]+\](?=: )/u.exec(l.text)?.[0];
      const holds = mark === undefined ? undefined : did.changes.find((o) => (side === "theirs" ? o.now : o.was)?.includes(mark) === true && o.part !== l.part);
      if (mark === undefined || holds === undefined || named(holds)) continue;
      const read = (text: string | null): string => (text ?? "").replace(/\[\^[^\]]+\]/gu, "[^]");
      const [other, own] = side === "theirs" ? [holds.was, holds.now] : [holds.now, holds.was];
      if (other !== null && read(other) === read((own ?? "").replace(mark, ""))) take(holds);
      else {
        apart.push([c.id, [holds.id]]);
        (side === "theirs" ? theirs : base).delete(l);
      }
    } else if (l.kind === "row") {
      const table = all.find(([, o]) => o?.kind === "table" && o.scope === l.scope && o.path.join(".") === l.path.slice(0, -1).join("."))?.[0];
      if (table !== undefined && !named(table)) apart.push([c.id, [table.id]]);
    }
  }
  return { base, theirs, revisions, styles, pages, heads, apart, changes };
}
