// Which comments a join puts in, takes out, writes anew or settles: what `theirs` did to those of `base`, by the ids they
// have in `theirs` and in `now`.
import type { Remarks } from "@agentic-office/service/core";
import { commentPairs, saidIn, type Said } from "../comments.ts";
import type { Pairs } from "../compare/compare.ts";
import type { Layout } from "../layout.ts";
import type { WordChange } from "../types.ts";

/** A comment or an answer, by the id the core knows it by. */
interface Remark {
  readonly id: string;
  readonly text: string;
  readonly resolved: boolean;
}
const remark = ({ of, said }: Said): Remark => ({ id: said.id.replace(/^cmt:/u, ""), text: said.text, resolved: of.settled });

/** What one file has otherwise of the other's comments: those of both have the older file's first, and whether each stands elsewhere now. */
function commentsBetween(before: Layout, after: Layout, { nowOf, units }: Pairs): {
  readonly added: readonly Remark[];
  readonly gone: readonly Remark[];
  readonly pairs: readonly (readonly [Remark, Remark, boolean])[];
} {
  const [old, now, ids] = [saidIn(before), saidIn(after), commentPairs(before, after, nowOf)];
  const back = new Set(ids.values());
  return {
    added: [...now].flatMap(([id, n]) => (back.has(id) ? [] : [remark(n)])),
    gone: [...old].flatMap(([id, c]) => (ids.has(id) ? [] : [remark(c)])),
    pairs: [...old].flatMap(([id, c]) => {
      const n = now.get(ids.get(id) ?? "");
      if (n === undefined) return [];
      const elsewhere = nowOf.get(c.line) !== n.line || (c.of.on !== n.of.on && units.get(c.line)?.words === units.get(n.line)?.words);
      return [[remark(c), remark(n), elsewhere] as const];
    }),
  };
}

/** `asked`: the changes that are asked for; null for all. */
export function remarksOf(B: Layout, T: Layout, N: Layout, theirs: Pairs, now: Pairs, mine: () => Pairs, asked: readonly WordChange[] | null): Remarks {
  const did = commentsBetween(B, T, theirs);
  const takes = (was: string | null, is: string | null): boolean => asked === null || asked.some((c) => c.comment !== undefined && c.was === was && c.now === is);
  const changed = did.pairs.filter(([c, n, elsewhere]) => (elsewhere || c.text !== n.text || c.resolved !== n.resolved) && takes(c.text, n.text));
  const gone = did.gone.filter((c) => takes(c.text, null));
  const news = did.added.filter((n) => takes(null, n.text));
  if (changed.length + gone.length + news.length === 0) return { added: [], gone: [], changed: [], settled: [] };
  const inNow = new Map(commentsBetween(B, N, now).pairs.map(([c, n]) => [c.id, n] as const));
  // One that both put in is there already.
  const there = news.length === 0 ? new Set<string>() : new Set(commentsBetween(T, N, mine()).pairs.flatMap(([c, n, elsewhere]) => (c.text === n.text && !elsewhere ? [c.id] : [])));
  const moved = changed.filter(([c, , elsewhere]) => elsewhere && inNow.has(c.id));
  const stays = changed.flatMap(([c, n, elsewhere]) => {
    const to = inNow.get(c.id);
    return elsewhere || to === undefined ? [] : [{ was: c, theirs: n, now: to }];
  });
  return {
    added: [...news.filter((n) => !there.has(n.id)), ...moved.map(([, n]) => n)].map((n) => n.id),
    gone: [...gone, ...moved.map(([c]) => c)].flatMap((c) => inNow.get(c.id)?.id ?? []),
    changed: stays.filter((x) => x.was.text !== x.theirs.text && x.now.text === x.was.text).map((x) => ({ theirs: x.theirs.id, now: x.now.id })),
    settled: stays.filter((x) => x.was.resolved !== x.theirs.resolved && x.now.resolved === x.was.resolved).map((x) => ({ now: x.now.id, done: x.theirs.resolved })),
  };
}
