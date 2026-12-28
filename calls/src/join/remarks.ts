// Which comments a join puts in, takes out, writes anew or settles: what `theirs` did to those of `base`, by the ids they
// have in `theirs` and in `now`.
import type { Remarks } from "@agentic-office/service/core";
import { commentsBetween } from "../compare/beside.ts";
import type { Pairs } from "../compare/compare.ts";
import type { Layout } from "../layout.ts";
import type { WordChange } from "../types.ts";

/** `asked`: the changes that are asked for; null for all. */
export function remarksOf(B: Layout, T: Layout, N: Layout, theirs: Pairs, now: Pairs, mine: () => Pairs, asked: readonly WordChange[] | null): Remarks {
  const did = commentsBetween(B, T, theirs);
  const takes = (was: string | null, is: string | null): boolean => asked === null || asked.some((c) => c.kind === "comment" && c.was === was && c.now === is);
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
