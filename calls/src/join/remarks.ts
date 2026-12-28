// Which comments a join puts in, takes out, writes anew or settles: what `theirs` did to those of `base`, by the ids they
// have in `theirs` and in `now`.
import { NO_REMARKS, type Remarks } from "@agentic-office/service/core";
import { commentPairs, saidIn, type Said } from "../comments.ts";
import type { Pairs } from "../compare/compare.ts";
import type { Layout } from "../layout.ts";
import type { Taken } from "./asked.ts";

/** A comment or an answer, by the id the core knows it by. */
interface Remark {
  readonly id: string;
  readonly text: string;
  readonly resolved: boolean;
}
const remark = ({ of, said }: Said): Remark => ({ id: said.id.replace(/^cmt:/u, ""), text: said.text, resolved: of.settled });

/** What one file has otherwise of the other's comments: those of both, and whether each is on another line now, or on other words of its own. */
function commentsBetween(before: Layout, after: Layout, { nowOf, units }: Pairs): {
  readonly added: readonly Remark[];
  readonly gone: readonly Remark[];
  readonly pairs: readonly { readonly was: Remark; readonly is: Remark; readonly elsewhere: boolean; readonly shifted: boolean }[];
} {
  const [old, now, ids] = [saidIn(before), saidIn(after), commentPairs(before, after, nowOf)];
  const back = new Set(ids.values());
  return {
    added: [...now].flatMap(([id, n]) => (back.has(id) ? [] : [remark(n)])),
    gone: [...old].flatMap(([id, c]) => (ids.has(id) ? [] : [remark(c)])),
    pairs: [...old].flatMap(([id, c]) => {
      const n = now.get(ids.get(id) ?? "");
      if (n === undefined) return [];
      const [here, shifted] = [nowOf.get(c.line) === n.line, c.of.on !== n.of.on && units.get(c.line)?.words === units.get(n.line)?.words];
      // In a row it can have gone from one cell to another.
      const elsewhere = !here || (shifted && c.line.kind === "row");
      return [{ was: remark(c), is: remark(n), elsewhere, shifted: shifted && !elsewhere }];
    }),
  };
}

/** `asked`: the changes that are asked for; null for all. */
export function remarksOf(B: Layout, T: Layout, N: Layout, theirs: Pairs, now: Pairs, mine: () => Pairs, asked: readonly Taken[] | null): Remarks {
  const did = commentsBetween(B, T, theirs);
  /** Whether what became of a comment is asked for: by its words, and by its id where another reads the same. */
  const takes = (was: Remark | null, is: Remark | null): boolean => {
    if (asked === null) return true;
    const found = asked.filter((t) => t.c.comment !== undefined && t.was === (was?.text ?? null) && t.is === (is?.text ?? null));
    const alike = [...did.added.map((n) => [null, n] as const), ...did.gone.map((c) => [c, null] as const), ...did.pairs.map((p) => [p.was, p.is] as const)];
    const alone = alike.filter(([p, q]) => p?.text === was?.text && q?.text === is?.text).length === 1;
    return found.some((t) => alone || [was, is].some((x) => x !== null && t.c.comment === `cmt:${x.id}`));
  };
  const changed = did.pairs.filter(({ was, is, elsewhere }) => (elsewhere || was.text !== is.text || was.resolved !== is.resolved) && takes(was, is));
  const gone = did.gone.filter((c) => takes(c, null));
  const news = did.added.filter((n) => takes(null, n));
  if (did.pairs.length + gone.length + news.length === 0) return NO_REMARKS;
  const inNow = new Map(commentsBetween(B, N, now).pairs.map((p) => [p.was.id, p.is] as const));
  // One that both put in is there already.
  const there = news.length === 0 ? new Set<string>() : new Set(commentsBetween(T, N, mine()).pairs.flatMap((p) => (p.was.text === p.is.text && !p.elsewhere && !p.shifted ? [p.was.id] : [])));
  const moved = changed.filter(({ was, elsewhere }) => elsewhere && inNow.has(was.id));
  const stays = changed.flatMap(({ was, is, elsewhere }) => {
    const to = inNow.get(was.id);
    return elsewhere || to === undefined ? [] : [{ was, theirs: is, now: to }];
  });
  return {
    added: [...news.filter((n) => !there.has(n.id)), ...moved.map(({ is }) => is)].map((n) => n.id),
    gone: [...gone, ...moved.map(({ was }) => was)].flatMap((c) => inNow.get(c.id)?.id ?? []),
    changed: stays.filter((x) => x.was.text !== x.theirs.text && x.now.text === x.was.text).map((x) => ({ theirs: x.theirs.id, now: x.now.id })),
    settled: stays.filter((x) => x.was.resolved !== x.theirs.resolved && x.now.resolved === x.was.resolved).map((x) => ({ now: x.now.id, done: x.theirs.resolved })),
    same: did.pairs.flatMap(({ was, is, elsewhere, shifted }) => {
      const to = inNow.get(was.id);
      return elsewhere || to === undefined ? [] : [{ base: was.id, theirs: is.id, now: to.id, shifted: shifted && takes(was, is) }];
    }),
  };
}
