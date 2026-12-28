// Which comments a join puts in, takes out, writes anew or settles: what `theirs` did to those of `base`, by the ids they
// have in `theirs` and in `now`.
import { NO_REMARKS, type Remarks } from "@agentic-office/service/core";
import { commentPairs, saidIn, type Said } from "../comments.ts";
import type { Pairs } from "../compare/compare.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Taken } from "./asked.ts";

/** A comment or an answer, by the id the core knows it by. */
interface Remark {
  readonly id: string;
  /** The comment that an answer is to; a comment's own id. */
  readonly first: string;
  readonly text: string;
  readonly resolved: boolean;
  readonly line: Laid;
}
const bare = (id: string): string => id.replace(/^cmt:/u, "");
const remark = ({ line, of, said }: Said): Remark => ({ id: bare(said.id), first: bare(of.id), text: said.text, resolved: of.settled, line });

/** A comment that one side took out and the other wrote in, or that both wrote anew: its words in each, and whose stand. */
export interface RemarkClash {
  readonly base: Remark | null;
  readonly theirs: Remark | null;
  readonly now: Remark | null;
  readonly stands: "now" | "theirs";
  /** What was written in a comment that the other side took out. */
  readonly wrote: readonly string[];
}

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

/**
 * What of `theirs` comes into `now`, and the comments over which the two sides meet: words that somebody wrote in one
 * stand, whoever took it out, and of two wordings it is that of the side that `prefer` names. `asked`: the changes that
 * are asked for; null for all.
 */
export function remarksOf(B: Layout, T: Layout, N: Layout, theirs: Pairs, now: Pairs, mine: () => Pairs, asked: readonly Taken[] | null, prefer: "now" | "theirs"): { readonly remarks: Remarks; readonly clashes: readonly RemarkClash[]; readonly wrote: ReadonlySet<string> } {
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
  const own = commentsBetween(B, N, now);
  const wrote = [...own.added, ...own.pairs.flatMap((p) => (p.was.text === p.is.text ? [] : [p.is]))];
  if (did.pairs.length + gone.length + news.length + wrote.length === 0) return { remarks: NO_REMARKS, clashes: [], wrote: new Set() };
  const inNow = new Map(own.pairs.map((p) => [p.was.id, p.is] as const));
  // One that both put in is there already, and so is an answer, wherever its comment went meanwhile.
  const twins = news.length === 0 ? [] : commentsBetween(T, N, mine()).pairs.filter((p) => p.was.text === p.is.text);
  const there = new Set(twins.flatMap((p) => ((!p.elsewhere && !p.shifted) || p.was.id !== p.was.first ? [p.was.id] : [])));
  /** The comment of `now` that one of `theirs` is. */
  const mineOf = (id: string): string | undefined => inNow.get(did.pairs.find((p) => p.is.id === id)?.was.id ?? "")?.id ?? twins.find((p) => p.was.id === id && there.has(id))?.is.id;
  const added = news.filter((n) => !there.has(n.id));
  const both = changed.flatMap(({ was, is, elsewhere }) => {
    const to = inNow.get(was.id);
    return to === undefined ? [] : [{ was, theirs: is, now: to, elsewhere }];
  });
  const clashes: RemarkClash[] = [];
  // `theirs` took out a comment, or an answer, that somebody wrote in here.
  const stays = new Set<string>();
  for (const c of gone) {
    const n = inNow.get(c.id);
    const some = n === undefined ? [] : wrote.filter((w) => w.id === n.id || (n.id === n.first && w.first === n.id));
    if (n === undefined || some.length === 0) continue;
    for (const g of gone) if (g.id === c.id || g.first === c.id) stays.add(g.id);
    if (!clashes.some((x) => x.now?.first === n.first && x.now.id === n.first)) clashes.push({ base: c, theirs: null, now: n, stands: "now", wrote: some.map((w) => w.text) });
  }
  // `theirs` wrote in one that was taken out here: it comes back with its answers.
  const back = new Set<string>();
  const [of, ofBase] = [[...saidIn(T).values()].map(remark), new Map(did.pairs.map((p) => [p.is.id, p.was] as const))];
  const lacks = (r: Remark): boolean => ofBase.has(r.id) && !inNow.has(ofBase.get(r.id)?.id ?? "");
  for (const w of [...added, ...changed.flatMap((p) => (p.was.text === p.is.text ? [] : [p.is]))]) {
    const first = of.find((r) => r.id === w.first);
    const lost = first !== undefined && lacks(first) ? first : lacks(w) ? w : undefined;
    if (lost === undefined) continue;
    for (const r of of) if (r.id === w.id || r.id === lost.id || r.first === lost.id) back.add(r.id);
    const known = clashes.findIndex((x) => x.theirs?.id === lost.id);
    if (known < 0) clashes.push({ base: ofBase.get(lost.id) ?? null, theirs: lost, now: null, stands: "theirs", wrote: [w.text] });
    else clashes[known] = { ...(clashes[known] as RemarkClash), wrote: [...(clashes[known]?.wrote ?? []), w.text] };
  }
  const reworded = both.filter((x) => x.was.text !== x.theirs.text && x.now.text !== x.theirs.text);
  for (const x of reworded) if (x.now.text !== x.was.text) clashes.push({ base: x.was, theirs: x.theirs, now: x.now, stands: prefer, wrote: [] });
  // One that `theirs` has still, on other lines, needs none that went there.
  const lives = new Set(own.pairs.flatMap((p) => (did.pairs.some((q) => q.was.id === p.was.id) ? [p.is.id] : [])));
  const comes = new Set([...added.map((n) => n.id), ...back]);
  // An answer stands where its comment does here.
  const answers = of.flatMap((r) => {
    const to = !comes.has(r.id) || r.first === r.id || comes.has(r.first) ? undefined : mineOf(r.first);
    return to === undefined ? [] : [{ theirs: r.id, to }];
  });
  return {
    remarks: {
      added: [...comes].filter((id) => !answers.some((a) => a.theirs === id)),
      answers,
      gone: gone.flatMap((c) => (stays.has(c.id) ? [] : (inNow.get(c.id)?.id ?? []))),
      moved: both.filter((x) => x.elsewhere).map((x) => ({ theirs: x.theirs.id, now: x.now.id })),
      changed: reworded.filter((x) => x.now.text === x.was.text || prefer === "theirs").map((x) => ({ theirs: x.theirs.id, now: x.now.id })),
      settled: both.filter((x) => x.was.resolved !== x.theirs.resolved && x.now.resolved === x.was.resolved).map((x) => ({ now: x.now.id, done: x.theirs.resolved })),
      same: did.pairs.flatMap(({ was, is, elsewhere, shifted }) => {
        const to = inNow.get(was.id);
        return elsewhere || to === undefined ? [] : [{ base: was.id, theirs: is.id, now: to.id, shifted: shifted && takes(was, is) }];
      }),
      wrote: [...new Set(wrote.flatMap((w) => (lives.has(w.first) ? [] : [w.id, w.first])))],
    },
    clashes,
    wrote: new Set(wrote.flatMap((w) => [w.id, w.first])),
  };
}
