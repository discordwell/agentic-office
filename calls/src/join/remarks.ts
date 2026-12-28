// Which comments a join puts in, takes out, writes anew or settles: what `theirs` did to those of `base`, by the ids they
// have in `theirs` and in `now`. A comment that one side took out, alone or with its line, stays where the other has said
// something to it since: nobody has taken out words that they had not seen.
import { NO_REMARKS, type Remarks } from "@agentic-office/service/core";
import { commentPairs, IN_MARGIN, isMargin, saidIn, type Said } from "../comments.ts";
import type { Pairs } from "../compare/compare.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Comment, Note } from "../types.ts";
import type { Taken } from "./asked.ts";

/** A comment or an answer, by the id the core knows it by. */
interface Remark {
  readonly id: string;
  /** The comment it is an answer to, or itself. */
  readonly root: string;
  readonly text: string;
  readonly resolved: boolean;
  readonly line: Laid;
  /** Who said it, and when. */
  readonly by: string;
}
const bare = (id: string): string => id.replace(/^cmt:/u, "");
const remark = ({ of, said, line }: Said): Remark => ({ id: bare(said.id), root: bare(of.id), text: said.text, resolved: of.settled, line, by: `${said.author} ${said.date}` });
const remarksIn = (l: Layout): Remark[] => [...saidIn(l).values()].map(remark);

/** A comment that one side took out or wrote anew, and the other too or spoke to. */
export interface RemarkMet {
  /** Its id in the file of `side`, on a line of that one. */
  readonly comment: string;
  readonly side: "theirs" | "now";
  readonly line: Laid;
  /** The comment with its answers as each file has them, a line for each; null where it is gone. */
  readonly base: string | null;
  readonly theirs: string | null;
  readonly now: string | null;
  /** Null: whose the caller prefers. */
  readonly stands: "theirs" | "now" | null;
  /** What was said there since, each by its words. */
  readonly said: readonly string[];
}

interface Pair {
  readonly was: Remark;
  readonly is: Remark;
  readonly elsewhere: boolean;
  readonly shifted: boolean;
}
/** What one file has otherwise of the other's comments: those of both, and whether each is on another line now, or on other words of its own. */
function commentsBetween(before: Layout, after: Layout, { nowOf, units }: Pairs): { readonly added: readonly Remark[]; readonly gone: readonly Remark[]; readonly pairs: readonly Pair[] } {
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
const isReworded = ({ was, is }: Pair): boolean => was.text !== is.text;

/** `asked`: the changes that are asked for; null for all. */
export function remarksOf(B: Layout, T: Layout, N: Layout, theirs: Pairs, now: Pairs, mine: () => Pairs, asked: readonly Taken[] | null, prefer: "now" | "theirs"): { readonly remarks: Remarks; readonly met: readonly RemarkMet[] } {
  const [did, own] = [commentsBetween(B, T, theirs), commentsBetween(B, N, now)];
  /** Whether what became of a comment is asked for: by its words, and by its id where another reads the same. */
  const takes = (was: Remark | null, is: Remark | null): boolean => {
    if (asked === null) return true;
    const found = asked.filter((t) => t.c.comment !== undefined && t.was === (was?.text ?? null) && t.is === (is?.text ?? null));
    const alike = [...did.added.map((n) => [null, n] as const), ...did.gone.map((c) => [c, null] as const), ...did.pairs.map((p) => [p.was, p.is] as const)];
    const alone = alike.filter(([p, q]) => p?.text === was?.text && q?.text === is?.text).length === 1;
    return found.some((t) => alone || [was, is].some((x) => x !== null && t.c.comment === `cmt:${x.id}`));
  };
  const [inTheirs, inNow] = [did, own].map(({ pairs }) => new Map(pairs.map((p) => [p.was.id, p.is] as const))) as [Map<string, Remark>, Map<string, Remark>];
  const [allB, allT, allN] = [remarksIn(B), remarksIn(T), remarksIn(N)];
  const thread = (all: readonly Remark[], root: string | undefined): string | null => (root === undefined ? null : all.filter((r) => r.root === root).map((r) => r.text).join("\n"));
  const met: RemarkMet[] = [];
  // What `now` said since, by the comment it said it to.
  const words = [...own.added, ...own.pairs.filter(isReworded).map((p) => p.is)];
  const heard = new Set(words.map((r) => r.root));
  const asGone = did.gone.filter((c) => takes(c, null));
  const spoken = new Set(asGone.flatMap((c) => (c.id === c.root && heard.has(inNow.get(c.id)?.id ?? "") ? [c.id] : [])));
  for (const c of asGone.filter((x) => spoken.has(x.id))) {
    const is = inNow.get(c.id) as Remark;
    met.push({ comment: is.id, side: "now", line: is.line, base: thread(allB, c.id), theirs: null, now: thread(allN, is.id), stands: "now", said: words.filter((r) => r.root === is.id).map((r) => r.text) });
  }
  const rewordedByNow = new Set(own.pairs.filter(isReworded).map((p) => p.was.id));
  const gone = asGone.filter((c) => !spoken.has(c.root) && !rewordedByNow.has(c.id));

  const changed = did.pairs.filter((p) => (p.elsewhere || p.was.text !== p.is.text || p.was.resolved !== p.is.resolved) && takes(p.was, p.is));
  // One that both put in is there already, on whatever words it is by now.
  const added = did.added.filter((n) => takes(null, n));
  const there = added.length === 0 ? new Set<string>() : new Set(commentsBetween(T, N, mine()).pairs.flatMap((p) => (p.was.text === p.is.text && ((!p.elsewhere && !p.shifted) || (p.was.by === p.is.by && own.added.some((r) => r.id === p.is.id))) ? [p.was.id] : [])));
  const news = added.filter((n) => !there.has(n.id));
  // What `theirs` said to a comment that `now` took out: it comes back with all that was said to it.
  const wasIn = new Map([...inTheirs].map(([was, is]) => [is.id, was] as const));
  const lost = (r: Remark): boolean => wasIn.has(r.root) && !inNow.has(wasIn.get(r.root) ?? "");
  const theirWords = [...news, ...changed.filter(isReworded).map((p) => p.is)];
  const back = new Set(theirWords.filter(lost).map((r) => r.root));
  for (const root of back) {
    const is = allT.find((r) => r.id === root);
    if (is !== undefined) met.push({ comment: root, side: "theirs", line: is.line, base: thread(allB, wasIn.get(root)), theirs: thread(allT, root), now: null, stands: "theirs", said: theirWords.filter((r) => r.root === root).map((r) => r.text) });
  }
  // A new one, for the clash of its line where the other took that out.
  for (const [side, some] of [["theirs", news], ["now", own.added]] as const)
    for (const r of some) if (!met.some((m) => m.side === side && m.comment === r.root)) met.push({ comment: r.id, side, line: r.line, base: null, theirs: side === "theirs" ? r.text : null, now: side === "now" ? r.text : null, stands: side, said: [r.text] });
  if (did.pairs.length + gone.length + news.length + heard.size === 0) return { remarks: NO_REMARKS, met };
  const moved = changed.flatMap(({ was, is, elsewhere }) => {
    const to = inNow.get(was.id);
    return elsewhere && to !== undefined ? [{ was, theirs: is, now: to }] : [];
  });
  const stays = changed.flatMap(({ was, is }) => {
    const to = inNow.get(was.id);
    return to === undefined ? [] : [{ was, theirs: is, now: to }];
  });
  const [turns, both] = [stays.filter((x) => x.was.text !== x.theirs.text && x.now.text !== x.theirs.text), (x: (typeof stays)[number]): boolean => x.now.text !== x.was.text];
  for (const x of turns.filter(both)) met.push({ comment: x.now.id, side: "now", line: x.now.line, base: x.was.text, theirs: x.theirs.text, now: x.now.text, stands: null, said: [] });
  return {
    met,
    remarks: {
      added: [...new Set([...news, ...allT.filter((r) => back.has(r.root))].map((n) => n.id))],
      gone: gone.flatMap((c) => {
        const now = inNow.get(c.id)?.id;
        return now === undefined ? [] : [{ base: c.id, now, went: asked === null && !theirs.nowOf.has(c.line) }];
      }),
      moved: moved.map((m) => ({ base: m.was.id, theirs: m.theirs.id, now: m.now.id, held: heard.has(m.now.root) })),
      newer: { theirs: theirWords.map((r) => r.id), now: words.map((r) => r.id) },
      changed: turns.filter((x) => !both(x) || prefer === "theirs").map((x) => ({ theirs: x.theirs.id, now: x.now.id })),
      settled: stays.filter((x) => x.was.resolved !== x.theirs.resolved && x.now.resolved === x.was.resolved).map((x) => ({ now: x.now.id, done: x.theirs.resolved })),
      same: did.pairs.flatMap(({ was, is, elsewhere, shifted }) => {
        const to = inNow.get(was.id);
        return elsewhere || to === undefined ? [] : [{ base: was.id, theirs: is.id, now: to.id, shifted: shifted && takes(was, is) }];
      }),
    },
  };
}

/** The comments that a file has in its heads and feet, where Word holds none, and `base` has not. */
export function inMargins(base: Layout, file: Layout): Comment[] {
  const own = (l: Layout): Comment[] => l.lines.flatMap((x) => (isMargin(x) ? x.comments : []));
  const had = new Set(own(base).map((c) => c.id));
  return own(file).filter((c) => !had.has(c.id));
}
/** What a caller is told of one that is left out: all that it says, since the file does not have it. */
export const marginNote = ({ author, text, answers }: Comment): Note => {
  const more = answers.length === 0 ? "" : `, with the ${answers.length === 1 ? "answer" : "answers"} ${answers.map((a) => `"${a.text}"${a.author === "" ? "" : ` by ${a.author}`}`).join(", ")}`;
  return { code: "no_comment_here", line: null, said: `The comment "${text}"${author === "" ? "" : ` by ${author}`}${more} is left out: ${IN_MARGIN.said} Put it on a line of the body.` };
};
