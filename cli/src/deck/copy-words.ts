// A copied slide's words in the notation of the new slide's file. A line leaves unprinted the marks its place gives all
// its words, a class of bold cards say, and a look the copy has a second time may be one place's own there and no longer
// here: so the two files may show the same bold words with ** and without. What the copy's line changes is laid on the
// words as the new slide's file shows them.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import { markedText, matchText, parseInline } from "@agentic-office/contracts/marks";

const marksIn = (tokens: readonly InlineToken[]): Mark[] =>
  tokens.flatMap((t) => (t.t === "link" ? marksIn(t.children) : t.t === "text" ? [...t.marks] : []));

const marked = (tokens: readonly InlineToken[], to: (marks: readonly Mark[]) => Mark[]): InlineToken[] =>
  tokens.map((t) =>
    t.t === "link" ? { ...t, children: marked(t.children, to) } : t.t === "text" ? { ...t, marks: to(t.marks) } : t,
  );

/** What stands before the first mark in both, a bullet's sign or the colon after a box. */
function leadOf(a: string, b: string): string {
  let n = 0;
  while (n < a.length && a[n] === b[n] && !/[*_~<[\\]/u.test(a[n] ?? "")) n++;
  return a.slice(0, n);
}

/** `mine`, the copy's words of a line the original's file has as `was` and the new slide's as `now`, as that file has them. */
export function wordsOnto(was: string, mine: string, now: string): string {
  if (mine === was) return now;
  if (matchText(was) !== matchText(now)) {
    // Words the copy was made with stand there already; plain ones ask nothing of the marks the file shows on them.
    return matchText(mine) === mine && mine === matchText(now) ? now : mine;
  }
  const [had, has] = [was, now].map((t) => new Set(marksIn(parseInline(t).tokens))) as [Set<Mark>, Set<Mark>];
  const on = [...has].filter((m) => !had.has(m));
  const off = [...had].filter((m) => !has.has(m));
  if (on.length + off.length === 0) return mine;
  const lead = leadOf(was, now);
  const at = mine.startsWith(lead) ? lead.length : 0;
  const to = (marks: readonly Mark[]): Mark[] => [
    ...marks.filter((m) => !off.includes(m)),
    ...on.filter((m) => !marks.includes(m)),
  ];
  return mine.slice(0, at) + markedText(marked(parseInline(mine.slice(at)).tokens, to), []);
}

/** A line of words alone, a paragraph's or a table row's, each anchor's words laid onto the new slide's. */
export function lineOnto(was: string, mine: string, now: string): string {
  const parts = (line: string): string[] => line.split(/(\{[a-z0-9]+\} ?|(?<!\\) \| ?)/u);
  const [w, c, n] = [parts(was), parts(mine), parts(now)];
  return w.length === c.length && c.length === n.length
    ? c.map((x, i) => (i % 2 === 1 ? x : wordsOnto(w[i] ?? "", x, n[i] ?? ""))).join("")
    : mine;
}
