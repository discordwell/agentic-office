// Which of the document's ↳ lines a line the agent wrote in their place is: the one whose number it keeps, whose words
// it repeats, or, where it is typed as a reviewer's pending change, the comment that change is set aside in. Where it
// stands says nothing: a ↳ line typed in place of three others is none of them for that.
import { readAttach, type AttachFact } from "../parse/attach.ts";
import { readCommentLine } from "../render/attach.ts";

type Of<K extends AttachFact["k"]> = Extract<AttachFact, { k: K }>;
const isComment = (f: AttachFact): f is Of<"comment"> | Of<"take"> =>
  f.k === "comment" || f.k === "take";
const isChange = (f: AttachFact): f is Of<"pending"> | Of<"leave"> =>
  f.k === "pending" || f.k === "leave";

/** The words of a line, its signs left out. */
const wordsOf = (raw: string): string[] => raw.match(/[\p{L}\p{N}#]+/gu) ?? [];

/** Most of the document's words stand in the agent's line: a line reworded in no form a save writes. */
function mostWords(now: string, was: string): boolean {
  const left = wordsOf(now);
  const words = wordsOf(was);
  const kept = words.filter((w) => {
    const k = left.indexOf(w);
    if (k >= 0) left.splice(k, 1);
    return k >= 0;
  });
  return kept.length * 2 > words.length;
}

/** The change a set-aside comment's line says is the one the agent's line is typed as: its reviewer's, of its words. */
function setAside(f: Of<"pending"> | Of<"leave">, was: string): boolean {
  const take = readCommentLine(was)?.take ?? null;
  if (take === null || f.author !== take.reviewer || f.text === null) return false;
  return f.text !== "" && [take.said.deleted, take.said.inserted].includes(f.text);
}

/** How surely the agent's line is the document's: 3 by its number or its words, 2 by the change it says, 1 by most of its words, 0 not. */
function sure(now: string, was: string): number {
  const [n, w] = [readAttach(now), readAttach(was)];
  if (isComment(w)) {
    if (isComment(n) && (n.id === w.id || (w.text !== "" && n.text === w.text))) return 3;
    if (isChange(n)) return setAside(n, was) ? 2 : 0;
  }
  if (isChange(w) && isChange(n)) {
    if (n.kind === w.kind && n.text === w.text) return 3;
    return n.kind === w.kind && n.author === w.author && n.date === w.date ? 2 : 0;
  }
  if (n.k === "reply" && w.k === "reply" && n.to === w.to) return n.text === w.text ? 3 : 1;
  return n.k === w.k || n.k === "other" ? Number(mostWords(now, was)) : 0;
}

/** The index in `gone` of the document's line that the agent's line `now` is, the first of several alike; else -1. */
export function rewrittenOf(now: string, gone: readonly string[]): number {
  const by = gone.map((was) => sure(now, was));
  const best = Math.max(0, ...by);
  return best === 0 ? -1 : by.indexOf(best);
}
