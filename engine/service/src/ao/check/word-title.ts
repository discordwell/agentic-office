// The title a Word file begins with, a line in the style Title over all others, and a file in the look of one that has
// none: it begins with what stands under the title there. A person who opens it sees a text of no name.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, type Finding } from "./things.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";

/** The share of its words that makes a line the same with another date or name. */
const LIKE = 0.5;

const worded = (r: WordRead): TextPara[] => r.paras.filter((p) => /\p{L}/u.test(p.said) && !p.cell);
const styled = (p: TextPara | undefined): boolean => /^title$/iu.test(p?.body?.style ?? "");
const wordsOf = (text: string): Set<string> => new Set(text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);

/** Whether `b` is `a` with another date or name, and no longer text that holds its words. */
function isLike(a: string, b: string): boolean {
  const [of, is] = [wordsOf(a), wordsOf(b)];
  return is.size <= of.size * 2 && [...of].filter((w) => is.has(w)).length >= Math.max(1, of.size * LIKE);
}

/** The words of the title a file begins with; null where its first line is none. */
export function titleOf(doc: OpenDocument): string | null {
  const [first] = worded(wordRead(doc));
  return styled(first) ? (first?.said.trim() ?? null) : null;
}

/** A file that begins with the line under the title of the one it is held against, and has no title anywhere. */
export function untitled(was: OpenDocument, now: OpenDocument): Finding[] {
  const [old, is] = [wordRead(was), wordRead(now)];
  const [title, under] = worded(old);
  const [first] = worded(is);
  if (title === undefined || under === undefined || first === undefined || !styled(title) || first.heading !== null || !isLike(under.said, first.said)) return [];
  const all = is.view.stories.flatMap((s) => s.blocks).flatMap((b) => (b.body.k === "text" ? [b.body.text] : b.body.k === "opaque" ? (b.body.held ?? []).map((h) => h.text) : []));
  if (is.paras.some((p) => styled(p) && p.said.trim() !== "") || all.some((t) => isLike(title.said, t))) return [];
  return [
    {
      key: "untitled",
      at: `the first line ("${cut(first.said)}")`,
      seen: `no title stands over it, where the other file has "${cut(title.said)}" there in the style Title`,
      fix: "Begin with this file's own title in that style, unless it was to have none",
      rank: 2,
    },
  ];
}
