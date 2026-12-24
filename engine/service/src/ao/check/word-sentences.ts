// The sentences somebody took out of a paragraph that stands on, each as a whole and with nothing written in its place:
// a note, a comment or a link that stood on one of them went with it, as with a paragraph that is cut.
import { outermost, type Named } from "../../core/index.ts";
import { textContent } from "../../core/xml/index.ts";
import type { ParaPairs, TextPara } from "./word-read.ts";

const sentencesIn = (p: TextPara): string[] => p.said.split(/(?<=[.!?…]["”’)\]]*)\s+/u).filter((s) => s !== "");
/** The letters and figures alone, which the file's own text and the words a reader sees have alike. */
const lettersIn = (t: string): string => t.replace(/[^\p{L}\p{N}]/gu, "");

const mark = (p: TextPara, k: number): string => `sentence ${p.index}.${k}`;

/** The sentence that a token of a paragraph stands on, as a mark: the one it follows, or with `opens` the one it begins or is a part of. None where nobody can tell. */
export function sentenceAt(p: TextPara, n: Named, at: number, opens: boolean): string[] {
  const texts = outermost(n, p.para.at, "w:t").map((t) => ({ t, letters: lettersIn(textContent(n.t, t)).length }));
  const ends: number[] = [];
  for (const s of sentencesIn(p)) ends.push((ends.at(-1) ?? 0) + lettersIn(s).length);
  if (ends.length < 2 || texts.reduce((sum, { letters }) => sum + letters, 0) !== ends.at(-1)) return [];
  const before = texts.filter(({ t }) => t < at).reduce((sum, { letters }) => sum + letters, 0);
  const k = ends.findIndex((end) => (opens ? before < end : before <= end));
  return k < 0 || (before === 0 && !opens) ? [] : [mark(p, k)];
}

/** The sentences taken out of the paragraphs that stand on, where all that is left stood there before in this order. */
export function cutSentences({ to }: ParaPairs): string[] {
  return [...to].flatMap(([old, now]) => {
    if (old.said === now.said) return [];
    const [were, are] = [sentencesIn(old), sentencesIn(now)];
    let next = 0;
    const gone = were.flatMap((s, k) => {
      if (s !== are[next]) return [mark(old, k)];
      next++;
      return [];
    });
    return next === are.length ? gone : [];
  });
}
