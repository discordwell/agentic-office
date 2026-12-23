// A work in a Word file's list of references that lost its DOI while its entry stands, written anew in another style:
// told where the other works kept theirs, so that a style without them is none.
import { cut, listed, wordRead, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const DOI = /\b10\.\d{4,9}\/[^\s"<>]+/giu;
const doisIn = (text: string): string[] => (text.match(DOI) ?? []).map((d) => d.replace(/[.,;)\]]+$/u, ""));
const wordsIn = (text: string): Set<string> => new Set(text.replace(DOI, " ").toLowerCase().match(/\p{L}{4,}/gu) ?? []);
/** The share of an entry's words that another holds, from which on it is that entry. */
const SAME = 0.7;
/** An entry has more words than this, or no other tells it. */
const LEAST = 5;
const NAMED = 3;

export function lostDois({ was, now }: WordLook): Finding[] {
  if (was === null) return [];
  const [olds, news] = [was, now].map((doc) => wordRead(doc).paras.map((p) => p.said)) as [string[], string[]];
  const kept = new Set(news.flatMap(doisIn).map((d) => d.toLowerCase()));
  const all = olds.flatMap((text) => doisIn(text).map((doi) => ({ text, doi })));
  const gone = all.filter((o) => !kept.has(o.doi.toLowerCase()));
  if (gone.length === 0 || gone.length * 3 > all.length) return [];
  const entries = news.filter((t) => doisIn(t).length === 0).map((text) => ({ text, words: wordsIn(text) }));
  const lost = gone.flatMap(({ text, doi }) => {
    const own = [...wordsIn(text)];
    const entry = own.length < LEAST ? undefined : entries.find(({ words }) => own.filter((w) => words.has(w)).length >= own.length * SAME);
    return entry === undefined ? [] : [{ doi, entry: entry.text }];
  });
  if (lost.length === 0) return [];
  const some = lost.slice(0, NAMED).map((l) => `"${cut(l.entry, 40)}" its ${l.doi}`);
  return [
    {
      key: `lost dois ${lost.map((l) => l.doi).join("|")}`,
      at: "the references",
      seen: `${lost.length === 1 ? "one has" : `${lost.length} have`} lost the DOI it had, where the others kept theirs: ${listed(some)}${lost.length > NAMED ? ` and ${lost.length - NAMED} more` : ""}`,
      fix: "Put it back at the entry's end, in the form the others have",
      rank: 1,
    },
  ];
}
