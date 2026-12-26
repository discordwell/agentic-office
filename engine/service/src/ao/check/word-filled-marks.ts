// Places of a Word file that were filled in and still wear the mark of a place to fill in: a template has "[Client name]"
// in yellow, or in red, and a script that writes the name into the same run leaves the yellow on it. Only a highlight or
// a colour that nothing but such places had is one, and words that say that something is still open may keep it.
import { cut, some, type Finding } from "./things.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";
import { wordsOf, type Look } from "./word-words.ts";

const PLACES = /\[[^[\]]+\]|\{+[^{}]+\}+|<+[^<>]+>+|«[^»]+»|[_.…]{3,}|(?<!\p{L})[xX]{2,}(?!\p{L})/gu;
/** Whether marked words are places to fill in and nothing more. */
const isPlace = (words: string): boolean => words.search(PLACES) >= 0 && !/[\p{L}\p{N}]/u.test(words.replace(PLACES, ""));
const OPEN = /\?|(?<!\p{L})(?:tb[acd]|to be|confirm\p{L}*|agree\p{L}*|open|pending|missing|(?:un|not (?:yet )?)known|awaiting|offen|fehlt|folgt|confirmer|compléter)(?!\p{L})|[[\]_]/iu;

const MARKS: readonly { readonly of: (l: Look) => string; readonly said: (value: string) => string; readonly fix: (them: string) => string }[] = [
  { of: (l) => l.highlight, said: (v) => `highlighted ${v}`, fix: (them) => `Take the highlight off ${them} (python-docx: run.font.highlight_color = None)` },
  { of: (l) => l.colour, said: (v) => `in the colour ${v}`, fix: (them) => `Give ${them} the colour of the text round ${them}` },
];

/** The words of a paragraph in each value of a mark, those side by side as one. */
function marked(p: TextPara, of: (l: Look) => string): Map<string, string[]> {
  const out = new Map<string, string[]>();
  let last = "";
  for (const { text, look } of wordsOf(p)) {
    const value = of(look);
    const all = out.get(value) ?? [];
    if (value !== "") out.set(value, value === last ? [...all.slice(0, -1), `${all.at(-1) ?? ""} ${text}`] : [...all, text]);
    last = value;
  }
  return out;
}

/** The paragraph that a changed one is now: the one paired with it, or the one between the pairs of its neighbours. */
function isNow(was: WordRead, now: WordRead, pairs: ParaPairs): (p: TextPara) => TextPara | undefined {
  const [before, after] = [was, now].map((r) => r.paras.filter((p) => p.words !== "")) as [TextPara[], TextPara[]];
  const [at, to] = [new Map(before.map((p, k) => [p, k])), new Map(after.map((p, k) => [p, k]))];
  return (p) => {
    const own = pairs.to.get(p);
    const k = at.get(p);
    if (own !== undefined || k === undefined) return own;
    const beside = (step: number): number | undefined => { const q = before[k + step]; const x = q === undefined ? undefined : pairs.to.get(q); return x === undefined ? undefined : to.get(x); };
    const [above, below] = [beside(-1), beside(1)];
    return above !== undefined && (below === undefined ? k === before.length - 1 && above === after.length - 2 : below === above + 2) ? after[above + 1] : undefined;
  };
}

export function filledMarks(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const next = isNow(was, now, pairs);
  return MARKS.flatMap(({ of, said, fix }) => {
    const all = was.paras.flatMap((p) => [...marked(p, of)].map(([value, words]) => ({ p, value, words })));
    return [...Map.groupBy(all, (x) => x.value)].flatMap(([value, at]): Finding[] => {
      if (!at.every(({ words }) => words.every(isPlace))) return [];
      const filled = at.flatMap(({ p, words }) => {
        const q = next(p);
        const still = q === undefined ? [] : (marked(q, of).get(value) ?? []);
        const put = still.filter((w) => !isPlace(w) && !OPEN.test(w) && /[\p{L}\p{N}]/u.test(w));
        // More of them than places went are marks of the change's own.
        return put.length > words.length - still.filter(isPlace).length ? [] : put;
      });
      if (filled.length === 0) return [];
      const [one, them] = filled.length === 1 ? [true, "it"] : [false, "them"];
      return [
        {
          ...{ key: `filled marks ${value} ${filled.join("|")}`, at: "the text", rank: 2 as const },
          seen: `${some(filled.map((w) => `"${cut(w.replace(/[\s,.;:]+$/u, ""), 40)}"`))} ${one ? "is" : "are"} still ${said(value)}, as the places to fill in were`,
          fix: `${fix(them)}, unless it is to show what was filled in`,
        },
      ];
    });
  });
}
