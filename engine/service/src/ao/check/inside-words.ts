// Words that a replacement went into: a script that puts "Elm" for "Ash" wherever the letters stand makes "celm" of
// "cash" and "welmes" of "washes", and "Q20" of "Q10" where it puts "Q2" for "Q1". Known by the words of both files
// alone. "Ash" is gone, inside other words too, as no person would leave it; and what the replacement makes of "cash" is
// new, and stands where "cash" stood. Where only words that begin with the old one tell, nothing is said, as "managers" goes with "manager" and
// "Waterside" may be named for "Water", nor of words made of two, "subcontractor".

/** A word and what it became, by the replacement that went into it. */
export interface Inside {
  readonly was: string;
  readonly now: string;
  readonly from: string;
  readonly to: string;
}

import { cut, some, type Finding } from "./things.ts";

/** Words of scripts that part theirs, with the figures of a code. */
const WORD = /[\p{Script=Latin}\p{Script=Cyrillic}\p{Script=Greek}\p{M}\p{Nd}]+/gu;
/** Letters before the old word from which on they may be a word of their own, as in "workbook". */
const OWN = 3;
/** Shorter than this, two words must tell. */
const SHORT = 3;
/** Words that went or came past which a file is written anew. */
const MOST = 4000;
/** Letters past which a run of them is no word, as a picture's bytes written into a cell. */
const LONGEST = 80;
const PREFIXES: ReadonlySet<string> = new Set(["anti", "auto", "bi", "by", "co", "de", "dis", "em", "en", "ex", "ge", "im", "in", "inter", "mid", "mis", "multi", "non", "on", "out", "over", "per", "post", "pre", "pro", "re", "semi", "sub", "super", "tri", "un", "under", "up", "ver"]);
/** What a word takes on as it is bent, behind the word itself. */
const ENDING = /^(?:[’']?s|es|ed|d|ing|er|ers|or|ly|n|en|e|r|y|al|ial|ship|ships|less|ful)$/u;

/** The words of each text, in its order. */
const wordsOf = (texts: readonly string[]): string[][] => texts.map((t) => [...t.normalize("NFC").matchAll(WORD)].map(([w]) => w));
const timesIn = (texts: readonly string[][]): Map<string, number> => {
  const out = new Map<string, number>();
  for (const w of texts.flat()) out.set(w, (out.get(w) ?? 0) + 1);
  return out;
};
/** Each word with the one before it, each with the one behind it, and those that stand alone. */
const besides = (texts: readonly string[][]): Set<string> => new Set(texts.flatMap((ws) => (ws.length === 1 ? [` ${ws[0]} `] : ws.slice(1).map((w, k) => `${ws[k]} ${w}`))));
const ends = /\p{Nd}$/u;
const begins = /^\p{Nd}/u;

export function replacedInside(was: readonly string[], now: readonly string[]): Inside[] {
  const [before, after] = [wordsOf(was), wordsOf(now)];
  const [old, all] = [new Set(before.flat()), new Set(after.flat())];
  const apart = (a: ReadonlySet<string>, b: ReadonlySet<string>): string[] => [...a].filter((w) => w.length <= LONGEST && !b.has(w));
  const [gone, come] = [apart(old, all), apart(all, old)];
  if (gone.length > MOST || come.length > MOST) return [];
  const known = new Set([...old, ...all].map((w) => w.toLowerCase()));
  // Whoever replaces "Ash" may replace "ash" too, which stands nowhere by itself.
  const whole = new Map(gone.filter((w) => /\p{L}/u.test(w)).map((w) => [w.toLowerCase(), w] as const));
  const [had, has] = [timesIn(before), timesIn(after)];
  const put = new Set([...has].filter(([w, n]) => w.length > 1 && n > (had.get(w) ?? 0)).flatMap(([w]) => [w, w.toLowerCase()]));
  const byStart = Map.groupBy(come, (w) => w.charAt(0));
  /** What the replacement of these letters by a word that rose can have made of a word. */
  const madeOf = (w: string, x: string): { readonly made: string; readonly y: string }[] => {
    const [p, times, s] = [w.slice(0, w.indexOf(x)), w.split(x).length - 1, w.slice(w.lastIndexOf(x) + x.length)];
    return (p === "" ? come : (byStart.get(p.charAt(0)) ?? [])).flatMap((made) => {
      const long = (made.length - w.length) / times + x.length;
      if (!Number.isInteger(long) || long < 2 || !made.startsWith(p) || !made.endsWith(s)) return [];
      const y = made.slice(p.length, p.length + long);
      return y !== x && put.has(y) && w.replaceAll(x, y) === made ? [{ made, y }] : [];
    });
  };
  /** The new word as it stands by itself, "Elm" for the "elm" in "celm". */
  const named = (by: string, y: string): string => (/^\p{Lu}/u.test(by) ? ([...all].find((w) => w.toLowerCase() === y && w !== y) ?? y) : y);
  /** Whether the letters are gone from every word but those that the new ones bring. */
  const isGone = (x: string, y: string): boolean => ![...all].some((w) => w.replaceAll(y, "").includes(x));
  const [stood, stand] = [besides(before), besides(after)];
  /** Whether what became of a word stands beside what became of the word next to it. */
  const isInPlace = (w: string, x: string, y: string): boolean => [...stood].some((two) => two.split(" ").includes(w) && stand.has(two.replaceAll(x, y)));
  const isOwn = (p: string, x: string, s: string): boolean =>
    p === "" ? !(ends.test(x) && begins.test(s)) : PREFIXES.has(p.toLowerCase()) || (p.length >= OWN && known.has(p.toLowerCase())) || (/\p{Ll}$/u.test(p) && /^\p{Lu}/u.test(x));
  const sure: Inside[] = [];
  const beside: Inside[] = [];
  for (const w of gone)
    for (let from = 0; from <= w.length - 2; from++)
      for (let to = from + 2; to <= w.length; to++) {
        const x = w.slice(from, to);
        const by = to - from === w.length ? undefined : whole.get(x.toLowerCase());
        if (by === undefined) continue;
        const [p, s] = [w.slice(0, from), w.slice(to)];
        for (const { made, y } of madeOf(w, x)) {
          if (!isGone(x, y) || !isInPlace(w, x, y)) continue;
          if (!isOwn(p, x, s)) sure.push({ was: w, now: made, from: by, to: named(by, y) });
          else if (p === "" && !ENDING.test(s)) beside.push({ was: w, now: made, from: by, to: named(by, y) });
        }
      }
  const key = (o: Inside): string => `${o.from} ${o.to}`.toLowerCase();
  const told = Map.groupBy(sure, key);
  return [...told].flatMap(([k, found]) => ((found[0]?.from.length ?? 0) >= SHORT || found.length > 1 ? [...found, ...beside.filter((b) => key(b) === k)] : []));
}

/** The words of a file that a replacement went into, in one line a replacement. `at`: what holds them. */
export const insideWords = (at: string, was: readonly string[], now: readonly string[]): Finding[] =>
  [...Map.groupBy(replacedInside(was, now), (o) => `${o.from} ${o.to}`.toLowerCase())].map(([key, all]) => {
    const [first] = all as [Inside];
    return {
      key: `inside words ${key}`,
      at,
      seen: `"${first.to}" went into other words as it took the place of "${first.from}": ${some(all.map((o) => `"${cut(o.was, 32)}" is "${cut(o.now, 32)}" now`))}`,
      fix: `Put those words back, and replace whole words alone (Python: re.sub(r"\\b${first.from}\\b", "${first.to}", text))`,
      rank: 0 as const,
    };
  });
