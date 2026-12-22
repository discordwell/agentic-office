// A sentence that calls one part of a chart the largest or the smallest, once the chart's figures changed and another
// part is. Certain, since the part it names was so before, and alone so.
import { figuresIn } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";

export interface Outranked {
  /** The sentence, the part it names, and the part that is so now, each with its value. */
  readonly place: Place;
  readonly at: number;
  readonly part: string;
  /** Whether it calls it the largest; else the smallest. */
  readonly most: boolean;
  readonly value: string;
  readonly now: string;
  readonly over: string;
}

/** Fewer parts than this rank nothing. */
const PARTS = 3;
const words = (list: string): RegExp => new RegExp(`(?<!\\p{L})(?:${list})(?!\\p{L})`, "iu");
const MOST = words(
  "largest|biggest|highest|greatest|größte[mnrs]?|höchste[mnrs]?|plus grande?s?|plus élevée?s?|mayor(?:es)?|más grandes?|más alt[ao]s?|maior(?:es)?|maggior[ei]?|più grand[ei]|più alt[aeio]|grootste|hoogste|största|högsta|største|høyeste|højeste|największ\\p{L}+|najwyższ\\p{L}+",
);
const LEAST = words(
  "smallest|lowest|fewest|kleinste[mnrs]?|niedrigste[mnrs]?|geringste[mnrs]?|plus petite?s?|plus faibles?|menor(?:es)?|más pequeñ[ao]s?|más baj[ao]s?|minor[ei]?|più piccol[aeio]|più bass[aeio]|laagste|minsta|lägsta|mindste|minste|laveste|najmniejsz\\p{L}+|najniższ\\p{L}+",
);
/** What ranks a change of the figures and not the figures. */
const CHANGE =
  /(?<!\p{L})(?:rise|increase|growth|gain|jump|climb|drop|fall|decline|decrease|change|swing|gap|difference|anstieg|zuwachs|rückgang|veränderung|hausse|baisse|croissance|aumento|crecimiento|caída|descenso|crescimento|queda|crescita|calo|groei|stijging|daling|ökning|minskning|vækst|stigning|fald|vekst|økning|nedgang|wzrost\p{L}*|spad\p{L}*)(?!\p{L})/iu;

const key = (text: string): string => ` ${text.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim()} `;
const amount = (cell: string): number | null => {
  const [f, ...more] = figuresIn(cell);
  return f === undefined || more.length > 0 ? null : (/^\s*[-−(]/u.test(cell) ? -1 : 1) * Number(f.n);
};

interface Ranks {
  readonly most: string;
  readonly least: string;
  readonly shown: ReadonlyMap<string, string>;
}
/** The one part with the highest value and the one with the lowest; null where two share it, or a value does not read. */
function ranksOf(series: Place): Ranks | null {
  const [parts, shown] = [series.drawn ?? [], (series.cells ?? []).slice(1)];
  const values = shown.map(amount);
  if (parts.length < PARTS || shown.length !== parts.length || new Set(parts.map(key)).size !== parts.length) return null;
  const all = values.flatMap((v, k) => (v === null ? [] : [{ v, part: parts[k] ?? "" }])).toSorted((a, b) => a.v - b.v);
  if (all.length !== parts.length || all[0]?.v === all[1]?.v || all.at(-1)?.v === all.at(-2)?.v) return null;
  return { most: all.at(-1)?.part ?? "", least: all[0]?.part ?? "", shown: new Map(parts.map((p, k) => [p, shown[k] ?? ""])) };
}

/** The file of the folder a place is in: a chart is spoken of on its own slide. */
const fileOf = (p: Place): string => p.at.replace(/ line \d+.*$/u, "");

/** The one part a sentence names, and whether it calls it the largest; null for none, two, or a rank of something else. */
function calls(sentence: string, parts: readonly string[]): { readonly part: string; readonly most: boolean } | null {
  const [most, least] = [MOST.test(sentence), LEAST.test(sentence)];
  if (most === least || CHANGE.test(sentence)) return null;
  const said = key(sentence);
  const [part, ...more] = parts.filter((p) => /\p{L}/u.test(p) && (said.includes(key(p)) || said.includes(`${key(p).trimEnd()}s `)));
  return part === undefined || more.length > 0 ? null : { part, most };
}

export function outrankedIn(before: readonly Place[], after: readonly Place[]): Outranked[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const charts = Map.groupBy(before.filter((p) => p.drawn !== undefined), (p) => p.table ?? p.id);
  return [...charts.values()].flatMap(([was, ...others]): Outranked[] => {
    const is = was === undefined || others.length > 0 ? undefined : now.get(was.id);
    if (was === undefined || is === undefined || is.text === was.text) return [];
    const [old, ranks] = [ranksOf(was), ranksOf(is)];
    if (old === null || ranks === null) return [];
    return before.flatMap((p): Outranked[] => {
      const same = p.cells === undefined && fileOf(p) === fileOf(was) && now.get(p.id)?.text === p.text ? now.get(p.id) : undefined;
      const at = Math.max(p.text.search(MOST), p.text.search(LEAST));
      const said = same === undefined || at < 0 ? null : calls(sentenceAt(p.text, at), [...old.shown.keys()]);
      if (same === undefined || said === null || (said.most ? old.most : old.least) !== said.part) return [];
      const over = said.most ? ranks.most : ranks.least;
      const value = ranks.shown.get(said.part);
      return value === undefined || over === said.part ? [] : [{ place: same, at, ...said, value, now: over, over: ranks.shown.get(over) ?? "" }];
    });
  });
}
