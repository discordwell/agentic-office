// A sentence that calls one part of a chart, or one row of a table, the largest or the smallest, once the figures changed
// and another one is. Certain, since the part it names was so before, and alone so.
import { saysTotal } from "../../core/totals.ts";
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
  readonly isChart: boolean;
}

/** Fewer parts than this rank nothing. */
const PARTS = 3;
const words = (list: string): RegExp => new RegExp(`(?<!\\p{L})(?:${list})(?!\\p{L})`, "iu");
const MOST = words(
  "the most(?=\\s*(?:$|[,.;:)]|of|in|at|with|by|for|from))|largest|biggest|highest|greatest|größte[mnrs]?|höchste[mnrs]?|plus grande?s?|plus élevée?s?|mayor(?:es)?|más grandes?|más alt[ao]s?|maior(?:es)?|maggior[ei]?|più grand[ei]|più alt[aeio]|grootste|hoogste|största|högsta|største|høyeste|højeste|największ\\p{L}+|najwyższ\\p{L}+",
);
const LEAST = words(
  "the least(?=\\s*(?:$|[,.;:)]|of|in|at|with|by|for|from))|smallest|lowest|fewest|kleinste[mnrs]?|niedrigste[mnrs]?|geringste[mnrs]?|plus petite?s?|plus faibles?|menor(?:es)?|más pequeñ[ao]s?|más baj[ao]s?|minor[ei]?|più piccol[aeio]|più bass[aeio]|laagste|minsta|lägsta|mindste|minste|laveste|najmniejsz\\p{L}+|najniższ\\p{L}+",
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
      return value === undefined || over === said.part ? [] : [{ place: same, at, ...said, value, now: over, over: ranks.shown.get(over) ?? "", isChart: true }];
    });
  });
}

/** One column of a table with the labels of its rows down to its total, or one series of a chart. */
interface Column {
  readonly table: string;
  readonly isChart: boolean;
  readonly ranks: Ranks;
}
function columnsIn(places: readonly Place[]): Column[] {
  const tables = Map.groupBy(places.filter((p) => p.cells !== undefined && p.table !== undefined), (p) => p.table ?? "");
  return [...tables].flatMap(([table, all]) => {
    const [head, ...rest] = all;
    if (head?.drawn !== undefined) return all.flatMap((p) => [ranksOf(p)].flatMap((ranks) => (ranks === null ? [] : [{ table, isChart: true, ranks }])));
    const end = rest.findIndex((p) => saysTotal(p.cells?.[0] ?? ""));
    const rows = end < 0 ? rest : rest.slice(0, end);
    const labels = rows.map((p) => (p.cells?.[0] ?? "").trim());
    return (head?.cells ?? []).slice(1).flatMap((_, k): Column[] => {
      const ranks = head === undefined ? null : ranksOf({ ...head, drawn: labels, cells: ["", ...rows.map((p) => (p.cells?.[k + 1] ?? "").trim())] });
      return ranks === null ? [] : [{ table, isChart: false, ranks }];
    });
  });
}

/** Where a new clause begins, which may speak of another row: "Skiffs took the most, £455, and Punts the least, £120". */
const CLAUSE = /(?<=\S{2}[.!?;])\s+|\n|,? (?:and|while|but|whereas) /gu;
/** What a text's clause calls the most or the least of a column, by the figure that it gives beside: the columns where that figure is this part's. */
function calledIn(text: string, columns: readonly Column[]): { readonly at: number; readonly part: string; readonly most: boolean; readonly column: Column }[] {
  if (!MOST.test(text) && !LEAST.test(text)) return [];
  const starts = [0, ...[...text.matchAll(CLAUSE)].map((m) => m.index + m[0].length)];
  return starts.flatMap((at, k) => {
    const clause = text.slice(at, starts[k + 1]);
    const figures = figuresIn(clause);
    return columns.flatMap((column) => {
      const said = calls(clause, [...column.ranks.shown.keys()]);
      const [f] = said === null ? [] : figuresIn(column.ranks.shown.get(said.part) ?? "");
      return said === null || f === undefined || !figures.some((x) => x.n === f.n && x.unit === f.unit) ? [] : [{ at, ...said, column }];
    });
  });
}
/** Whether the part is what it is called there. */
const isSo = ({ part, most, column }: ReturnType<typeof calledIn>[number]): boolean => (most ? column.ranks.most : column.ranks.least) === part;

/** The same of a sentence that gives the part's figure, "Middle took the most, £14.6m", whether or not it was written anew. */
export function outrankedByFigure(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): Outranked[] {
  const news = columnsIn(rows.after);
  if (news.length === 0) return [];
  const [olds, had] = [columnsIn(rows.before), new Map(before.map((p) => [p.id, p]))];
  return after.flatMap((place): Outranked[] => {
    const was = had.get(place.id);
    if (was === undefined || place.cells !== undefined || place.kind === "unseen") return [];
    const held = calledIn(was.text, olds).filter(isSo);
    return [...Map.groupBy(calledIn(place.text, news), (c) => c.at).values()].flatMap((now): Outranked[] => {
      const [first] = now;
      if (first === undefined || now.some(isSo) || !held.some((o) => o.most === first.most && o.column.table === first.column.table)) return [];
      const { shown, most, least } = first.column.ranks;
      const over = first.most ? most : least;
      return [{ place, at: first.at, part: first.part, most: first.most, value: shown.get(first.part) ?? "", now: over, over: shown.get(over) ?? "", isChart: first.column.isChart }];
    });
  });
}
