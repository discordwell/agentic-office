// Amounts for a number of people or pieces, "Serves 10", once a save changed that number: the one amount that stands as
// it was where the others went up with it, or all of them. Certain where as many of the others are that many times what
// they were, or where the words say that the amounts are for so many.
import type { Place } from "./places.ts";
import { measuresIn } from "./said-twice.ts";
import { cellOf } from "./table-columns.ts";

export interface Unscaled {
  readonly place: Place;
  readonly column: number | null;
  readonly shows: string;
  readonly seen: string;
  readonly fix: string;
  readonly figures: readonly string[];
}

const FOR = /(?<!\p{L})(?:serves|servings?|portions?|feeds|makes|yields?|enough for|for (?:about )?\d+ (?:people|persons|guests|pupils|children))(?!\p{L})/iu;
/** Amounts from which on what they do together is no chance. */
const FEW = 3;

interface Amount {
  readonly place: Place;
  readonly column: number | null;
  readonly text: string;
  /** In kilograms or litres, or as the bare number of things. */
  readonly n: number;
  readonly isCount: boolean;
}
const BARE = /^(?<n>\d{1,5}(?:\.\d+)?)(?= |$)/u;
function amountIn(text: string): Pick<Amount, "text" | "n" | "isCount"> | null {
  const [m] = measuresIn(text);
  if (m !== undefined && m.at === 0) return m.unit[0] === "mass" || m.unit[0] === "volume" ? { text: m.text, n: m.n * (m.unit[1][0] ?? 1), isCount: false } : null;
  const n = BARE.exec(text)?.groups?.["n"];
  return n === undefined ? null : { text: n, n: Number(n), isCount: true };
}
/** The lists of amounts of a file: a table's column, or lines that each begin with one. */
function amountsIn(places: readonly Place[]): Amount[][] {
  const tables = Map.groupBy(places.filter((p) => p.cells !== undefined && p.table !== undefined && p.drawn === undefined && (p.formulas?.size ?? 0) === 0), (p) => p.table ?? "");
  const columns = [...tables.values()].flatMap(([, ...body]) =>
    Array.from({ length: Math.max(0, ...body.map((p) => p.cells?.length ?? 0)) }, (_, column) => body.flatMap((place) => { const a = amountIn(cellOf(place, column)); return a === null ? [] : [{ place, column, ...a }]; })),
  );
  const lines = places.filter((p) => p.cells === undefined && p.kind === "line").flatMap((place) => { const a = amountIn(place.text); return a === null ? [] : [{ place, column: null, ...a }]; });
  return [...columns, lines].filter((l) => l.length >= FEW && l.some((a) => !a.isCount));
}

interface Turn {
  readonly place: Place;
  readonly was: string;
  readonly now: string;
  readonly by: number;
}
/** A line of which the save changed one whole number and nothing else. */
function turned(before: ReadonlyMap<string, Place>, after: readonly Place[]): Turn[] {
  return after.flatMap((place): Turn[] => {
    const old = before.get(place.id);
    if (old === undefined || old.text === place.text || place.cells !== undefined || place.kind === "unseen") return [];
    const [olds, news]: [readonly string[], readonly string[]] = [old.text.match(/\d+/gu) ?? [], place.text.match(/\d+/gu) ?? []];
    const off = news.flatMap((n, k) => (olds[k] === n ? [] : [k]));
    const [at = -1] = off;
    if (olds.length !== news.length || off.length !== 1 || old.text.replace(/\d+/gu, "#") !== place.text.replace(/\d+/gu, "#")) return [];
    const by = Number(news[at]) / Number(olds[at]);
    return Number.isFinite(by) && by > 0 ? [{ place, was: olds[at] ?? "", now: news[at] ?? "", by }] : [];
  });
}

export function unscaledIn(before: readonly Place[], after: readonly Place[]): Unscaled[] {
  const turns = turned(new Map(before.map((p) => [p.id, p])), after);
  if (turns.length === 0) return [];
  const news = amountsIn(after).flat();
  /** What an amount is of, "Cream", where its row was written anew. */
  const named = ({ place, column, text }: Amount): string => (column === null ? place.text.slice(text.length) : (place.cells ?? []).filter((_, k) => k !== column).join(" ")).trim();
  const nowOf = (was: Amount): Amount | undefined => news.find((a) => a.place.id === was.place.id && a.column === was.column) ?? news.find((a) => a.column === was.column && named(a) === named(was));
  return amountsIn(before).flatMap((olds): Unscaled[] => {
    const pairs = olds.flatMap((was) => { const now = nowOf(was); return now === undefined || now.isCount !== was.isCount ? [] : [{ was, now }]; });
    if (pairs.length < olds.length || pairs.length < FEW) return [];
    const left = pairs.filter(({ was, now }) => was.n === now.n);
    for (const t of turns) {
      const isScaled = ({ was, now }: (typeof pairs)[number]): boolean => Math.abs(now.n - was.n * t.by) <= Math.max(0.03 * was.n * t.by, was.isCount ? 0.51 : 0);
      const scaled = pairs.filter((p) => !left.includes(p) && isScaled(p));
      const [first] = left;
      if (first !== undefined && scaled.length >= FEW && scaled.length + left.length === pairs.length && left.length * 2 <= scaled.length) {
        const more = left.length - 1;
        return [{ place: first.now.place, column: first.now.column, shows: first.now.text, seen: `"${first.now.text}" stands as it was${more === 0 ? "" : `, with ${more} more`}, and the other ${scaled.length} amounts are ${Number(t.by.toFixed(2))} times what they were, as ${t.was} went to ${t.now}`, fix: `Reckon ${more === 0 ? "it" : "them"} for ${t.now} too, or, if ${more === 0 ? "it is" : "they are"} meant to stay, name it in your reply`, figures: [t.now] }];
      }
      if (left.length === pairs.length && FOR.test(t.place.text))
        return [{ place: t.place, column: null, shows: t.now, seen: `it said ${t.was}, and the ${pairs.length} amounts that go with it, "${pairs[0]?.now.text ?? ""}" and the others, stand as they were`, fix: `Reckon the amounts for ${t.now}, or, if they hold for it too, name it in your reply`, figures: [] }];
    }
    return [];
  });
}
