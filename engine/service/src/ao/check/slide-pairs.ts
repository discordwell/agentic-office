// Which slide of the old deck each of the new one is. By what it holds: its words, its title less the number it starts
// with, a picture or chart no other slide has. Then by the id the file gives a slide, which most programs keep, where the
// slides that stand unchanged kept theirs: a slide whose id is gone was taken out, and one with a new id was brought in.
// Only where the ids tell nothing by its place between slides that are known.
import { increasing, bagOf, similarity, type Bag } from "../../core/compare/align.ts";
import type { PieceModel, SlideModel } from "../../core/pml/index.ts";
import { bodyWords, every, FOOT, slideWords, type DeckRead } from "./deck-things.ts";
import { mediaSign } from "./media.ts";
import { paired, type Pairs } from "./pairs.ts";
import { onceFor } from "./pdf-things.ts";

/** The share of words in common from which on two slides are one, changed; and that for a title other slides have too. */
const LIKE = 0.5;
const TITLED = 0.3;
/** What the same words weigh, more than all else together, and the same id. */
const SAME = 4;
const ID = 0.5;
/** The ids are kept where this many slides stand unchanged, and this share of them has the id it had. */
const KNOWN = 2;
const KEPT = 0.9;

interface Held {
  readonly slide: SlideModel;
  readonly at: number;
  readonly title: string;
  readonly text: string;
  readonly bag: Bag;
  /** Its pictures and charts that no other slide of its deck has. */
  readonly drawn: ReadonlySet<string>;
}

/** The number of a chapter that a title starts with, "3. Costs" or "3 Costs", which changes as chapters come and go before it; not a count, "8 rows", or a year. */
export const TITLE_NUMBER: RegExp = /^\d{1,2}(?:\.\d{1,2})*(?:[.):]\s*(?=\D)|\s+(?=\p{Lu}))/u;
const isTitle = (p: PieceModel): boolean => p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle";

/** The words the slides are known by, less those at their feet, which all of them have. */
function wordsOf(s: SlideModel): { readonly title: string; readonly text: string } {
  const own = every(s.pieces).filter((p) => FOOT[p.placeholder?.type ?? ""] === undefined);
  const title = own.filter(isTitle).map((p) => bodyWords(p.text)).join(" ").replace(TITLE_NUMBER, "").trim();
  return { title, text: `${title} ${slideWords({ ...s, pieces: own.filter((p) => !isTitle(p)).map((p) => ({ ...p, children: [] })) })}`.trim() };
}

function heldBy({ doc, deck }: DeckRead): Held[] {
  const drawn = deck.slides.map((s) => new Set(every(s.pieces).map((p) => mediaSign(doc, p.picture?.media ?? (p.kind === "chart" ? (p.kept?.parts[0] ?? null) : null))).filter((x) => x !== "")));
  const on = Map.groupBy(drawn.flatMap((x) => [...x]), (x) => x);
  return deck.slides.map((slide, at) => {
    const { title, text } = wordsOf(slide);
    return { slide, at, title, text, bag: bagOf(text), drawn: new Set([...(drawn[at] ?? [])].filter((x) => on.get(x)?.length === 1)) };
  });
}

const once = (all: readonly Held[], of: (h: Held) => string): Map<string, Held> =>
  new Map([...Map.groupBy(all, of)].flatMap(([key, [first, ...more]]) => (key === "" || first === undefined || more.length > 0 ? [] : [[key, first] as const])));

/** What a slide is known by: its words, or the pictures of one that has none. */
const knownBy = (h: Held): string => (h.text === "" ? [...h.drawn].toSorted().join(" ") : h.text);

/** Whether the new file kept the ids of the old one's slides, by those whose words or pictures stand in both; those that have the same as others by how many of them do. */
function idsKept(olds: readonly Held[], news: readonly Held[]): boolean {
  const now = Map.groupBy(news, knownBy);
  const both = [...Map.groupBy(olds, knownBy)].flatMap(([known, was]) => {
    const is = new Set(known === "" ? [] : now.get(known)?.map((n) => n.slide.key));
    return is.size === 0 ? [] : [{ all: Math.min(was.length, is.size), kept: was.filter((o) => is.has(o.slide.key)).length }];
  });
  const [all, kept] = [both.reduce((sum, b) => sum + b.all, 0), both.reduce((sum, b) => sum + b.kept, 0)];
  return all >= KNOWN && kept >= all * KEPT;
}

/** How much speaks for `n` being what `o` was; 0 where nothing does. */
function claims(olds: readonly Held[], news: readonly Held[], ids: boolean): (o: Held, n: Held) => number {
  const [had, has] = [once(olds, (h) => h.title), once(news, (h) => h.title)];
  const beside = (o: Held, n: Held): number => [-1, 1].filter((d) => olds[o.at + d]?.text === news[n.at + d]?.text).length / 100;
  return (o, n) => {
    const id = ids && o.slide.key === n.slide.key ? ID : 0;
    if (o.text !== "" && o.text === n.text) return SAME + id + beside(o, n);
    const like = o.text === "" || n.text === "" ? 0 : similarity(o.bag, n.bag);
    const titled = o.title !== "" && o.title === n.title && (like >= TITLED || (had.has(o.title) && has.has(n.title)));
    const drawn = [...o.drawn].some((x) => n.drawn.has(x));
    return like >= LIKE || titled || drawn || id > 0 ? like + (titled ? 1 : 0) + (drawn ? 1 : 0) + id : 0;
  };
}

/** The pairs of the most that speaks for them, each slide in one, by their numbers from 0. */
function claimed(olds: readonly Held[], news: readonly Held[], ids: boolean): Map<number, number> {
  const score = claims(olds, news, ids);
  const all = olds.flatMap((o) => news.flatMap((n) => {
    const s = score(o, n);
    return s > 0 ? [{ o: o.at, n: n.at, s }] : [];
  }));
  const [to, taken] = [new Map<number, number>(), new Set<number>()];
  for (const { o, n } of all.toSorted((a, b) => b.s - a.s || a.o - b.o || a.n - b.n)) {
    if (to.has(o) || taken.has(n)) continue;
    to.set(o, n);
    taken.add(n);
  }
  return to;
}

/** The pairs with those that only their place tells, between each two that are known and stand in the old order. */
function withPlaces(olds: readonly Held[], news: readonly Held[], known: ReadonlyMap<number, number>): Map<number, number> {
  const [to, taken] = [new Map(known), new Set(known.values())];
  let [i, j] = [0, 0];
  for (const [o, n] of [...increasing([...known].toSorted((a, b) => a[0] - b[0])), [olds.length, news.length] as const]) {
    const free = [olds.slice(i, o).filter((x) => !known.has(x.at)), news.slice(j, n).filter((x) => !taken.has(x.at))] as const;
    for (const [a, b] of paired(...free, (h) => h.text).to) to.set(a.at, b.at);
    [i, j] = [o + 1, n + 1];
  }
  return to;
}

/** Which slide of the new deck each of the old one is. */
export const slidesNow: (was: DeckRead, now: DeckRead) => Pairs<SlideModel> = onceFor((was: DeckRead, now: DeckRead): Pairs<SlideModel> => {
  const [olds, news] = [heldBy(was), heldBy(now)];
  const ids = idsKept(olds, news);
  const known = claimed(olds, news, ids);
  const pairs = ids ? known : withPlaces(olds, news, known);
  const taken = new Set(pairs.values());
  return {
    to: new Map(olds.flatMap((o) => news.filter((n) => pairs.get(o.at) === n.at).map((n) => [o.slide, n.slide] as const))),
    cut: new Set(olds.flatMap((o) => (pairs.has(o.at) ? [] : [o.slide]))),
    fresh: news.flatMap((n) => (taken.has(n.at) ? [] : [n.slide])),
  };
});
