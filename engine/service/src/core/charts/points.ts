// What a chart draws at one of its points alone, by the point's place (c:idx, ECMA-376 Part 1): a look (c:dPt), a label
// (c:dLbl), an entry of the legend. Each goes with its point where the points stand in another order, and goes where its
// point does.
import { CHART } from "../sml/strict.ts";
import { attr, int, kid } from "../sml/xml.ts";
import { attributesOf, elementRange } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

/** For each point after a change the one it was before, from 0; null for a new one. */
export type PointsFrom = readonly (number | null)[];

/**
 * Which of `was` each of `now` is: the one of its name, else the one at its place that none of the others is, else null,
 * a new one. `names`: what one is called by, the surest first.
 */
export function standsFor<T>(was: readonly T[], now: readonly T[], ...names: readonly ((x: T) => string)[]): (number | null)[] {
  const out: (number | null)[] = now.map(() => null);
  const free = new Set(was.keys());
  for (const name of names) {
    const called = Map.groupBy(free, (i) => name(was[i] as T));
    for (const [k, x] of now.entries()) {
      const i = out[k] === null ? called.get(name(x))?.shift() : undefined;
      if (i !== undefined && free.delete(i)) out[k] = i;
    }
  }
  return out.map((i, k) => i ?? (free.delete(k) ? k : null));
}

/** The points of a series that stand at x values. */
interface ByX {
  readonly x?: readonly (number | null)[];
  readonly values: readonly (number | null)[];
}
/** Which of the points of `was` each of `now` is: the one of its x and its value, else of its x, else the one at its place. */
export function pointsByX(was: ByX, now: ByX): PointsFrom {
  const of = ({ x, values }: ByX) => values.map((value, i) => ({ x: x?.[i], value }));
  return standsFor(of(was), of(now), (p) => `${p.x} ${p.value}`, (p) => String(p.x));
}

/** Whether each of `count` points stands where it stood, with none more. */
export const allStay = (from: PointsFrom, count: number): boolean => from.length === count && from.every((i, k) => i === k);

/** An element that is of one point, as text, and the place it is of. */
export interface AtPlace {
  readonly place: number;
  readonly text: string;
}
export const placeOf = (t: XmlTokens, el: number): number | null => {
  const idx = kid(t, el, "idx", CHART);
  return idx === undefined ? null : int(attr(t, idx, "val"));
};
/** `el` written for the point at `place`, with `more` done inside it. */
export function atPlace(t: XmlTokens, el: number, place: number, more: readonly XmlSplice[] = []): AtPlace {
  const { from, to } = elementRange(t, el);
  const idx = kid(t, el, "idx", CHART);
  const val = idx === undefined ? undefined : attributesOf(t, idx).find((a) => a.name === "val");
  const all = [...(val === undefined ? [] : [{ from: val.valueStart, to: val.valueEnd, text: String(place) }]), ...more];
  return { place, text: spliceXml(t.source.slice(from, to), all.map((s) => ({ ...s, from: s.from - from, to: s.to - from }))) };
}

/** `els` at the places that `to` gives those they are of, without those it gives none. */
export const moved = (t: XmlTokens, els: readonly number[], to: (place: number) => number | null): AtPlace[] =>
  els.flatMap((el) => {
    const was = placeOf(t, el);
    const place = was === null ? null : to(was);
    return place === null ? [] : [atPlace(t, el, place)];
  });
/** Where the point that stood at a place stands now. */
export const placeIn = (from: PointsFrom) => (was: number): number | null => {
  const k = from.indexOf(was);
  return k < 0 ? null : k;
};

export const inPlaces = (all: readonly AtPlace[]): string => all.toSorted((a, b) => a.place - b.place).map((x) => x.text).join("");

/** `els`, which stand one after another, written again as `all`. */
export const rewritten = (t: XmlTokens, els: readonly number[], all: readonly AtPlace[]): XmlSplice[] =>
  els.map((el, i) => ({ ...elementRange(t, el), text: i === 0 ? inPlaces(all) : "" }));
