// How a template tells its places from its words: a highlight, a shading or a colour that only such marks have. It is
// the mark's and not the value's, so it goes where the place is filled.
import { child, wVal, attr, type Named } from "../wml/index.ts";
import type { Place } from "./places.ts";
import type { StoryPart } from "./stories.ts";
import { atomsIn, paragraphsOf } from "./words.ts";

const WORD = /[\p{L}\p{N}]/u;
/** The properties of a run that may be such a sign, and what each is set to; null for none. */
const SIGNS: Readonly<Record<string, (n: Named, el: number) => string | null>> = {
  "w:highlight": (n, el) => wVal(n, el) ?? null,
  "w:shd": (n, el) => attr(n, el, "w", "fill") ?? null,
  "w:color": (n, el) => wVal(n, el) ?? null,
};
const PLAIN = new Set(["auto", "none", "000000", "FFFFFF"]);

export type Signs = ReadonlySet<string>;

function lookOf(n: Named, run: number): string[] {
  const rPr = child(n, run, "w:rPr");
  if (rPr < 0) return [];
  return Object.entries(SIGNS).flatMap(([name, of]) => {
    const el = child(n, rPr, name);
    const value = el < 0 ? null : of(n, el);
    return value === null || PLAIN.has(value) ? [] : [`${name} ${value}`];
  });
}

/** The signs of these parts' places: "w:highlight yellow". */
export function signsOf(parts: readonly (StoryPart & { readonly places: readonly Place[] })[]): Signs {
  const [marks, words, inline] = [new Set<string>(), new Set<string>(), new Set<string>()];
  for (const { n, places } of parts) {
    const own = Map.groupBy(places.filter((p) => p.k === "typed" || p.k === "merge"), (p) => p.para);
    for (const p of paragraphsOf(n)) {
      const here = own.get(p) ?? [];
      const looks: string[][] = [];
      for (const a of atomsIn(n, p)) {
        if (a.kind !== "text") continue;
        const cuts = here.flatMap((x) => cutsOf(x).filter((c) => c.el === a.el)).toSorted((x, y) => x.from - y.from);
        let [rest, at] = ["", 0];
        for (const c of cuts) {
          rest += a.text.slice(at, c.from);
          at = c.to;
        }
        rest += a.text.slice(at);
        const look = lookOf(n, a.run);
        if (cuts.length > 0) for (const s of look) marks.add(s);
        if (!WORD.test(rest)) continue;
        for (const s of look) words.add(s);
        looks.push(look);
      }
      // A colour is a sign only beside words of another one: a title in the house's blue is a place and no more.
      if (looks.length > 0) for (const x of here) for (const c of cutsOf(x)) for (const s of lookOf(n, c.run)) if (looks.some((l) => !l.includes(s))) inline.add(s);
    }
  }
  return new Set([...marks].filter((s) => !words.has(s) && (!s.startsWith("w:color ") || inline.has(s))));
}

export interface PlaceCut {
  readonly el: number;
  readonly run: number;
  readonly from: number;
  readonly to: number;
}

/** The letters of each text that a typed mark or a merge field takes up. */
export function cutsOf(p: Place): PlaceCut[] {
  if (p.k !== "typed" && p.k !== "merge") return [];
  const texts = p.atoms.filter((a) => a.kind === "text");
  if (p.k === "merge") return texts.map((a) => ({ el: a.el, run: a.run, from: 0, to: a.text.length }));
  let at = 0;
  return texts.map((a) => {
    const [from, to] = [Math.max(p.from - at, 0), Math.min(p.to - at, a.text.length)];
    at += a.text.length;
    return { el: a.el, run: a.run, from, to };
  });
}

/** The properties of a run that are signs of a place. */
export const signsIn = (n: Named, run: number, signs: Signs): string[] => lookOf(n, run).filter((s) => signs.has(s)).map((s) => s.split(" ")[0] ?? "");
