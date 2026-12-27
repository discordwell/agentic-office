// "36 minutes = 0.36 h": a measure and what is written beside it as the same in another unit, which it is not. What a
// minute is of an hour no document can say otherwise, so it needs no old file: it is told of words the work wrote.
import type { Place } from "./places.ts";
import { measuresIn, plain, turned, type Measure } from "./said-twice.ts";

export interface Misconverted {
  readonly place: Place;
  readonly at: number;
  /** "36 minutes = 0.36 h", and what the first comes to, "0.6 h". */
  readonly shows: string;
  readonly from: string;
  readonly makes: string;
  /** Whether the old file had it so. */
  readonly had: boolean;
}

const EQUALS = /^ ?= ?$/u;
const BESIDE = /^,? ?(?:\(|\/|=) ?$/u;
/** The share by which one written as equal may miss the other, and one in brackets, which people round freely. */
const [STRICT, LOOSE] = [0.06, 0.3];
/** Units of one system, which turn into one another without a rest. */
const OWN: ReadonlySet<string> = new Set(["time", "length", "mass", "volume"]);
const isTenth = ({ unit: [of, by] }: Measure): boolean => of === "time" || by.every((x) => Number.isInteger(Math.log10(x)));
/** "1.30 hours" for an hour and a half. */
const isClock = (m: Measure): boolean => m.unit[0] === "time" && m.digits === 2 && m.n >= 1;

function wrongIn(text: string): Omit<Misconverted, "place" | "had">[] {
  const all = measuresIn(text);
  return all.flatMap((a, k) => {
    const b = all[k + 1];
    if (b === undefined || a.unit[0] !== b.unit[0] || a.unit[1][0] === b.unit[1][0] || a.unit[0] === "heat" || a.unit[0] === "days" || a.n === 0 || b.n === 0) return [];
    const between = text.slice(a.at + a.text.length, b.at);
    // "3/4 inch" is read from its last figure on.
    if (!BESIDE.test(between) || /[\d/⁄½¼¾]\s?$/u.test(text.slice(0, a.at)) || isClock(a) || isClock(b)) return [];
    const off = Math.min(...turned(a, b).map((x) => Math.abs(x - b.n) / Math.max(x, b.n)));
    const isOwn = OWN.has(a.unit[0]) && isTenth(a) && isTenth(b);
    if (off <= (isOwn && EQUALS.test(between) ? STRICT : LOOSE)) return [];
    const [n = 0] = turned(a, b);
    const to = b.at + b.text.length;
    // "2 hours (15 minutes of it for questions)" tells of a part.
    if (between.includes("(") && text[to] !== ")") return [];
    return [{ at: a.at, shows: text.slice(a.at, between.includes("(") ? to + 1 : to), from: a.text, makes: `${plain(n, Math.max(b.digits, n < 10 ? 2 : 0))}${b.name}` }];
  });
}

/** Each in a text that the old file has not. */
export function misconvertedIn(before: readonly Place[], after: readonly Place[]): Misconverted[] {
  const had = new Set(before.map((p) => p.text));
  const old = before.map((p) => p.text).join("\n");
  return after.flatMap((place) => (place.kind === "unseen" || had.has(place.text) ? [] : wrongIn(place.text).map((w) => ({ ...w, place, had: old.includes(w.shows) }))));
}
