// A sum printed with its result that does not work out, "0.8 ÷ 1,000 = 0.008": not in any value its figures can have,
// not by the rounding they are printed in, nor by a change of unit the words make. What only looks like a sum is none:
// phases 1 + 2, a clock's hours and minutes, a formula with a letter in it, one and one making three.
import { DAY_NAMES } from "./dates.ts";
import { sumsAlone, sumsIn, termOf, type Part, type SumIn, type Term } from "./sum-words.ts";

export interface Wrong {
  readonly at: number;
  /** The sum up to its result, the result printed, and what the sum makes in the result's form. */
  readonly sum: string;
  readonly shows: string;
  readonly makes: string;
}

type Value = (t: Term) => number;
interface Made {
  readonly v: number;
  /** A percent alone: "£120 − 10%" takes a tenth of the £120. */
  readonly share: boolean;
}

/** What the sum makes with a value for each figure; null where its brackets do not close or it divides by none. */
function workedOut(parts: readonly Part[], value: Value): number | null {
  let i = 0;
  const one = (): Made | null => {
    const p = parts[i++];
    if (p === undefined || (typeof p === "string" && p !== "(")) return null;
    if (typeof p !== "string") return { v: value(p) / (p.percent ? 100 : 1), share: p.percent };
    const inner = all();
    return parts[i++] === ")" ? inner : null;
  };
  const run = (signs: readonly Part[], next: () => Made | null, join: (a: Made, b: Made, sign: Part) => Made | null) => (): Made | null => {
    let a = next();
    for (let sign = parts[i]; sign !== undefined && signs.includes(sign); sign = parts[i]) {
      i++;
      const b = next();
      a = a === null || b === null ? null : join(a, b, sign);
    }
    return a;
  };
  const product = run(["×", "÷"], one, (a, b, sign) =>
    sign === "÷" && b.v === 0 ? null : { v: sign === "×" ? a.v * b.v : a.v / b.v, share: a.share && b.share },
  );
  const all: () => Made | null = run(["+", "−"], product, (a, b, sign) => {
    const by = b.share && !a.share ? a.v * b.v : b.v;
    return { v: sign === "+" ? a.v + by : a.v - by, share: a.share };
  });
  const made = all();
  return i === parts.length ? (made?.v ?? null) : null;
}

const termsOf = (parts: readonly Part[]): Term[] => parts.flatMap((p) => (typeof p === "string" ? [] : [p]));

type Way = Term["ways"][number];
/** Every pick of a value for each figure, so many at most. */
const PICKS = 200;
const picksOf = (terms: readonly Term[]): Map<Term, Way>[] =>
  terms.reduce<Map<Term, Way>[]>(
    (all, t) => all.flatMap((m) => t.ways.map((w) => new Map([...m, [t, w]]))).slice(0, PICKS),
    [new Map()],
  );

const HAIR = 1e-9;
/** A result further off than this share is no slip in reckoning: the words mean something else. */
const NEAR = 0.25;
/** How far off, as a share of it, a result may be that comes of rounded figures, and one that ends in noughts. */
const [OF_ROUNDED, ROUND] = [0.01, 0.005];

/** How far the sum moves when each figure printed with decimals was rounded to them. */
function spread(parts: readonly Part[], pick: ReadonlyMap<Term, Way>, made: number): number {
  return [...pick].reduce((sum, [t, w]) => {
    if (w.place >= 1) return sum;
    const moved = workedOut(parts, (x) => (pick.get(x)?.v ?? 0) + (x === t ? w.place / 2 : 0));
    return sum + Math.abs((moved ?? made) - made);
  }, 0);
}

/** Whether the result printed is what the sum makes, as far as the digits of both say. */
function fits(shows: Term, made: number, moves: number): boolean {
  const scale = shows.percent ? 100 : 1;
  // A note's number set beside the result, as 361 for 36 and a raised 1.
  const noted = /^\d+[1-9]$/u.test(shows.digits) ? [{ v: Number(shows.digits.slice(0, -1)), place: 1 }] : [];
  return [...shows.ways, ...noted].some(({ v, place }) => {
    const over = Math.abs(made) * scale - v;
    const off = Math.abs(over);
    const share = v === 0 ? 1 : off / v;
    return (
      off <= place / 2 + HAIR * Math.max(1, v) ||
      // Cut off after its last digit, 0.66 for two thirds.
      (over > 0 && over < place - HAIR * Math.max(1, v)) ||
      (share <= OF_ROUNDED && off <= moves * scale + place / 2) ||
      (share <= ROUND && shows.digits.endsWith("00"))
    );
  });
}

const PER = /^\s*(?:\p{L}+\s+)?(?:(?:a|an|per|each|every|pro|je|par|por|al|om)(?!\p{L})|\/)/iu;
const TURNS = [3.6, 7, 12, 24, 52, 60, 365, 1440, 3600];
/** Whether the result may be in another unit, by so much more or less: grams in kilograms, a year in months. */
function turned(sum: SumIn, terms: readonly Term[], made: number): boolean {
  const { shows, after } = sum;
  const units = terms.flatMap((t) => [t.unit, t.money]).filter((u) => u !== "");
  const other = PER.test(after) || (shows.unit !== "" && !units.includes(shows.unit) && shows.money === "");
  if (units.length === 0 || !other || made === 0) return false;
  const off = (shows.ways[0]?.v ?? 0) / Math.abs(made);
  const ratio = off < 1 ? 1 / off : off;
  return [10 ** Math.round(Math.log10(ratio)), ...TURNS].some((x) => Math.abs(ratio / x - 1) < 0.02);
}

/** Words a plain sum follows; after any other word a small whole number can name a thing: "Phases 1 + 2 = 12 weeks". */
const PLAIN =
  /(?:^|[^\p{L}\s]|(?<!\p{L})(?:total|sum|is|are|so|then|thus|gives|makes|and|also|or|with|by|as|from|summe|ist|und|ergibt|soit|donc|et|es|son|y))\s*$/iu;
const CLOCK = /^\d{1,2}[.,][0-5]\d$/u;
const minutes = (t: Term | undefined): number =>
  t === undefined || !CLOCK.test(t.digits) || t.money !== "" ? NaN : Number(t.digits.slice(0, -3)) * 60 + Number(t.digits.slice(-2));

/** Whether the words are no sum after all. */
function noSum(s: SumIn, terms: readonly Term[]): boolean {
  const lead = s.before.trimEnd();
  if (/[\p{L}\p{N}.,_#§$€£:'’′-]$/u.test(s.before) || /[×÷*+·/^√²³−–\p{N}-]$|\p{N}\s?[xX]$|(?<!\p{L})\p{L}\s?[xX(]$/u.test(lead)) return true;
  const all = [...terms, s.shows];
  if (all.some((t) => t.unit.split(/[ /]/u).some((u) => DAY_NAMES.has(u.toLowerCase())))) return true;
  const adds = s.parts.some((p) => p === "+" || p === "−");
  const letters = terms.filter((t) => /^\p{L}{1,2}$/u.test(t.unit));
  // A letter or two is a unit where every figure added has it, else a formula's; and "a", "n" and "y" are none.
  if (adds && letters.length > 0 && all.some((t) => t.unit !== letters[0]?.unit)) return true;
  if (letters.some((t) => /^[^mghstWVANJLlKkCbΩ]$/u.test(t.unit))) return true;
  const bare = terms.every((t) => t.money === "" && !t.percent && t.unit === "" && /^\d{1,2}$/u.test(t.digits));
  if (bare && !s.shows.percent && !PLAIN.test(s.before)) return true;
  const [a, b, ...more] = terms;
  const [x = 0, y = 0, z = 0] = [a, b, s.shows].map((t) => t?.ways[0]?.v);
  // A stroke with no blanks is a size, a code or so many out of so many.
  if (/\d\/\d/u.test(s.sum) && !s.shows.percent && terms.every((t) => t.money === "")) return true;
  if (more.length > 0) return false;
  if (s.parts.includes("+") && x < 10 && y < 10 && z === x + y + 1) return true;
  if (adds && [minutes(a) + minutes(b), minutes(a) - minutes(b)].some((m) => m === minutes(s.shows))) return true;
  // A dash between figures that rise is a range.
  if (/\s[-–]\s/u.test(s.sum) && x <= y) return true;
  return /^\d+(?:\.\d+)?%/u.test(s.sum) && /^(?:19|20)\d\d$/u.test(b?.digits ?? "");
}

/** What the sum makes, written as its result is: its currency and marks, and decimals enough to tell it by. */
function inForm(made: number, { result, shows, sum }: SumIn): string {
  const v = (Math.abs(made) * (shows.percent ? 100 : 1)) / shows.scale;
  let d = /[.,](\d{1,2}|0*\d+)$/u.exec(shows.digits)?.[1]?.length ?? 0;
  if ((shows.ways[0]?.place ?? 1) >= shows.scale) d = 0;
  while (d < 8 && Math.abs(Number(v.toFixed(d)) - v) > v * ROUND) d++;
  const [whole = "", rest = ""] = v.toFixed(d).split(".");
  const by = /\d([,.'’ \u00a0\u202f\u2009])\d{3}(?!\d)/u.exec(`${shows.digits} ${sum}`.replace(/(?<!\d)0[.,]\d+/gu, ""))?.[1] ?? "";
  const mark = by === "." || (by !== "," && /\d,\d{1,2}(?!\d)|(?<!\d)0,\d/u.test(`${shows.digits} ${sum}`)) ? "," : ".";
  const digits = `${whole.replace(/\B(?=(?:\d{3})+$)/gu, by)}${rest === "" ? "" : `${mark}${rest}`}`;
  return result.replace(shows.digits, digits);
}

/** A figure that can hold a raised digit set flat: 102 for 10², 1.12 for a square under a root whose sign is lost. */
const mayBePower = (t: Term): boolean => t.money === "" && t.unit.length < 3 && /\d[.,]?\d*[23]$|^10\d$/u.test(t.digits);

/** Whether "a 10% margin on £400 is …" tells the share after all: near what it makes, and not the £400 with it or less it. */
function toldShare({ parts, shows }: SumIn, made: number): boolean {
  const base = termsOf(parts)[1]?.ways[0]?.v ?? 0;
  const near = Math.abs((shows.ways[0]?.v ?? 0) / made - 1) < NEAR;
  return near && ![base + made, base - made].some((v) => fits(shows, v, 0));
}

/** Each printed sum of the text that does not work out; `flat`: its raised digits are set like any other. */
export function wrongSumsIn(text: string, flat = false): Wrong[] {
  return sumsIn(text).flatMap((s): Wrong[] => {
    const terms = termsOf(s.parts);
    if (noSum(s, terms) || (flat && terms.some(mayBePower))) return [];
    const picks = picksOf(terms);
    const made = picks.map((pick) => workedOut(s.parts, (t) => pick.get(t)?.v ?? 0));
    const right = made.some((v, i) => {
      const pick = picks[i];
      return v === null || !Number.isFinite(v) || (pick !== undefined && fits(s.shows, v, spread(s.parts, pick, v))) || turned(s, terms, v);
    });
    const [first] = made;
    return right || first === undefined || first === null || (s.on && !toldShare(s, first))
      ? []
      : [{ at: s.at, sum: s.sum, shows: s.result, makes: inForm(first, s) }];
  });
}

/** A sum that a line gave the result of and gives none of now, where its figures are others. */
export interface ResultLost {
  readonly at: number;
  readonly sum: string;
  /** The line's sum as it was, with its result. */
  readonly was: string;
}

const signsOf = (parts: readonly Part[]): string => parts.map((p) => (typeof p === "string" ? p : "n")).join("");
const FIGURES = /\d+(?:[.,'’ \u00a0\u202f\u2009]\d+)*/gu;
/** How near a figure is to what a sum makes for it to be its result, in its own unit or a larger or smaller one: pence in pounds. */
const RESULT = 0.03;
const UNITS = [1, 10, 100, 1000];

/** Each sum of `text` that stands without its result, where `was`, the line before the work, had one like it with a result. */
export function resultsLost(was: string, text: string): ResultLost[] {
  // One that worked out was a sum, whatever letters stand beside its figures.
  const worked = (s: SumIn): boolean => {
    const v = workedOut(s.parts, (t) => t.ways[0]?.v ?? 0);
    return v !== null && Number.isFinite(v) && fits(s.shows, v, 0);
  };
  const olds = sumsIn(was).filter((s) => !s.on && /^\s*=/u.test(was.slice(s.at + s.sum.length)) && worked(s));
  const kept = sumsIn(text).map((s) => signsOf(s.parts));
  const lost = olds.filter((s) => {
    const k = kept.indexOf(signsOf(s.parts));
    if (k >= 0) kept.splice(k, 1);
    return k < 0;
  });
  if (lost.length === 0) return [];
  const stood = new Set(sumsAlone(was).map((s) => s.sum));
  return sumsAlone(text).flatMap((s): ResultLost[] => {
    const terms = termsOf(s.parts);
    const isIt = (o: SumIn): boolean => o.before === text.slice(0, s.at) || termsOf(o.parts).some((t, k) => t.digits === terms[k]?.digits && t.unit === terms[k]?.unit);
    const old = lost.find((o) => signsOf(o.parts) === signsOf(s.parts) && isIt(o));
    if (old === undefined || stood.has(s.sum)) return [];
    const made = picksOf(terms).flatMap((pick) => workedOut(s.parts, (t) => pick.get(t)?.v ?? 0) ?? []);
    const rest = `${text.slice(0, s.at)} ${text.slice(s.at + s.sum.length)}`;
    const isIts = (v: number): boolean => made.some((m) => UNITS.some((u) => [m * u, m / u].some((x) => Math.abs(v - x) <= RESULT * Math.abs(x))));
    if ((rest.match(FIGURES) ?? []).some((f) => picksOf([termOf(f)]).some((pick) => [...pick.values()].some((w) => isIts(w.v))))) return [];
    return [{ at: s.at, sum: s.sum, was: `${old.sum} = ${old.result}${/^\p{L}+/u.exec(old.after)?.[0] ?? ""}` }];
  });
}
