// What a text works out over several of its sentences or paragraphs, once a save changed one of them alone: a deadline
// counted from the date of the letter, a share and the rest of a price that stands above them, £40 a month in the
// paragraph after £480 a year, "Of these 9 are skiffs and 5 are gigs" under the number of all. Certain, as the figures
// made each other before; no two are held together that did not.
import { figuresIn, type FigureIn } from "./figures.ts";
import { apartTold, inTimesApart, partsTold } from "./in-step.ts";
import type { Unsaid } from "./own-words.ts";
import { labelOf, sentenceAt, type Place } from "./places.ts";
import { is, money, partedIn, periodsWithin, type Read, type Told, type Twice } from "./said-twice.ts";
import { isAsLong, lengthLike, momentsIn, stretchesIn, type Moment, type Stretch } from "./spans.ts";

/** The most paragraphs that are read as one passage, and the most amounts of one that can be told apart. */
const [PASSAGE, MOST] = [4, 6];
/** Columns past which a row says more than one amount and what it is. */
const CELLS = 3;
/** How far a share stands from its amount, "20%, £1,000", and an amount a month from the one a year. */
const [BESIDE, AWAY] = [28, 160];

const isMoney = (f: FigureIn): boolean => f.unit !== null && f.unit !== "%";
/** Where the sentence begins that holds the character at `at`. */
const sentenceOf = (text: string, at: number): number => {
  const own = sentenceAt(text, at);
  return text.lastIndexOf(own, at);
};

/** A share with its amount, "20%, £1,000", and each amount of another sentence as the whole that it is of. */
const ofPrice: Read = (text) => {
  const all = figuresIn(text);
  const amounts = all.filter(isMoney);
  if (amounts.length > MOST) return [];
  return all.flatMap((s, k): Twice[] => {
    if (s.unit !== "%") return [];
    const beside = [all[k + 1], all[k - 1]].find((f): f is FigureIn => f !== undefined && isMoney(f) && Math.max(f.at - s.at - s.text.length, s.at - f.at - f.text.length) <= BESIDE && sentenceOf(text, f.at) === sentenceOf(text, s.at));
    if (beside === undefined) return [];
    return amounts.flatMap((whole): Twice[] => {
      if (sentenceOf(text, whole.at) === sentenceOf(text, s.at)) return [];
      const makes = (Number(whole.n) * Number(s.n)) / 100;
      return [{ sides: [{ text: `${s.text} of ${whole.text}`, at: whole.at }, beside], agrees: () => Math.abs(makes - Number(beside.n)) < 0.006, makes: () => money(makes, beside.text) }];
    });
  });
};

const REST = /(?<!\p{L})(?:rest|remaining|remainder|balance|outstanding|still owed|left)(?!\p{L})/iu;
/** What is left of an amount after another, each in a sentence above. */
const theRest: Read = (text) => {
  const amounts = figuresIn(text).filter(isMoney);
  if (amounts.length < 3 || amounts.length > MOST) return [];
  return amounts.flatMap((rest, k): Twice[] => {
    const from = sentenceOf(text, rest.at);
    if (!REST.test(text.slice(Math.max(from, rest.at - BESIDE), rest.at))) return [];
    const before = amounts.slice(0, k).filter((f) => f.at < from && f.unit === rest.unit);
    return before.flatMap((a, i) => before.flatMap((b, j): Twice[] => {
      if (i === j) return [];
      const makes = Number(a.n) - Number(b.n);
      return [{ sides: [{ text: `${a.text} less ${b.text}`, at: a.at }, rest], agrees: () => makes > 0 && Math.abs(makes - Number(rest.n)) < 0.006, makes: () => money(makes, rest.text) }];
    }));
  });
};

const OF_THESE = /(?<!\p{L})(?:of|from|among) (?:these|them|those|which|whom)(?!\p{L})/iu;
/** Parts of a number of things that the sentence before gives. */
const ofThese: Read = (text) => {
  const m = OF_THESE.exec(text);
  if (m === null) return [];
  const own = sentenceAt(text, m.index);
  const from = text.lastIndexOf(own, m.index);
  const all = figuresIn(text);
  const isBare = (f: FigureIn): boolean => f.unit === null && /^\d+$/u.test(f.n);
  const whole = all.filter((f) => f.at < m.index).at(-1);
  const parts = all.filter((f) => f.at > m.index && f.at < from + own.length);
  const [first] = parts;
  if (whole === undefined || first === undefined || parts.length < 2 || parts.length > 4 || ![whole, ...parts].every(isBare) || Number(whole.n) < MOST) return [];
  const sum = parts.reduce((n, f) => n + Number(f.n), 0);
  const words = parts.map((f) => f.text);
  return [{ sides: [{ text: `${words.slice(0, -1).join(", ")} and ${words.at(-1) ?? ""}`, at: first.at }, whole], agrees: () => sum === Number(whole.n), makes: () => String(sum) }];
};

/** What the first of the two makes the second. */
const MADE: readonly (readonly [Read, Told])[] = [[ofPrice, is], [theRest, is], [ofThese, partsTold], [inTimesApart, apartTold]];
const SAID: readonly (readonly [Read, Told])[] = [[periodsWithin(AWAY), is]];

/** Places that follow one another, as one text, before a save and after it. */
interface Passage {
  readonly places: readonly Place[];
  readonly was: string;
  readonly now: string;
}
/** A paragraph, or a typed row of a label and one amount, as a quotation has them: "Deposit (20%) | £1,000". */
function isRead(p: Place): boolean {
  if (p.cells === undefined) return (p.kind === "line" || p.kind === "head") && p.text.trim() !== "";
  return p.cells.length <= CELLS && (p.formulas?.size ?? 0) === 0 && figuresIn(p.text).filter(isMoney).length === 1;
}
function passagesOf(before: ReadonlyMap<string, Place>, after: readonly Place[]): Passage[] {
  const lines = after.filter(isRead);
  return lines.flatMap((_, k) =>
    Array.from({ length: Math.min(PASSAGE, lines.length - k) }, (__, n) => lines.slice(k, k + n + 1)).flatMap((places): Passage[] => {
      const olds = places.flatMap((p) => before.get(p.id) ?? []);
      if (olds.length < places.length || olds.every((o, i) => o.text === places[i]?.text)) return [];
      return [{ places, was: olds.map((o) => o.text).join("\n"), now: places.map((p) => p.text).join("\n") }];
    }),
  );
}
/** The place that holds a character of a passage, and where in it. */
function placeAt({ places }: Passage, at: number): { readonly place: Place; readonly at: number } | null {
  let from = 0;
  for (const place of places) {
    if (at < from + place.text.length) return { place, at: at - from };
    from += place.text.length + 1;
  }
  return null;
}
function byPassages(before: ReadonlyMap<string, Place>, after: readonly Place[]): Unsaid[] {
  return passagesOf(before, after).flatMap((p) =>
    [...partedIn(SAID, p.was, p.now), ...partedIn(MADE, p.was, p.now, true)].flatMap((u): Unsaid[] => {
      const own = placeAt(p, u.at);
      return own === null ? [] : [{ ...u, ...own }];
    }),
  );
}

/** A day that a term is counted from: a letter's date on a line of its own, or one under a label. */
const STARTS = /(?<!\p{L})(?:date|dated|issued|start\p{L}*|begin\p{L}*|commenc\p{L}*|from|of issue|datum|beginn|début)(?!\p{L})/iu;
const BEGINS = /(?<!\p{L})(?:begins?|starts?|commences?|runs?|dated|of) (?:on |from )?$/iu;
/** The day it ends, and the label of its length. */
const ENDS = /(?<!\p{L})(?:due|deadline|by|until|till|expir\p{L}*|ends?|ending|latest|payable|return|before|fällig|spätestens|échéance)(?!\p{L})/iu;
const TERM = /(?<!\p{L})(?:terms?|payment|period|notice|duration|length|valid\p{L}*|zahlungsziel|frist|délai)(?!\p{L})/iu;
/** Letters of a day of the week before a date on a line of its own. */
const ALONE = /^(?:\p{L}+day,? )?$/iu;

interface Dated {
  readonly place: Place;
  readonly day: Moment;
}
interface Term {
  readonly long: Stretch;
  readonly end: Moment;
  /** The place of the end, which the term may stand beside. */
  readonly place: Place;
  readonly from: string;
}
const isReckoned = (p: Place): boolean => p.computed === true || (p.formulas?.size ?? 0) > 0;
const onlyDay = (p: Place): Moment | null => {
  const [day, ...more] = momentsIn(p.text);
  return day === undefined || more.length > 0 || !day.hasYear ? null : day;
};
function startsOf(places: readonly Place[]): Dated[] {
  return places.flatMap((place): Dated[] => {
    if (place.text.length > 200 || isReckoned(place)) return [];
    const day = onlyDay(place);
    if (day === null || stretchesIn(place.text).length > 0) return [];
    const label = labelOf(place);
    const [head, tail] = [place.text.slice(0, day.at), place.text.slice(day.at + day.text.length)];
    const isStart = label !== null ? STARTS.test(label) && !ENDS.test(label) : (ALONE.test(head.trim() === "" ? "" : head) && tail.trim() === "") || BEGINS.test(head);
    return isStart ? [{ place, day }] : [];
  });
}
/** The terms of a file: a length and the day it ends in one sentence, or each under its label. */
function termsOf(places: readonly Place[]): Term[] {
  const lengths = places.flatMap((p) => {
    const [long, ...more] = stretchesIn(p.text);
    const label = labelOf(p);
    return long === undefined || more.length > 0 || label === null || !TERM.test(label) || momentsIn(p.text).length > 0 ? [] : [{ long, from: p.id }];
  });
  return places.flatMap((place): Term[] => {
    if (isReckoned(place)) return [];
    const [days, longs, label] = [momentsIn(place.text), stretchesIn(place.text), labelOf(place)];
    const [end] = days;
    if (end === undefined || days.length > 1 || !end.hasYear || longs.length > 1) return [];
    const [long] = longs;
    const isEnd = ENDS.test(label ?? place.text.slice(Math.max(0, end.at - 40), end.at));
    if (!isEnd) return [];
    if (long !== undefined) return [{ long, end, place, from: place.id }];
    return lengths.map((l) => ({ ...l, end, place }));
  });
}
/** A deadline that is no longer as far as it says from the day it is counted from. */
function byTerms(before: readonly Place[], after: readonly Place[]): Unsaid[] {
  const starts = startsOf(before);
  if (starts.length === 0) return [];
  const terms = termsOf(before);
  if (terms.length === 0) return [];
  const [startsNow, termsNow] = [startsOf(after), termsOf(after)];
  return terms.flatMap((t): Unsaid[] => {
    const held = starts.filter((s) => s.place.id !== t.place.id && isAsLong(s.day.n, t.end.n, t.long));
    const own = termsNow.find((x) => x.place.id === t.place.id && x.from === t.from);
    if (own === undefined || held.length === 0 || own.long.of !== t.long.of) return [];
    const now = held.flatMap((s) => startsNow.find((x) => x.place.id === s.place.id) ?? []);
    const [first] = now;
    if (first === undefined || now.length < held.length || now.some((s) => isAsLong(s.day.n, own.end.n, own.long))) return [];
    const [from] = held;
    const isEndNew = own.end.n !== t.end.n;
    const isStartNew = first.day.n !== from?.day.n;
    if (!isEndNew && !isStartNew && own.long.n === t.long.n) return [];
    const long = own.end.n < first.day.n ? "it lies before that day" : `it is ${lengthLike(first.day.n, own.end.n, own.long)}`;
    const was = isEndNew && !isStartNew && own.long.n === t.long.n ? `"${t.end.text}"` : `${t.long.text} after ${from?.day.text ?? ""}`;
    const figures = [own.end.text, ...(isStartNew ? [first.day.text] : []), ...(own.long.n === t.long.n ? [] : [own.long.text])];
    return [{ place: own.place, at: own.end.at, shows: own.end.text, was, now: `from ${first.day.text} ${long}${own.end.n < first.day.n ? "" : `, not ${own.long.text}`}`, figures }];
  });
}

/**
 * What the sentences, paragraphs and rows of a text made of each other before a save, and do not make now. `rows`: of a
 * workbook, whose places are single cells, its whole rows.
 */
export function unsaidAcross(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] } = { before, after }): Unsaid[] {
  const all = [...byPassages(new Map(rows.before.map((p) => [p.id, p])), rows.after), ...byTerms(rows.before, rows.after)];
  return [...new Map(all.map((u) => [`${u.place.id} ${u.at}`, u])).values()];
}
