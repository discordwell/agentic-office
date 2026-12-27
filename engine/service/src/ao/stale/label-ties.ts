// A fact that a file gives twice under one label, in a summary's row "Notice | 3 months" and in the clause under the
// heading "4. Notice", whatever the form each has it in, "three months" or "12 weeks", once a save changed one of the
// two alone. Certain, since both gave the same before and the label ties them.
import { datesIn, sameDate, type DateIn } from "./dates.ts";
import { figuresIn } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";
import { IN_WORDS, measuresIn, numberOf, type Measure } from "./said-twice.ts";

export interface TieBroken {
  /** The one that gives the old value yet, and what it gives. */
  readonly place: Place;
  readonly at: number;
  readonly column: number | null;
  readonly shows: string;
  /** The one that gives another now, by what stands there, and its words for it. */
  readonly other: Place;
  readonly otherAt: number;
  readonly gives: string;
}

interface Value {
  readonly kind: "day" | "month" | "time" | "money" | "share" | "length" | "measure" | "code" | "count";
  readonly text: string;
  readonly at: number;
  readonly is: string;
  readonly date?: DateIn;
}

const NUMBER = String.raw`\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?`;
const COUNT = `(?:${NUMBER}|${IN_WORDS})`;
const numberIn = (words: string): number | null => (/\d/u.test(words) ? Number(words.replace(/,/gu, "")) : numberOf(words));

const HALF_DAY = 12;
const TIME = /(?<![\d.,:£$€])(?:(?<h>[01]?\d|2[0-3])(?:[:.](?<m>[0-5]\d))? ?(?<ap>[ap])\.?m\b\.?|(?<hh>[01]?\d|2[0-3]):(?<mm>[0-5]\d)(?![\d:])|(?<!\p{L})(?<word>noon|midday|midnight)(?!\p{L}))/giu;
const SCALE: Readonly<Record<string, number>> = { k: 1e3, thousand: 1e3, m: 1e6, million: 1e6, bn: 1e9, billion: 1e9 };
const MONEY = new RegExp(String.raw`(?<unit>[£$€]) ?(?<n>${NUMBER}) ?(?<scale>k|m|bn|thousand|million|billion)?(?![\p{L}\d])`, "giu");
const SHARE = new RegExp(String.raw`(?<![\p{L}\d.,-])(?:(?<n>${COUNT}) ?(?:%|per ?cent(?!\p{L})|percent(?!\p{L}))|(?<part>half|a quarter|a third)(?= (?:of )?(?:the|its|their|his|her|this|that|all)(?!\p{L})))`, "giu");
const PARTS: Readonly<Record<string, number>> = { half: 50, "a quarter": 25, "a third": 33.33 };
const NTH = ["", "first", "second", "third", "fourth", "fifth", "sixth", "seventh", "eighth", "ninth", "tenth"];
const PERIOD = "days?|nights?|weeks?|fortnights?|months?|quarters?|years?";
const LENGTH = new RegExp(String.raw`(?<![\p{L}\d.,–-])(?:(?<n>${COUNT}|an?|every(?: (?:other|(?<nth>\d{1,2}(?:st|nd|rd|th)|${NTH.slice(1).join("|")})))?)[ -](?:(?:calendar|clear|full|whole|consecutive) )?(?<per>${PERIOD})['’]?(?!\p{L})|(?<often>quarterly|fortnightly|half-yearly)(?!\p{L}))`, "giu");
const PERIODS: readonly (readonly [RegExp, string, number])[] = [
  [/^(?:day|night)/iu, "d", 1],
  [/^week/iu, "d", 7],
  [/^fortnight/iu, "d", 14],
  [/^month/iu, "m", 1],
  [/^quarter/iu, "m", 3],
  [/^half/iu, "m", 6],
  [/^year/iu, "m", 12],
];
function lengthOf({ n = "", nth, per, often }: Readonly<Record<string, string | undefined>>): string | null {
  const [, unit, by] = PERIODS.find(([is]) => is.test(per ?? often ?? "")) ?? [];
  if (unit === undefined || by === undefined) return null;
  const count = often !== undefined || /^(?:an?|every)$/iu.test(n) ? 1 : /other$/iu.test(n) ? 2 : nth !== undefined ? (Number.parseInt(nth, 10) || NTH.indexOf(nth.toLowerCase())) : numberIn(n);
  return count === null || count <= 0 ? null : `${unit}${count * by}`;
}
const MONTHS = /(?<!\p{L})(?:January|February|March|April|May|June|July|August|September|October|November|December)(?!\p{L})/gu;
const CODE = /(?<![\p{L}\d./-])\p{Lu}{1,4}-?\d{1,6}(?![\p{L}\d]|[./-]\d)/gu;
const BARE = new RegExp(String.raw`(?<![\p{L}\d.,/:£$€–-])${COUNT}(?![\p{L}\d%/:–-]|[.,]\d)`, "giu");

const WORDED = new RegExp(IN_WORDS, "giu");
/** The longest name of a unit, and more. */
const UNIT = 24;
const measured = ({ unit: [of, [by = 1]], n }: Measure, text: string, at: number): Value => ({ kind: "measure", text, at, is: `${of} ${(n * by).toPrecision(4)}` });

type Reads = (text: string) => Value[];
const READS: readonly Reads[] = [
  (t) => datesIn(t).flatMap((date): Value[] => (date.days.some((d) => d.d === null) ? [] : [{ kind: "day", text: date.text, at: date.at, is: "", date }])),
  (t) => [...t.matchAll(MONEY)].map((m): Value => ({ kind: "money", text: m[0].trim(), at: m.index, is: `${m.groups?.["unit"] ?? ""}${Number((m.groups?.["n"] ?? "").replace(/,/gu, "")) * (SCALE[(m.groups?.["scale"] ?? "").toLowerCase()] ?? 1)}` })),
  (t) => [...t.matchAll(TIME)].map((m): Value => {
    const { h, m: min = "00", ap = "", hh, mm = "00", word } = m.groups ?? {};
    const is = word !== undefined ? (/^midnight$/iu.test(word) ? 0 : HALF_DAY * 60) : h !== undefined ? ((Number(h) % HALF_DAY) + (ap.toLowerCase() === "p" ? HALF_DAY : 0)) * 60 + Number(min) : Number(hh) * 60 + Number(mm);
    return { kind: "time", text: m[0], at: m.index, is: String(is) };
  }),
  (t) => [...t.matchAll(SHARE)].flatMap((m): Value[] => {
    const n = m.groups?.["part"] === undefined ? numberIn(m.groups?.["n"] ?? "") : PARTS[m.groups["part"].toLowerCase()];
    return n === null || n === undefined ? [] : [{ kind: "share", text: m[0], at: m.index, is: String(n) }];
  }),
  (t) => [...t.matchAll(LENGTH)].flatMap((m): Value[] => {
    const is = lengthOf(m.groups ?? {});
    return is === null ? [] : [{ kind: "length", text: m[0].replace(/['’]$/u, ""), at: m.index, is }];
  }),
  (t) => measuresIn(t).map((m) => measured(m, m.text, m.at)),
  // "Eight knots", which the reader of measures knows by digits alone.
  (t) => [...t.matchAll(WORDED)].flatMap((m): Value[] => {
    const digits = `${numberOf(m[0]) ?? ""}`;
    const [first] = measuresIn(digits + t.slice(m.index + m[0].length, m.index + m[0].length + UNIT));
    return first?.at === 0 ? [measured(first, m[0] + first.text.slice(digits.length), m.index)] : [];
  }),
  (t) => [...t.matchAll(CODE)].map((m): Value => ({ kind: "code", text: m[0], at: m.index, is: m[0].replace("-", "") })),
  (t) => [...t.matchAll(MONTHS)].flatMap((m): Value[] => (m[0] === "May" && m.index === 0 ? [] : [{ kind: "month", text: m[0], at: m.index, is: m[0] }])),
  (t) => [...t.matchAll(BARE)].flatMap((m): Value[] => {
    const n = numberIn(m[0]);
    return n === null || /^(?:one|zero|hundred|thousand|million)$/iu.test(m[0]) ? [] : [{ kind: "count", text: m[0], at: m.index, is: String(n) }];
  }),
];
/** The values of a text, whatever form each has: "£2m" and "£2,000,000", "two weeks" and "14 days", "noon" and "12:00". */
export function factsIn(text: string): Value[] {
  let rest = text;
  return READS.flatMap((read) => {
    const all = read(rest);
    for (const v of all) rest = rest.slice(0, v.at) + "\u0001".repeat(v.text.length) + rest.slice(v.at + v.text.length);
    return all;
  }).toSorted((a, b) => a.at - b.at);
}
const same = (a: Value, b: Value): boolean => a.kind === b.kind && (a.date === undefined || b.date === undefined ? a.is === b.is : sameDate(a.date, b.date));

/** Words of a label that say of no fact which it is. */
const LITTLE = new Set(["the", "and", "for", "from", "with", "per", "our", "your", "its", "this", "that", "are", "was", "is", "of", "to", "in", "on", "by", "at", "a", "an", "period", "date", "day", "days", "time", "amount", "term", "length", "number", "please", "note", "more", "less", "than", "over", "under", "least", "most", "each", "every", "all", "other", "further", "up", "down", "before", "after", "last", "next", "new", "old", "year", "month", "week"]);
/** Letters of a word that tell it, and words of a label. */
const [STEM, LABEL] = [8, 5];
/** "4. Notice period:" by its telling words, "notice". */
function nameOf(label: string): string {
  const words = label.replace(/^[\s\d.()§–-]+/u, "").toLowerCase().match(/\p{L}[\p{L}\d’']*/gu) ?? [];
  const telling = words.filter((w) => !LITTLE.has(w));
  const stems = (telling.length > 0 ? telling : words).map((w) => w.replace(/['’]s$/u, "").replace(/(?<=\p{L}{3})(?:ing|ed|s)$/u, "").slice(0, STEM));
  return [...new Set(stems)].toSorted().join(" ");
}

/** One value a file gives under a label: a cell of a row, or the words that a heading stands over. */
interface Fact {
  readonly place: Place;
  readonly column: number | null;
  readonly text: string;
  /** Where that text starts in the place's own. */
  readonly from: number;
}
interface Told {
  readonly rows: ReadonlyMap<string, readonly Fact[]>;
  readonly parts: ReadonlyMap<string, readonly (readonly Fact[])[]>;
}

const ROOM = 60;
/** The words that lead a paragraph as its label, "Notice. Either side may …", and where the rest begins. */
const LEAD = /^\s*(?:\d+(?:\.\d+)*[.)]?\s+)?(?<label>\p{Lu}[^.:!?\d|]{2,40})(?:[.:]| [–—])\s+(?=\S)/u;

/** The rows that give a label one value, by the label's name, and the parts that a heading or a lead names. */
function factsUnder(places: readonly Place[]): Told {
  const rows = new Map<string, Fact[]>();
  const parts = new Map<string, Fact[][]>();
  let open: Fact[] | null = null;
  const file = (map: Map<string, Fact[]>, name: string, fact: Fact): void => void (name === "" || map.set(name, [...(map.get(name) ?? []), fact]));
  const start = (name: string): Fact[] => {
    const own: Fact[] = [];
    if (name !== "") parts.set(name, [...(parts.get(name) ?? []), own]);
    return own;
  };
  for (const place of places) {
    if (place.kind === "running" || place.kind === "unseen" || place.computed === true || place.drawn !== undefined) continue;
    if (place.cells !== undefined) {
      const filled = place.cells.flatMap((text, k) => (text.trim() === "" ? [] : [{ text, k }]));
      const [first, second, ...more] = filled;
      if (first !== undefined && second !== undefined && more.length === 0 && second.text.length <= ROOM) {
        const from = place.text.indexOf(second.text, first.text.length);
        file(rows, nameOf(first.text), { place, column: second.k, text: second.text, from: Math.max(0, from) });
      }
      continue;
    }
    if (place.kind === "head") {
      open = start(nameOf(place.text));
      continue;
    }
    const lead = LEAD.exec(place.text);
    const label = lead?.groups?.["label"] ?? "";
    if (lead !== null && label.split(/\s+/u).length <= LABEL) {
      const rest: Fact = { place, column: null, text: place.text.slice(lead[0].length), from: lead[0].length };
      if (rest.text.length <= ROOM) file(rows, nameOf(label), rest);
      else start(nameOf(label)).push(rest);
      if (open !== null) open.push(rest);
      continue;
    }
    open?.push({ place, column: null, text: place.text, from: 0 });
  }
  return { rows, parts };
}

/** Words by which a text gives a value that was, or that holds for something else. */
const ONCE = /(?<!\p{L})(?:previous\p{L}*|former\p{L}*|original\p{L}*|used to|no longer|instead of|was|were|until now|earlier)(?!\p{L})/iu;

/** A row's words beside its values from which on a bare number or a month in it may be of anything. */
const FEW = 3;
/** The values that a row and a clause both give, where each gives it once. */
function shared(row: string, clause: string): (readonly [Value, Value])[] {
  const [x, y] = [factsIn(row), factsIn(clause)];
  const beside = (x.reduce((t, v) => t.replace(v.text, " "), row).match(/\p{L}{3,}/gu) ?? []).length;
  const mayBeAny = (v: Value): boolean => (v.kind === "count" && x.length > 1) || ((v.kind === "count" || v.kind === "month") && beside >= FEW);
  return x.filter((v) => !mayBeAny(v)).flatMap((v) => {
    const its = y.filter((w) => same(v, w));
    const [one] = its;
    return one !== undefined && its.length === 1 && x.filter((w) => same(v, w)).length === 1 ? [[v, one] as const] : [];
  });
}

/** What a text gives in place of `was` now: its one new value of the same kind, where it has `was` no more. */
function instead(was: Value, before: string, after: string): Value | null {
  const [old, now] = [factsIn(before), factsIn(after)];
  if (now.some((v) => same(v, was))) return null;
  const fresh = now.filter((v) => v.kind === was.kind && !old.some((o) => same(o, v)));
  return fresh.length === 1 ? (fresh[0] ?? null) : null;
}

/** Where a text gives a value. */
const givesOf = (text: string, value: Value): Value | undefined => factsIn(text).find((v) => same(v, value));

/** What was left beside what moved; nothing where the one is gone too, or where either speaks of what was. */
function told(left: Fact, value: Value | undefined, moved: Fact, gives: Value): TieBroken[] {
  if (value === undefined || ONCE.test(sentenceAt(left.text, value.at)) || ONCE.test(sentenceAt(moved.text, gives.at))) return [];
  return [{ place: left.place, at: left.from + value.at, column: left.column, shows: value.text, other: moved.place, otherAt: moved.from + gives.at, gives: gives.text }];
}

/** The row and the words that both gave some values, as they were and as they are. */
interface Pair {
  readonly row: readonly [was: Fact, now: Fact];
  readonly clause: readonly [was: Fact, now: Fact];
  /** All that stands under the clause's heading now: a value that moved on to the next paragraph is still there. */
  readonly beside: readonly Fact[];
}
function brokenIn({ row: [row, rowNow], clause: [clause, clauseNow], beside }: Pair): TieBroken[] {
  return shared(row.text, clause.text)
    .flatMap(([inRow, inClause]): TieBroken[] => {
      const [rowGives, clauseGives] = [instead(inRow, row.text, rowNow.text), instead(inClause, clause.text, clauseNow.text)];
      const stands = (v: Value): boolean => beside.some((c) => givesOf(c.text, v) !== undefined);
      if (rowGives === null && clauseGives !== null) return stands(inRow) ? [] : told(rowNow, givesOf(rowNow.text, inRow), clauseNow, clauseGives);
      if (rowGives !== null && clauseGives === null) return stands(rowGives) ? [] : told(clauseNow, givesOf(clauseNow.text, inClause), rowNow, rowGives);
      return [];
    })
    .slice(0, 1);
}

const alone = <T>(all: readonly T[] | undefined): T | undefined => (all?.length === 1 ? all[0] : undefined);

/** A row and the paragraph under the heading, or after the lead, of the same name. */
function underLabel(name: string, row: Pair["row"], old: Told, now: Told): Pair[] {
  const [part, partNow] = [alone(old.parts.get(name)), alone(now.parts.get(name))];
  const clause = alone(part?.filter((c) => c.place.id !== row[0].place.id && shared(row[0].text, c.text).length > 0));
  const clauseNow = partNow?.find((c) => c.place.id === clause?.place.id);
  return clause === undefined || clauseNow === undefined || partNow === undefined ? [] : [{ row, clause: [clause, clauseNow], beside: partNow }];
}

/** Values that a sentence gives of a row by chance: a bare number and a month are of anything. */
const SURE: ReadonlySet<Value["kind"]> = new Set(["day", "time", "money", "share", "length", "measure", "code"]);
/** A row and the one sentence of the file that has all the words of its label, two or more, and a value of its. */
function byName(name: string, row: Pair["row"], before: readonly Place[], now: ReadonlyMap<string, Place>): Pair[] {
  const words = name.split(" ").filter((w) => !LITTLE.has(w));
  if (words.length < 2) return [];
  const said = alone(before.flatMap((place) => {
    if (place.cells !== undefined || place.kind === "head" || place.kind === "running" || place.kind === "unseen" || place.computed === true || place.id === row[0].place.id) return [];
    if (!words.every((w) => place.text.toLowerCase().includes(w))) return [];
    return shared(row[0].text, place.text).filter(([, v]) => SURE.has(v.kind) && words.every((w) => sentenceAt(place.text, v.at).toLowerCase().includes(w))).slice(0, 1).map(() => place);
  }));
  const is = said === undefined ? undefined : now.get(said.id);
  if (said === undefined || is === undefined) return [];
  const fact = (place: Place): Fact => ({ place, column: null, text: place.text, from: 0 });
  return [{ row, clause: [fact(said), fact(is)], beside: [fact(is)] }];
}

export function tiesBroken(before: readonly Place[], after: readonly Place[]): TieBroken[] {
  const old = factsUnder(before);
  if (old.rows.size === 0) return [];
  const now = factsUnder(after);
  const places = new Map(after.map((p) => [p.id, p]));
  return [...old.rows].flatMap(([name, facts]): TieBroken[] => {
    const [row, rowNow] = [alone(facts), alone(now.rows.get(name))];
    if (row === undefined || rowNow === undefined || row.place.id !== rowNow.place.id || factsIn(row.text).length === 0) return [];
    const [pair] = [...underLabel(name, [row, rowNow], old, now), ...byName(name, [row, rowNow], before, places)];
    return pair === undefined ? [] : brokenIn(pair);
  });
}
