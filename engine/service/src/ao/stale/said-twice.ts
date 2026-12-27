// What a sentence says twice in two forms, once a save changed one of them alone: "twenty (45) days", "8 km (3.1
// miles)", "£1,000 (£1,080 with VAT)", "16:00 CET (14:00 GMT)", "£30 a month, £300 a year", "9 of 20, 40%", 65% and
// "the other 40%", "three boats" and four of them named. Certain, as the two agreed before.
import { datesIn } from "./dates.ts";
import { decimalsOf, digitsLike, figuresIn, halfOf, isShort } from "./figures.ts";

/** One form of what is said twice, and what the other makes in it. */
export interface Side {
  readonly text: string;
  readonly at: number;
}
/** What is said twice, by its two sides in the words' order. */
export interface Twice {
  readonly sides: readonly [Side, Side];
  /** Whether they agree; `from`: the same words before the save. */
  readonly agrees: (from: Twice | null) => boolean;
  /** What side `of` is or makes now in the form of the other. */
  readonly makes: (of: 0 | 1, from: Twice) => string;
  /** What the kind of claim compares: a length, an offset, a rate. */
  readonly value?: number;
}
export type Read = (text: string) => Twice[];

export interface Untwice {
  readonly at: number;
  readonly shows: string;
  readonly was: string;
  readonly now: string;
  readonly figures: readonly string[];
}

const near = (a: number, b: number, by: number): boolean => Math.abs(a - b) <= by + 1e-9;
export const plain = (n: number, digits: number): string => String(Math.round(n * 10 ** digits) / 10 ** digits);
/** An amount in the form of another, its pence only where it has any; one in millions in as few decimals as give it. */
export const money = (n: number, like: string): string =>
  digitsLike(figuresIn(like).some(isShort) ? String(Number(n.toFixed(3))) : n.toFixed(2).replace(/\.00$/u, ""), like, ",");

const ONES = "zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen".split(" ");
const TENS = "twenty thirty forty fifty sixty seventy eighty ninety".split(" ");
const SCALES: ReadonlyMap<string, number> = new Map([["hundred", 100], ["thousand", 1000], ["million", 1_000_000]]);
const WORD = `(?:${[...ONES, ...TENS, ...SCALES.keys()].join("|")})`;
/** Two to nineteen in words, as a pattern. */
export const COUNTS: string = ONES.slice(2).join("|");
/** A number in words, as a pattern. */
export const IN_WORDS: string = `(?<!\\p{L})${WORD}(?:(?:[ -]| and )${WORD})*(?!\\p{L})`;
const NUMBER_WORDS = new RegExp(IN_WORDS, "giu");

/** The number that words say, "four hundred and fifty"; null for words that say none. */
export function numberOf(words: string): number | null {
  let [all, part] = [0, 0];
  for (const w of words.toLowerCase().split(/[ -]+/u)) {
    if (w === "and") continue;
    const [one, ten, scale] = [ONES.indexOf(w), TENS.indexOf(w), SCALES.get(w)];
    if (one >= 0) part += one;
    else if (ten >= 0) part += (ten + 2) * 10;
    else if (scale === undefined) return null;
    else if (scale === 100) part = (part === 0 ? 1 : part) * 100;
    else [all, part] = [all + (part === 0 ? 1 : part) * scale, 0];
  }
  return all + part;
}

/** "Twenty (20)", "four hundred pounds (£400)" and "20 (twenty)". */
const inWords: Read = (text) =>
  [...text.matchAll(NUMBER_WORDS)].flatMap((m): Twice[] => {
    const n = numberOf(m[0]);
    const words: Side = { text: m[0], at: m.index };
    const after = /^(?: \p{L}+){0,2} ?\((?:\p{L}+ )?(?<n>[£$€]? ?\d[\d.,]*\d|\d)(?!\d)/u.exec(text.slice(m.index + m[0].length));
    const before = /(?<n>[£$€]? ?\d[\d.,]*\d|\d)(?: \p{L}+){0,2} ?\($/u.exec(text.slice(0, m.index));
    const digits = after?.groups?.["n"] ?? before?.groups?.["n"];
    if (n === null || digits === undefined) return [];
    const [f] = figuresIn(digits.trim());
    if (f === undefined) return [];
    const own: Side = { text: digits.trim(), at: after === null ? before?.index ?? 0 : m.index + m[0].length + after[0].length - digits.length };
    const sides = after === null ? ([own, words] as const) : ([words, own] as const);
    return [{ sides, agrees: () => Number(f.n) === n, makes: () => "" }];
  });

export type Unit = readonly [of: string, by: readonly number[]];
const UNITS: readonly (readonly [words: string, unit: Unit])[] = [
  ["mm|millimet(?:re|er)s?", ["length", [0.001]]], ["cm|centimet(?:re|er)s?", ["length", [0.01]]], ["km|kilomet(?:re|er)s?", ["length", [1000]]], ["m|met(?:re|er)s?", ["length", [1]]],
  ["inch(?:es)?", ["length", [0.0254]]], ["ft|foot|feet", ["length", [0.3048]]], ["yards?|yd", ["length", [0.9144]]], ["miles?|mi", ["length", [1609.344]]],
  ["kg|kilos?|kilograms?", ["mass", [1]]], ["g|grams?", ["mass", [0.001]]], ["tonnes?|t", ["mass", [1000]]], ["lbs?|pounds", ["mass", [0.45359237]]], ["oz|ounces?", ["mass", [0.0283495]]], ["stone", ["mass", [6.35029]]],
  ["ml|millilit(?:re|er)s?", ["volume", [0.001]]], ["l|lit(?:re|er)s?", ["volume", [1]]], ["pints?", ["volume", [0.568261, 0.473176]]], ["gallons?|gal", ["volume", [4.54609, 3.78541]]],
  ["m²|m2|sq\\.? m|square met(?:re|er)s?", ["area", [1]]], ["ha|hectares?", ["area", [10_000]]], ["acres?", ["area", [4046.86]]], ["ft²|sq\\.? ft|square feet", ["area", [0.092903]]],
  ["km/h|kph", ["speed", [1]]], ["mph", ["speed", [1.609344]]], ["knots?", ["speed", [1.852]]],
  ["minutes?|mins?", ["time", [1]]], ["hours?|hrs?|h", ["time", [60]]], ["days?", ["days", [1]]], ["weeks?", ["days", [7]]],
  ["° ?C", ["heat", [1]]], ["° ?F", ["heat", [2]]],
];
const MEASURE = new RegExp(`(?<![\\d.,–—-])(?<n>\\d{1,3}(?:,\\d{3})+(?:\\.\\d+)?|\\d+(?:\\.\\d+)?)[ -]?(?:${UNITS.map(([w], k) => `(?<u${k}>${w})`).join("|")})(?![\\p{L}\\p{N}²/])`, "giu");
/** What stands between a measure and the same in another unit. */
const SAME = /^,? ?(?:\(|\/|=|≈|or) ?(?:about |around |roughly |approx\.? |ca\.? |or |~|≈)?$/iu;
/** The share by which two measures miss each other that no rounding makes. */
const OFF = 0.06;

export interface Measure extends Side {
  readonly n: number;
  readonly digits: number;
  readonly unit: Unit;
  readonly name: string;
}
export const measuresIn = (text: string): Measure[] =>
  [...text.matchAll(MEASURE)].flatMap((m): Measure[] => {
    const [, unit] = UNITS.find((_, k) => m.groups?.[`u${k}`] !== undefined) ?? [];
    const n = (m.groups?.["n"] ?? "").replace(/,/gu, "");
    return unit === undefined ? [] : [{ text: m[0], at: m.index, n: Number(n), digits: n.split(".")[1]?.length ?? 0, unit, name: m[0].slice((m.groups?.["n"] ?? "").length) }];
  });
/** A measure in the unit of another, in each of the ways these units have. */
export function turned({ n, unit: [of, by] }: Measure, { unit: [, to] }: Measure): number[] {
  if (of === "heat") return by[0] === to[0] ? [n] : [by[0] === 1 ? n * 1.8 + 32 : (n - 32) / 1.8];
  return by.flatMap((a) => to.map((b) => (n * a) / b));
}
const inUnits: Read = (text) => {
  const all = measuresIn(text);
  return all.flatMap((a, k): Twice[] => {
    const b = all[k + 1];
    if (b === undefined || a.unit[0] !== b.unit[0] || a.unit[1][0] === b.unit[1][0] || !SAME.test(text.slice(a.at + a.text.length, b.at))) return [];
    const isRight = turned(a, b).some((x) => near(x, b.n, 0.5 * 10 ** -b.digits)) || turned(b, a).some((x) => near(x, a.n, 0.5 * 10 ** -a.digits));
    const isNear = turned(a, b).some((x) => near(x, b.n, (a.unit[0] === "heat" ? 0.02 : OFF) * Math.abs(b.n)));
    const sides = [a, b] as const;
    return [{ sides, value: b.n / a.n, agrees: (from) => isRight || (from !== null && isNear), makes: (of, from) => {
      const to = sides[of === 0 ? 1 : 0];
      // A gallon and a pint have two sizes: the one that the words had.
      const by = of === 0 ? (from.value ?? 1) : 1 / (from.value ?? 1);
      const [n = 0] = turned(sides[of], to).toSorted((x, y) => Math.abs(x - sides[of].n * by) - Math.abs(y - sides[of].n * by));
      const digits = plain(n, Math.max(to.digits, to.n < 10 ? 1 : 0));
      return `${digits.replace(/\B(?=(?:\d{3})+(?!\d))(?<!\.\d*)/gu, ",")}${to.name}`;
    } }];
  });
};

const TAX = /(?<!\p{L})(?:vat|tax|gst|mwst|ust|tva|iva|btw|moms|mva)(?!\p{L})/iu;
/** An amount with its tax beside the one without. */
const withTax: Read = (text) => {
  const all = figuresIn(text).filter((f) => f.unit !== null && f.unit !== "%");
  return all.flatMap((a, k): Twice[] => {
    const b = all[k + 1];
    if (b === undefined || a.unit !== b.unit) return [];
    const [between, end] = [text.slice(a.at + a.text.length, b.at), /^[^().;]*/u.exec(text.slice(b.at + b.text.length))?.[0] ?? ""];
    if (between.length > 24 || /\d/u.test(between) || !/[(,/]/u.test(between) || !TAX.test(between + end)) return [];
    const value = Number(b.n) / Number(a.n);
    const rate = Math.abs(value > 1 ? value - 1 : 1 / value - 1) * 100;
    return [{ sides: [a, b], value, agrees: (from) => (from === null ? rate > 1 && rate < 30 && near(rate * 2, Math.round(rate * 2), 0.02) : near(Number(a.n) * (from.value ?? 0), Number(b.n), isShort(a) ? halfOf(b) + halfOf(a) * (from.value ?? 0) : 1)),
      makes: (of, from) => money(of === 0 ? Number(a.n) * (from.value ?? 0) : Number(b.n) / (from.value ?? 1), (of === 0 ? b : a).text) }];
  });
};

const ZONE = "UTC|GMT|BST|CEST|CET|EEST|EET|WEST|WET|MSK|IST|EST|EDT|ET|CST|CDT|CT|MST|MDT|MT|PST|PDT|PT|JST|SGT|AEST|AEDT";
const AT = new RegExp(`(?<![\\d.:])(\\d{1,2})(?:[:.](\\d\\d))? ?(am|pm|a\\.m\\.|p\\.m\\.)? ?(${ZONE})(?!\\p{L})`, "gu");
const DAY = 1440;
/** One moment by the clocks of two places. */
const inZones: Read = (text) => {
  const all = [...text.matchAll(AT)].map((m) => {
    const isHalf = m[3] !== undefined;
    return { text: m[0], at: m.index, zone: m[4] ?? "", n: ((isHalf ? Number(m[1]) % 12 : Number(m[1])) + (/^p/u.test(m[3] ?? "") ? 12 : 0)) * 60 + Number(m[2] ?? 0) };
  });
  return all.flatMap((a, k): Twice[] => {
    const b = all[k + 1];
    if (b === undefined || a.zone === b.zone || !/^,? ?(?:\(|\/|=|or|and)? ?(?:\(|or )?$/u.test(text.slice(a.at + a.text.length, b.at))) return [];
    const value = (b.n - a.n + DAY) % DAY;
    const clock = (n: number, like: string): string => {
      const at = (n + 2 * DAY) % DAY;
      const [h, m] = [Math.floor(at / 60), String(at % 60).padStart(2, "0")];
      const half = / ?[ap]\.?m\.?/u.exec(like)?.[0];
      return half === undefined ? `${h}${/[.:]/u.exec(like)?.[0] ?? ":"}${m}` : `${h % 12 === 0 ? 12 : h % 12}${at % 60 === 0 && !/[.:]\d/u.test(like) ? "" : `:${m}`}${half.replace(/[ap]/u, h < 12 ? "a" : "p")}`;
    };
    return [{ sides: [a, b], value, agrees: (from) => from === null || from.value === value, makes: (of, from) => (of === 0 ? `${clock(a.n + (from.value ?? 0), b.text)} ${b.zone}` : `${clock(b.n - (from.value ?? 0), a.text)} ${a.zone}`) }];
  });
};

const PERIODS: readonly (readonly [short: RegExp, long: RegExp, times: number])[] = [
  [/^ ?(?:\/|(?:a|per|each|every) )(?:calendar )?month|^ ?monthly/iu, /^ ?(?:\/|(?:a|per|each|every) )(?:year|annum)|^ ?(?:yearly|annually)/iu, 12],
  [/^ ?(?:\/|(?:a|per|each|every|for (?:a|each|every)) )(?:half[ -]year|six months)|^ ?half[ -]yearly/iu, /^ ?(?:\/|(?:a|per|each|every) )(?:year|annum)|^ ?(?:yearly|annually)/iu, 2],
  [/^ ?(?:\/|(?:a|per|each|every) )quarter|^ ?quarterly/iu, /^ ?(?:\/|(?:a|per|each|every) )(?:year|annum)|^ ?(?:yearly|annually)/iu, 4],
  [/^ ?(?:\/|(?:a|per|each|every) )week|^ ?weekly/iu, /^ ?(?:\/|(?:a|per|each|every) )(?:year|annum)|^ ?(?:yearly|annually)/iu, 52],
  [/^ ?(?:\/|(?:a|per|each|every) )month|^ ?monthly/iu, /^ ?(?:\/|(?:a|per|each|every) )quarter|^ ?quarterly/iu, 3],
];
/** An amount a month beside the same a year, at most `gap` signs apart. */
export const periodsWithin = (gap: number): Read => (text) => {
  const all = figuresIn(text).filter((f) => f.unit !== null && f.unit !== "%");
  const after = (f: (typeof all)[number]): string => text.slice(f.at + f.text.length);
  return all.flatMap((a, k): Twice[] => {
    const b = all[k + 1];
    if (b === undefined || a.unit !== b.unit || b.at - a.at - a.text.length > gap) return [];
    const of = PERIODS.find(([short, long]) => (short.test(after(a)) && long.test(after(b))) || (long.test(after(a)) && short.test(after(b))));
    if (of === undefined) return [];
    const isUp = of[0].test(after(a)) && of[1].test(after(b));
    const [x, y] = [Number(a.n), Number(b.n)];
    const [per, by] = [a, b].map((f) => /^ ?(?:\/ ?|(?:for )?\p{L}+ )?(?:calendar |six |half[ -])?\p{L}+/u.exec(after(f))?.[0] ?? "") as [string, string];
    const sides = [{ text: a.text + per, at: a.at }, { text: b.text + by, at: b.at }] as const;
    return [{ sides, agrees: (from) => near(isUp ? x * of[2] : x / of[2], y, 0.011 + (from === null ? 0 : halfOf(b) + halfOf(a) * (isUp ? of[2] : 1 / of[2]))), makes: (s) => (s === 0 ? money(isUp ? x * of[2] : x / of[2], b.text) + by : money(isUp ? y / of[2] : y * of[2], a.text) + per) }];
  });
};

const OF = new RegExp(`(?<![\\d.,])(?<k>\\d+|${ONES.slice(1).join("|")}) (?:out )?of (?:the |our |its |their |all )?(?<n>\\d+)(?![\\d.,]*\\d)`, "giu");
/** So many of so many beside their share. */
const asShare: Read = (text) => {
  const shares = figuresIn(text).filter((f) => f.unit === "%");
  const [m, ...more] = text.matchAll(OF);
  const [share] = shares;
  if (m === undefined || more.length > 0 || share === undefined || shares.length > 1) return [];
  const [k, n] = [Number(m.groups?.["k"]) || (numberOf(m.groups?.["k"] ?? "") ?? 0), Number(m.groups?.["n"])];
  const digits = decimalsOf(share);
  const is = Math.round((k / n) * 100 * 10 ** digits) / 10 ** digits;
  return n === 0 || k > n ? [] : [{ sides: [{ text: m[0], at: m.index }, share], agrees: () => is === Number(share.n), makes: (of) => (of === 0 ? `${is}%` : `${Math.round((Number(share.n) / 100) * n * 10) / 10} of ${n}`) }];
};

const REST = /(?<!\p{L})(?:other|others|rest|remaining|remainder|übrige\p{L}*|restliche\p{L}*|autres?|reste)(?!\p{L})/iu;
/** A share and that of the rest. */
const asRest: Read = (text) => {
  const [a, b, ...more] = figuresIn(text).filter((f) => f.unit === "%");
  if (a === undefined || b === undefined || more.length > 0 || !REST.test(text)) return [];
  return [{ sides: [a, b], agrees: () => near(Number(a.n) + Number(b.n), 100, 0), makes: (of) => `${plain(100 - Number((of === 0 ? a : b).n), 2)}%` }];
};

const HOURS = `(\\d{1,2})(?:[.:](\\d\\d))?(?: ?(am|pm|a\\.m\\.|p\\.m\\.))?`;
const SPAN = new RegExp(`(?<![\\d.,:£$€])${HOURS} ?(?:–|—|-|to|until|till|and) ?${HOURS}(?![\\d%]|[.:]\\d)`, "giu");
const LASTS = /(?<![\d.,])(?<n>\d+(?:\.\d+)?)[ -]?(?:(?<h>hours?|hrs?)|minutes?|mins?)(?!\p{L})/giu;
const JOINED = /(?<!\p{L})(?:and|but|with|while|so|where|when|after|before)(?!\p{L})/iu;
const LASTING = /(?<!\p{L})(?:lasts?|lasting|takes?|taking|runs?|long)(?!\p{L})/iu;
/** Words by which a length is another than that of the time beside it: "within 2 hours", "2 hours before". */
const LIMIT = /(?<!\p{L})(?:within|every|up to|at least|at most|allow|first|last|after|before|free for|minimum(?: of)?|maximum(?: of)?) $/iu;
const APART = /^ ?(?:before|after|earlier|later|ahead|notice|free|each|per|a|apart|break|away)(?!\p{L})/iu;
/** The minute of the day that a clock time names; without am or pm as it is written. */
const minuteOf = (h: string | undefined, m: string | undefined, half: string | undefined): number => (half === undefined ? Number(h) : (Number(h) % 12) + (/^p/iu.test(half) ? 12 : 0)) * 60 + Number(m ?? 0);
/** Two times and how long it is between them: "from 7.30 pm to 9 pm (90 minutes)". */
const inClock: Read = (text) => {
  const spans = [...text.matchAll(SPAN)].filter((m) => [m[2], m[3], m[5], m[6]].some((x) => x !== undefined));
  const [span, long] = [spans[0], [...text.matchAll(LASTS)]];
  const [last] = long;
  if (spans.length !== 1 || long.length !== 1 || span === undefined || last === undefined) return [];
  // The cells of a programme's row are held against each other with the rows beside it (slots.ts).
  const between = span.index < last.index ? text.slice(span.index + span[0].length, last.index) : text.slice(last.index + last[0].length, span.index);
  if (between.includes(" | ") || (JOINED.test(between) && !LASTING.test(between)) || LIMIT.test(text.slice(0, last.index)) || APART.test(text.slice(last.index + last[0].length))) return [];
  const isHours = last.groups?.["h"] !== undefined;
  const said = Number(last.groups?.["n"]) * (isHours ? 60 : 1);
  const [from, to] = [minuteOf(span[1], span[2], span[3]), minuteOf(span[4], span[5], span[6])];
  // "7.30 to 9 pm", "10 to 2": the half of the day is open, and the nearer end is meant.
  const isOpen = (span[3] === undefined || span[6] === undefined) && Number(span[1]) <= 12 && Number(span[4]) <= 12;
  const least = (to - from + 2 * DAY) % (isOpen ? DAY / 2 : DAY);
  const by = isOpen && said === least + DAY / 2 ? said : least;
  // "From 9.12 to 8.56": an end before its start makes no length to name.
  const makes = by > 600 && said < 300 ? `not ${last[0]}` : isHours && by % 30 === 0 ? `${by / 60} ${by === 60 ? "hour" : "hours"}` : `${by} minutes`;
  return [{ sides: [{ text: span[0], at: span.index }, { text: last[0], at: last.index }], agrees: () => by === said, makes: () => makes }];
};

const YEAR = /(?<![\d.,/-])(?:1[5-9]|20)\d\d(?![\d%]|[.,/-]\d)/gu;
const AGE = new RegExp(`(?<![\\d.,])(?<n>\\d{1,3}|(?:${TENS.join("|")})(?:[ -](?:${ONES.slice(1, 10).join("|")}))?|${ONES.slice(2).join("|")})[ -]years?(?!\\p{L})`, "giu");
/** "Turns 40", "their 40th birthday". */
const TURNS = /(?<!\p{L})(?:turn(?:s|ed|ing)?|aged) (?<n>\d{1,3})(?![\d%]|[.,/-]\d| (?:years?|per))|(?<![\d.,])(?<o>\d{1,3})(?:st|nd|rd|th) (?:birthday|anniversary|jubilee)/giu;
/** Two years and how many lie between them: "built in 1987 and 40 years old in 2027". */
const inYears: Read = (text) => {
  const [years, turns] = [[...text.matchAll(YEAR)], [...text.matchAll(TURNS)]];
  const ages = turns.length > 0 ? turns : [...text.matchAll(AGE)];
  const [[a, b], [age]] = [years, ages];
  // Two whole dates and the years between them are a stretch of days (own-words.ts).
  if (years.length !== 2 || ages.length !== 1 || datesIn(text).length > 0 || a === undefined || b === undefined || age === undefined) return [];
  const by = Math.abs(Number(a[0]) - Number(b[0]));
  const said = age.groups?.["o"] ?? age.groups?.["n"] ?? "";
  const n = Number(said) || (numberOf(said) ?? 0);
  // "A five-year loan", "5 years of free mooring" beside a plan of five years.
  if (turns.length === 0 && !/^(?:$|[).,;]| (?:old|later|on|long|from|apart|since|after|between)(?!\p{L}))/u.test(text.slice(age.index + age[0].length))) return [];
  return [{ sides: [{ text: `${a[0]} to ${b[0]}`, at: a.index }, { text: age[0], at: age.index }], agrees: (from) => (from === null ? by === n : Math.abs(by - n) <= 1), makes: () => `${by} years` }];
};

export const PARTS: readonly (readonly [words: string, by: number])[] = [
  ["two[ -]thirds", 2 / 3], ["three[ -]quarters", 0.75], ["twice|doubled?|two times", 2], ["three times|trebled?|tripled?", 3],
  ["half", 0.5], ["(?:a|one) third", 1 / 3], ["(?:a|one) quarter", 0.25], ["(?:a|one) tenth", 0.1],
];
const MONEY = "it|that|this|fees?|prices?|costs?|amount|total|sum|rent|budget|grant|deposit|bill|money|balance|takings|income|dues|charge|rate|value";
/** What follows a part of an amount, and not "half a day", "twice a year", "half of the members". */
const PART_OF = `(?=$|[,:;.)]| ?[(£$€]| (?:of )?(?:the |our |its |their |last year's |this |that )?(?:${MONEY})(?!\\p{L})| what | as much| from [£$€]| to [£$€])`;
/** "£225 of £450", which any word of a part tells of. */
const OF_WHOLE = /^ ?(?:out )?of (?:the |our |its )?$/u;
/** Two amounts, the one so many times the other in words: "half, £225 of £450". */
const asPart: Read = (text) => {
  const [a, b, ...more] = figuresIn(text).filter((f) => f.unit !== "%");
  const isWhole = a !== undefined && b !== undefined && OF_WHOLE.test(text.slice(a.at + a.text.length, b.at));
  const found = PARTS.flatMap(([words, by]) => [...text.matchAll(new RegExp(`(?<!\\p{L}${isWhole ? "" : "|(?:first|second|other|last|each) "})(?:${words})(?!\\p{L})`, "giu"))].map((m) => ({ by, m })));
  const [part] = found;
  if (a === undefined || b === undefined || a.unit === null || a.unit !== b.unit || more.length > 0 || found.length !== 1 || part === undefined) return [];
  if (!isWhole && !new RegExp(`^${PART_OF}`, "iu").test(text.slice(part.m.index + part.m[0].length))) return [];
  const [x, y] = [Number(a.n), Number(b.n)];
  const isRight = [x / y, y / x].some((v) => near(v / part.by, 1, 0.004));
  return [{ sides: [{ text: `${a.text} and ${b.text}`, at: a.at }, { text: part.m[0], at: part.m.index }], agrees: () => isRight, makes: () => "" }];
};

const GROUPS = new RegExp(`(?<![\\d.,£$€])(?<k>\\d+|${ONES.slice(2).join("|")}) (?<of>\\p{L}+s) of (?<n>\\d+|${ONES.slice(2).join("|")})(?![\\d.,]*\\d|[\\p{L}%])`, "giu");
/** So many rows of so many, and how many that is: "120 seats, 15 rows of 8". */
const inGroups: Read = (text) => {
  const [m, ...more] = text.matchAll(GROUPS);
  if (m === undefined || more.length > 0) return [];
  const read = (w: string | undefined): number => Number(w) || (numberOf(w ?? "") ?? 0);
  const by = read(m.groups?.["k"]) * read(m.groups?.["n"]);
  const others = figuresIn(text).filter((f) => f.unit === null && (f.at < m.index || f.at >= m.index + m[0].length));
  const [total] = others;
  // "40 chairs and 4 boxes of 10 glasses" are two things.
  const nounAt = (end: number): string => /^ (?!(?:and|or|in|at|make|makes|that|which|so|is|are|for|each|altogether)(?!\p{L}))(\p{L}+)/u.exec(text.slice(end))?.[1] ?? "";
  const [each, whole] = [nounAt(m.index + m[0].length), total === undefined ? "" : nounAt(total.at + total.text.length)];
  if (each !== "" && whole !== "" && each !== whole) return [];
  return others.length !== 1 || total === undefined || by < 10 ? [] : [{ sides: [{ text: m[0], at: m.index }, total], agrees: () => Number(total.n) === by, makes: () => String(by) }];
};

const LISTED = new RegExp(`(?<!\\p{L})(?<n>${ONES.slice(2).join("|")}) (?:\\p{L}+ ){0,3}\\p{L}+: (?<list>[^:;.()]+)[.]?$`, "iu");
/** A number of things, and their names after a colon. */
const asList: Read = (text) => {
  const m = LISTED.exec(text);
  const [words, list = ""] = [m?.groups?.["n"], m?.groups?.["list"]];
  if (m === null || words === undefined || !/ (?:and|or) /u.test(list)) return [];
  const names = list.split(/, (?:and |or )?| and | or /u).filter((x) => x.trim() !== "");
  if (names.some((x) => x.trim().split(/\s+/u).length > 5)) return [];
  const last = { text: list.trim(), at: m.index + m[0].indexOf(list) };
  return [{ sides: [{ text: words, at: m.index }, last], value: names.length, agrees: () => numberOf(words) === names.length, makes: () => String(names.length) }];
};

/** `isUp`: whether the one that stayed is the larger of the two. */
export type Told = (from: string, now: string, makes: string, stale: 0 | 1, isUp: boolean) => Pick<Untwice, "was" | "now">;
const lower = (words: string): string => (/^\p{Lu}\p{Ll}/u.test(words) ? words.slice(0, 1).toLowerCase() + words.slice(1) : words);
export const is: Told = (from, now, makes) => ({ was: lower(from), now: `${lower(now)} is ${makes}` });
/** Two forms that stand side by side, so that a full stop may part them. */
const BESIDE: readonly (readonly [Read, Told])[] = [
  [inWords, (from, now) => ({ was: `"${from}" in ${/\d/u.test(from) ? "words" : "figures"}`, now: `"${now}" stands beside it now` })],
  [inUnits, is],
  [withTax, (from, now, makes, _stale, isUp) => ({ was: `${from} ${isUp ? "with" : "without"} its tax`, now: `at the same rate ${now} ${isUp ? "with" : "without"} it is ${makes}` })],
  [inZones, is],
  [periodsWithin(40), is],
];
/** Two that a sentence holds together. */
const TOGETHER: readonly (readonly [Read, Told])[] = [
  [asRest, (from, now, makes) => ({ was: `the rest beside ${from}`, now: `beside ${now} the rest is ${makes}` })],
  [asList, (from, _now, makes, stale) => (stale === 0 ? { was: "the number of what is named after it", now: `${makes} are named now` } : { was: `"${from}" by its number`, now: "that number is another now" })],
];
/** What the first of the two makes the second. */
const MADE: readonly (readonly [Read, Told])[] = [
  [inClock, (from, now, makes) => ({ was: `the time from ${from.replace(/ ?(?:–|—|-) ?/u, " to ")}`, now: `${now} is ${makes}` })],
  [inYears, (from, now, makes) => ({ was: `the years from ${from}`, now: `from ${now} it is ${makes}` })],
  [asPart, (from, now) => ({ was: `said of ${from}`, now: `it is not so of ${now}` })],
  [inGroups, is],
  [asShare, is],
];

/** What a sentence says twice and in one of the two alone anew, by its words before a save and after it. */
export const untwiceIn = (was: string, now: string): Untwice[] => [...partedIn([...BESIDE, ...TOGETHER], was, now), ...partedIn(MADE, was, now, true)];
/** The same of two forms side by side, in a text of any length. */
export const besideIn = (was: string, now: string): Untwice[] => partedIn(BESIDE, was, now);

export function partedIn(kinds: readonly (readonly [Read, Told])[], was: string, now: string, isMade = false): Untwice[] {
  return kinds.flatMap(([read, told]): Untwice[] => {
    const [olds, news] = [read(was), read(now)];
    if (olds.length !== news.length) return [];
    return olds.flatMap((old, k): Untwice[] => {
      const own = news[k];
      if (own === undefined || !old.agrees(null) || own.agrees(old)) return [];
      const changed = ([0, 1] as const).filter((s) => old.sides[s].text !== own.sides[s].text);
      if (changed.length !== 1) return [];
      const [by = 0] = changed;
      if (isMade && by === 1) {
        const [from, shows] = own.sides;
        return [{ at: shows.at, shows: shows.text, was: `"${old.sides[1].text}"`, now: told("", from.text, own.makes(0, old), 1, true).now, figures: [shows.text] }];
      }
      const stale = by === 0 ? 1 : 0;
      return [{ at: own.sides[stale].at, shows: own.sides[stale].text, ...told(old.sides[by].text, own.sides[by].text, own.makes(by, old), stale, (old.value ?? 1) > 1 === (stale === 1)), figures: [own.sides[stale].text, own.sides[by].text] }];
    });
  });
}
