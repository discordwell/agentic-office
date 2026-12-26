// What goes in step in a sentence, once a save changed one side alone: a limit named from below and from above, "up to
// 6 m £80, over 6 m £120", ranges that follow each other, "rows 1–6, rows 7–12", one who has a thing until a day and
// the next from that day on, "the day after" beside two dates, and parts beside their whole, "of the 40 boats, 25 are
// let and 15 are free". Certain, as the two went together before.
import { figuresIn } from "./figures.ts";
import { numberOf, partedIn, PARTS, type Read, type Side, type Told, type Twice, type Untwice } from "./said-twice.ts";
import { follows, momentsIn } from "./spans.ts";

const N = "[£$€]?\\d{1,3}(?:,\\d{3})+(?:\\.\\d+)?|[£$€]?\\d+(?:\\.\\d+)?";
const UNIT = "(?: ?(?:%|mm|cm|km|kg|ml|m|g|l|ha|kWh|°C|°F|years?|hours?|days?|weeks?|months?|tonnes?|miles?|people|boats?))?(?![\\p{L}\\d])";
const valueOf = (t: string): number => Number(t.replace(/[^\d.]/gu, ""));

const LOW = new RegExp(`(?<!\\p{L})(?:(?:under|below|up to|less than|younger than|shorter than|no more than|at most|until) (?:the age of )?(?<a>${N})${UNIT}|(?<b>${N})${UNIT} (?:and|or) (?:under|less|below|younger|shorter|fewer))(?!\\p{L})`, "giu");
const HIGH = new RegExp(`(?<!\\p{L})(?:(?:over|above|more than|older than|longer than|at least|from) (?:the age of )?(?<a>${N})${UNIT}|(?<b>${N})${UNIT} (?:and|or) (?:over|above|more|older|longer|upwards))(?!\\p{L})`, "giu");
const RANGE_END = /^ ?(?:–|—|-|to|until|and) ?[£$€]?\d/iu;
/** The limits a pattern finds, less one that begins a range. */
const limitsIn = (text: string, by: RegExp): (Side & { readonly n: number })[] =>
  [...text.matchAll(by)].flatMap((m) => (RANGE_END.test(text.slice(m.index + m[0].length)) || /\d ?$/u.test(text.slice(0, m.index)) ? [] : [{ text: m[0].trim(), at: m.index, n: valueOf(m.groups?.["a"] ?? m.groups?.["b"] ?? "") }]));
/** One limit, from below and from above. */
const inLimits: Read = (text) => {
  const [[low, ...lows], [high, ...highs]] = [limitsIn(text, LOW), limitsIn(text, HIGH)];
  if (low === undefined || high === undefined || lows.length > 0 || highs.length > 0) return [];
  const sides = low.at < high.at ? ([low, high] as const) : ([high, low] as const);
  return [{ sides, agrees: () => low.n === high.n, makes: () => "" }];
};
const limitTold: Told = (from, now) => ({ was: `the limit that "${from}" gave`, now: `that is "${now}" now` });

const RANGE = new RegExp(`(?<![\\p{L}\\d.,:/–—£$€-])(?<a>${N})(?: ?(?:–|—|-) ?| to )(?<b>${N})(?![\\d%]|[.,:/–—-]\\d)`, "gu");
/** Ranges past which a sentence is a list of numbers. */
const MOST = 8;
/** Two ranges of which the second goes on where the first ends. */
const inRanges: Read = (text) => {
  const all = [...text.matchAll(RANGE)].map((m) => ({ text: m[0], at: m.index, from: valueOf(m.groups?.["a"] ?? ""), to: valueOf(m.groups?.["b"] ?? "") }));
  return all.length > MOST ? [] : all.slice(1).flatMap((b, k): Twice[] => {
    const a = all[k];
    if (a === undefined) return [];
    const value = Math.round((b.from - a.to) * 100) / 100;
    const isRight = a.from < a.to && b.from < b.to && [0, 0.01, 0.1, 1].includes(value);
    return [{ sides: [a, b], value, agrees: (was) => (was === null ? isRight : value === was.value), makes: () => "" }];
  });
};
const rangeTold: Told = (from, now, _makes, stale) => ({ was: stale === 1 ? `the range that followed on "${from}"` : `the range that "${from}" followed on`, now: `that is "${now}" now` });

const UNTIL = /(?<!\p{L})(?:until|till|up to|ends? on|ending on|to) (?:the end of )?(?:\p{L}+day,? )?$/iu;
const SINCE = /(?<!\p{L})(?:from|as of|starting|starts? on|begins? on|beginning) (?:\p{L}+day,? )?$/iu;
/** One has it until a day, and the next from that day or the one after. */
const inTurns: Read = (text) => {
  const days = momentsIn(text);
  const [ends, starts] = [UNTIL, SINCE].map((by) => days.filter((d) => by.test(text.slice(0, d.at))));
  const [end, start] = [ends?.[0], starts?.[0]];
  if (end === undefined || start === undefined || ends?.length !== 1 || starts?.length !== 1 || days.length > 4) return [];
  const sides = end.at < start.at ? ([end, start] as const) : ([start, end] as const);
  return [{ sides, agrees: () => follows(end, start), makes: () => "" }];
};
const turnTold: Told = (from, now) => ({ was: `next to ${from}`, now: `that is ${now} now` });

const APART: readonly (readonly [words: string, days: number])[] = [
  ["the (?:day|evening|night|morning) (?:after|before)|the (?:next|following|previous) (?:day|morning|evening)|(?:a|one) day (?:later|earlier|after|before)", 1],
  ["(?:a|one) week (?:later|earlier|after|before)|the week (?:after|before)", 7],
  ["a fortnight (?:later|earlier|after|before)", 14],
];
/** Two dates and in words how far they are apart. */
const inDaysApart: Read = (text) => {
  const [a, b, ...more] = momentsIn(text);
  const found = APART.flatMap(([words, n]) => [...text.matchAll(new RegExp(`(?<!\\p{L})(?:${words})(?!\\p{L})`, "giu"))].map((m) => ({ n, m })));
  const [said] = found;
  if (a === undefined || b === undefined || more.length > 0 || said === undefined || found.length > 1) return [];
  const by = Math.abs(a.n - b.n);
  return [{ sides: [{ text: `${a.text} and ${b.text}`, at: a.at }, { text: said.m[0], at: said.m.index }], agrees: () => by === said.n, makes: () => `${by} ${by === 1 ? "day" : "days"} apart` }];
};
const apartTold: Told = (from, now, makes) => ({ was: from === "" ? "" : `said of ${from}`, now: `${now} are ${makes}` });

const ALL = /(?<!\p{L})(?:of|from) (?:all |the |our |its |their |these )+$/iu;
const IN_ALL = /^(?: \p{L}+){0,2},? (?:in all|altogether|in total|all told|together)(?!\p{L})/iu;
const TOTAL = /(?<!\p{L})(?:total of|in all|altogether|together|making|makes?) $/iu;
/** The least number that parts make by no chance. */
const LEAST = 6;
/** Two to four bare numbers beside the one that they make. */
const inParts: Read = (text) => {
  const all = figuresIn(text);
  if (text.includes(" | ") || all.length < 3 || all.length > 5 || all.some((f) => Number(f.n) === 0) || all.some((f) => f.unit !== null || /\D/u.test(f.n)) || momentsIn(text).length > 0) return [];
  const wholes = all.filter((f) => ALL.test(text.slice(0, f.at)) || IN_ALL.test(text.slice(f.at + f.text.length)) || TOTAL.test(text.slice(0, f.at)));
  const [whole] = wholes;
  if (whole === undefined || wholes.length > 1) return [];
  const parts = all.filter((f) => f !== whole);
  const sum = parts.reduce((n, f) => n + Number(f.n), 0);
  const [first] = parts;
  const words = parts.map((f) => f.text);
  return first === undefined || Number(whole.n) < LEAST ? [] : [{ sides: [{ text: `${words.slice(0, -1).join(", ")} and ${words.at(-1) ?? ""}`, at: first.at }, whole], agrees: () => sum === Number(whole.n), makes: () => String(sum) }];
};
const partsTold: Told = (from, now, makes) => ({ was: `${from} together`, now: `${now} make ${makes}` });

/** A part of a number of things in words, and how many that is: "a quarter of the 40 boats, 10". */
const inShares: Read = (text) => {
  const [a, b, ...more] = figuresIn(text);
  const found = PARTS.flatMap(([words, by]) => [...text.matchAll(new RegExp(`(?<!\\p{L})(?:${words}) (?:of )?(?:all |the |our |its |their )*(?=\\d)`, "giu"))].map((m) => ({ by, m })));
  const [part] = found;
  if (a === undefined || b === undefined || more.length > 0 || a.unit !== null || b.unit !== null || part === undefined || found.length > 1) return [];
  const whole = [a, b].find((f) => f.at === part.m.index + part.m[0].length);
  const own = whole === a ? b : a;
  if (whole === undefined) return [];
  const makes = Number(whole.n) * part.by;
  const words = part.m[0].trim();
  return Number(own.n) < 2 ? [] : [{ sides: [{ text: `${words} ${whole.text}`, at: part.m.index }, own], agrees: (from) => (from === null ? Math.abs(makes - Number(own.n)) < 1e-9 : Math.abs(makes - Number(own.n)) < 1), makes: () => String(Math.round(makes * 10) / 10) }];
};

const EACH = new RegExp(`(?<![\\d.,£$€])(?<k>\\d+|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve) (?:\\p{L}+ )?\\p{L}+s (?:of|at) (?<x>[£$€](?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d+)?)(?![\\d%])`, "gu");
/** So many of one amount, and what they make: "four parts of £30, £120 in all". */
const inAmounts: Read = (text) => {
  const [m, ...others] = [...text.matchAll(EACH)].filter((x) => (Number(x.groups?.["k"]) || (numberOf(x.groups?.["k"] ?? "") ?? 0)) > 1);
  const amounts = figuresIn(text).filter((f) => f.unit !== null);
  if (m === undefined || others.length > 0 || amounts.length !== 2) return [];
  const k = Number(m.groups?.["k"]) || (numberOf(m.groups?.["k"] ?? "") ?? 0);
  const end = m.index + m[0].length;
  const [each, total] = [amounts.find((f) => f.at < end && f.at > m.index), amounts.find((f) => f.at >= end || f.at < m.index)];
  if (each === undefined || total === undefined || each.unit !== total.unit) return [];
  const by = Math.round(k * Number(each.n) * 100) / 100;
  return [{ sides: [{ text: m[0], at: m.index }, total], agrees: () => by === Number(total.n), makes: () => `${/^[£$€]/u.exec(total.text)?.[0] ?? ""}${String(by).replace(/\B(?=(?:\d{3})+(?!\d))(?<!\.\d*)/gu, ",")}` }];
};

const DAYS = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"];
const DAY = "(?:mon|tues|wednes|thurs|fri|satur|sun)days?|mon|tues?|weds?|thu(?:rs)?|fri|sat|sun";
const WEEKDAYS = new RegExp(`(?<!\\p{L})(?<a>${DAY})(?: ?(?:–|—|-) ?| to | through )(?<b>${DAY})(?!\\p{L})`, "giu");
const SO_MANY = /(?<![\d.,\p{L}])(?<n>\d|two|three|four|five|six|seven) days(?!\p{L})(?! (?:before|after|later|earlier|ago|notice|of (?:leave|holiday)))/giu;
/** "Monday to Friday" beside "five days a week". */
const inWeekdays: Read = (text) => {
  const [[span, ...spans], [many, ...others]] = [[...text.matchAll(WEEKDAYS)], [...text.matchAll(SO_MANY)]];
  if (span === undefined || many === undefined || spans.length > 0 || others.length > 0) return [];
  const [a, b] = [span.groups?.["a"], span.groups?.["b"]].map((d) => DAYS.indexOf((d ?? "").slice(0, 3).toLowerCase()));
  const by = (((b ?? 0) - (a ?? 0) + 7) % 7) + 1;
  const n = Number(many.groups?.["n"]) || (numberOf(many.groups?.["n"] ?? "") ?? 0);
  return [{ sides: [{ text: span[0], at: span.index }, { text: many[0], at: many.index }], agrees: () => by === n, makes: () => `${by} days` }];
};

const TIME = /(?<![\d.,:£$€])(\d{1,2})(?:[.:](\d\d))? ?(am|pm|a\.m\.|p\.m\.)|(?<![\d.,:£$€])(\d{1,2})[.:](\d\d)(?![\d%]|[.:]\d)/giu;
const LATER = /(?<!\p{L})(?:(?<h>half an hour)|(?<o>an hour|one hour)|(?<n>\d+|ten|fifteen|twenty|thirty) minutes|(?<q>a quarter of an hour)) (?:before|after|earlier|later)(?!\p{L})/giu;
/** Two times of the clock and in words how far they are apart: "at 7 pm, half an hour before the start at 7.30 pm". */
const inTimesApart: Read = (text) => {
  const [times, [said, ...more]] = [[...text.matchAll(TIME)], [...text.matchAll(LATER)]];
  const [a, b] = times.map((m) => {
    const [h, min, half] = m[3] === undefined ? [m[4], m[5], undefined] : [m[1], m[2], m[3]];
    return { text: m[0], at: m.index, n: (half === undefined ? Number(h) : (Number(h) % 12) + (/^p/iu.test(half) ? 12 : 0)) * 60 + Number(min ?? 0) };
  });
  if (a === undefined || b === undefined || times.length !== 2 || said === undefined || more.length > 0) return [];
  const { h, o, n, q } = said.groups ?? {};
  const long = h !== undefined ? 30 : o !== undefined ? 60 : q !== undefined ? 15 : Number(n) || (numberOf(n ?? "") ?? 0);
  const by = Math.abs(a.n - b.n);
  return [{ sides: [{ text: `${a.text} and ${b.text}`, at: a.at }, { text: said[0], at: said.index }], agrees: () => by === long, makes: () => `${by} minutes apart` }];
};

const NAME = "(?:the |our |a )?[\\p{L}’'-]+(?: [\\p{L}’'-]+){0,2}";
const BOTH = new RegExp(`(?<!\\p{L})both (?<list>${NAME}(?:, ${NAME})*,? and (?:the |our |a )?[\\p{L}’'-]+)`, "iu");
/** "Both" and the names after it. */
const inBoth: Read = (text) => {
  const m = BOTH.exec(text);
  const list = m?.groups?.["list"] ?? "";
  if (m === null) return [];
  const n = list.split(/, (?:and )?| and /u).length;
  return [{ sides: [{ text: list, at: m.index + 5 }, { text: m[0].slice(0, 4), at: m.index }], agrees: () => n === 2, makes: () => String(n) }];
};
const bothTold: Told = (_from, _now, makes) => ({ was: "said of two", now: `${makes} are named after it now` });

const lower = (words: string): string => (DAYS.includes(words.slice(0, 3).toLowerCase()) ? words : words.slice(0, 1).toLowerCase() + words.slice(1));
const is: Told = (from, now, makes) => ({ was: lower(from), now: `${lower(now)} is ${makes}` });
/** Two that go in step, and what the first of the two makes the second. */
const STEPS: readonly (readonly [Read, Told])[] = [[inLimits, limitTold], [inRanges, rangeTold], [inTurns, turnTold]];
const MAKES: readonly (readonly [Read, Told])[] = [[inDaysApart, apartTold], [inParts, partsTold], [inShares, is], [inAmounts, is], [inWeekdays, is], [inTimesApart, apartTold], [inBoth, bothTold]];

/** What went in step in a sentence before a save and does not after it. */
export const outOfStep = (was: string, now: string): Untwice[] => [...partedIn(STEPS, was, now), ...partedIn(MAKES, was, now, true)];
