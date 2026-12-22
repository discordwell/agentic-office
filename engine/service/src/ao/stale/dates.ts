// The dates a text gives, whatever their form, and a date written in another's form: 14 May 2027, May 14th, the 14th
// of May, 14.05.2027, 14/05/2027 and 2027-05-14 are one day, and 28/05/2027 is the 28th written as 14/05/2027 is.
// Months are read by the names of each language ao tells a text's language by; digits with slashes, day first and month
// first, until one of the two is no month.
import { dateNames, LANGUAGES } from "../../core/index.ts";

/** A day, or a month where `d` is null; `y` is null where the words leave the year out. */
export interface Day {
  readonly y: number | null;
  readonly m: number;
  readonly d: number | null;
}

/** A date a text gives: its words, where they start, and the days they can mean (two for 04/05/2027). */
export interface DateIn {
  readonly k: "date";
  readonly text: string;
  readonly at: number;
  readonly days: readonly Day[];
}

interface Month {
  readonly m: number;
  readonly tag: (typeof LANGUAGES)[number];
  readonly short: boolean;
}
const bare = (name: string): string => name.toLowerCase().replace(/\.$/u, "");
const escaped = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");

/** Each language's names of the months, in LANGUAGES' order. */
const NAMES = LANGUAGES.map((tag) => ({ tag, names: dateNames(tag) }));
const each = (list: readonly string[], tag: Month["tag"], short: boolean): [string, Month][] =>
  list.map((n, k) => [bare(n), { m: k + 1, tag, short }]);
/** Every name of a month, lower case, with the first language that has it: whole names before short ones, as in Mai. */
const MONTHS: ReadonlyMap<string, Month> = new Map(
  [
    ...NAMES.flatMap(({ tag, names }) => each(names.short, tag, true)),
    ["sept", { m: 9, tag: "en", short: true }] as [string, Month],
    ...NAMES.flatMap(({ tag, names }) => each(names.months, tag, false)),
  ].sort((a, b) => Number(b[1].short) - Number(a[1].short) || LANGUAGES.indexOf(b[1].tag) - LANGUAGES.indexOf(a[1].tag)),
);

/** The names of the months and the days of the week, lower case, in each language. */
export const DAY_NAMES: ReadonlySet<string> = new Set([
  ...MONTHS.keys(),
  ...NAMES.flatMap(({ names }) => [...names.days, ...names.shortDays].map(bare)),
]);

const S = "[ \\u00a0]";
const MONTH = [...MONTHS.keys()]
  .sort((a, b) => b.length - a.length)
  .map(escaped)
  .join("|");
const DAY = "(?:0?[1-9]|[12]\\d|3[01])";
const NTH = "(?:st|nd|rd|th|er|º|ª|\\.)?";
const OF = `(?:${S}(?:of|de|di|del))?${S}`;
const START = "(?<![\\p{L}\\p{N}]|\\p{N}[./-])";
/** What stands before a number that has dots as a date has them. */
const VERSION = "(?<!(?:version|vers\\.|ver\\.|v\\.|rev\\.|release|build) ?)";
const END = "(?![\\p{L}\\p{N}]|[./-]\\p{N})";
const DATE = new RegExp(
  [
    `${START}(?<d1>${DAY})${NTH}${OF}(?<m1>${MONTH})(?!\\p{L})\\.?(?:,?${OF}(?<y1>\\d{4})(?!\\p{N}))?`,
    `${START}(?<m2>${MONTH})\\.?${S}(?:(?<d2>${DAY})(?:st|nd|rd|th)?(?!\\p{N})(?:,?${S}(?<y2>\\d{4})(?!\\p{N}))?|(?<y3>\\d{4})(?!\\p{N}))`,
    `${START}(?<y4>\\d{4})-(?<m4>\\d{2})-(?<d4>\\d{2})${END}`,
    `${START}${VERSION}(?<a>\\d{1,2})(?<sep>[./-])(?<b>\\d{1,2})\\k<sep>(?<y5>\\d{4}|\\d{2})${END}`,
  ].join("|"),
  "giu",
);

const real = ({ y, m, d }: Day): boolean =>
  m >= 1 &&
  m <= 12 &&
  (y === null || (y >= 1000 && y < 3000)) &&
  (d === null || (d >= 1 && d <= new Date(Date.UTC(y ?? 2000, m, 0)).getUTCDate()));

function daysOf(g: Readonly<Record<string, string | undefined>>): Day[] {
  const num = (s: string | undefined): number | null => (s === undefined ? null : Number(s));
  const month = (s: string): number => MONTHS.get(bare(s))?.m ?? 0;
  if (g["m1"] !== undefined) return [{ y: num(g["y1"]), m: month(g["m1"]), d: num(g["d1"]) }];
  if (g["m2"] !== undefined)
    return [{ y: num(g["y2"] ?? g["y3"]), m: month(g["m2"]), d: num(g["d2"]) }];
  if (g["y4"] !== undefined) return [{ y: Number(g["y4"]), m: Number(g["m4"]), d: Number(g["d4"]) }];
  const [p, q, y] = [Number(g["a"]), Number(g["b"]), Number(g["y5"])];
  const full = (g["y5"] ?? "").length === 2 ? 2000 + y : y;
  const ways = [{ y: full, m: q, d: p }];
  return g["sep"] === "." || p === q ? ways : [...ways, { y: full, m: p, d: q }];
}

/** A month's name that is a word of its own where it has no capital: "may 5", "a march 12 km long". */
const isWord = (name: string | undefined): boolean => name === "may" || name === "march" || name === "mar";
/** A short name that is an English word where no year follows: "7 out of 12", "3 set lunches". */
const mayBeWord = (name: string | undefined): boolean => name === "out" || name === "set" || name === "ago";

const PARTED = /\d[./-]\d{1,2}[./-]\d/u;
/** Whether the text can hold a date at all, told without reading it for one: digits parted twice, or a month's name by a digit. */
const canDate = (text: string): boolean =>
  /\d/u.test(text) && (PARTED.test(text) || (text.toLowerCase().match(/\p{L}{3,}/gu) ?? []).some((w) => MONTHS.has(w)));

/** Each date in the text, in its order. */
export function datesIn(text: string): DateIn[] {
  if (!canDate(text)) return [];
  return [...text.matchAll(DATE)].flatMap((m): DateIn[] => {
    const g = m.groups ?? {};
    if (isWord(g["m1"]) || isWord(g["m2"]) || (mayBeWord(g["m1"]) && g["y1"] === undefined)) return [];
    const days = daysOf(g).filter(real);
    return days.length === 0 ? [] : [{ k: "date", text: unstopped(m[0], g["m1"]), at: m.index, days }];
  });
}

/** The date less a sentence's full stop after a whole month's name, which is no short name's. */
const unstopped = (text: string, month: string | undefined): string =>
  text.endsWith(".") && month !== undefined && MONTHS.get(bare(month))?.short === false
    ? text.slice(0, -1)
    : text;

const agree = (a: Day, b: Day): boolean =>
  a.m === b.m && a.d === b.d && (a.y === null || b.y === null || a.y === b.y);
/** Whether two dates can be the same day, or the same month where neither names a day; a year left out agrees. */
export const sameDate = (a: DateIn, b: DateIn): boolean =>
  a.days.some((x) => b.days.some((y) => agree(x, y)));

const nth = (d: number): string =>
  d % 10 === 1 && d !== 11 ? "st" : d % 10 === 2 && d !== 12 ? "nd" : d % 10 === 3 && d !== 13 ? "rd" : "th";
const like = (n: number, ...digits: readonly string[]): string =>
  String(n).padStart(digits.some((d) => d.startsWith("0")) ? 2 : 1, "0");

/** A month's name in the length and case of the name `was`, in its language: the one of the new date's words where both are its. */
function monthLike(m: number, was: string, to: string): string {
  const of = MONTHS.get(bare(was));
  const key = of?.short === true ? "short" : "months";
  const has = (n: (typeof NAMES)[number], word: string): boolean => n.names[key].some((x) => bare(x) === word);
  const said = new Set((to.match(/\p{L}+/gu) ?? []).map(bare));
  const both = NAMES.find((n) => has(n, bare(was)) && [...said].some((w) => n.names.months.concat(n.names.short).some((x) => bare(x) === w)));
  const names = (both ?? NAMES.find((n) => n.tag === of?.tag))?.names;
  const name = names?.[key][m - 1] ?? was;
  const cased =
    was === was.toUpperCase()
      ? name.toUpperCase()
      : was[0] === was[0]?.toUpperCase()
        ? `${name[0]?.toUpperCase() ?? ""}${name.slice(1)}`
        : name;
  return was.endsWith(".") ? cased : cased.replace(/\.$/u, "");
}

/** The day `to` in the form of the date `form`, "28/05/2027" as "14/05/2027"; null where the form gives less than it changes. */
export function dateLike(to: DateIn, form: DateIn, was: DateIn): string | null {
  const [day, old] = [to.days[0], was.days[0]];
  if (day === undefined || old === undefined || (day.d === null) !== (old.d === null)) return null;
  const read = new RegExp(DATE.source, "diu").exec(form.text);
  const [g, spans] = [read?.groups ?? {}, read?.indices?.groups ?? {}];
  const year = day.y ?? old.y;
  if (g["y4"] !== undefined)
    return `${year ?? g["y4"]}-${String(day.m).padStart(2, "0")}-${String(day.d ?? 1).padStart(2, "0")}`;
  if (g["a"] !== undefined) {
    // Digits read two ways are written the way the old day was read in them.
    const dayFirst = Number(g["b"]) === old.m && Number(g["a"]) === old.d;
    const [a, b] = dayFirst ? [day.d ?? 1, day.m] : [day.m, day.d ?? 1];
    const y = String(year ?? g["y5"]).slice(-(g["y5"] ?? "").length);
    const written = [g["a"], g["b"] ?? ""];
    return `${like(a, ...written)}${g["sep"]}${like(b, ...written)}${g["sep"]}${y}`;
  }
  const [d, m, y] = [["d1", "d2"], ["m1", "m2"], ["y1", "y2", "y3"]].map((names) => names.find((n) => g[n] !== undefined));
  if (m === undefined || (y === undefined && day.y !== null && old.y !== null && day.y !== old.y)) return null;
  const parts = [
    ...(d === undefined || day.d === null ? [] : [{ of: d, now: like(day.d, g[d] ?? "") }]),
    { of: m, now: monthLike(day.m, g[m] ?? "", to.text) },
    ...(y === undefined || year === null ? [] : [{ of: y, now: String(year) }]),
  ].map((x) => ({ ...x, span: spans[x.of] ?? ([0, 0] as const) }));
  const said = parts
    .sort((a, b) => b.span[0] - a.span[0])
    .reduce((t, x) => `${t.slice(0, x.span[0])}${x.now}${t.slice(x.span[1])}`, form.text);
  return day.d === null ? said : said.replace(/(?<=\d)(?:st|nd|rd|th)(?!\p{L})/u, nth(day.d));
}
