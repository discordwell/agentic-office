// The figures a text gives, whatever their form: £1,250.00, £1,250 and 1.250 £ are one amount, 14 375,20 € and
// 14.375,20 € another. A figure's unit is its currency or %, and of £1.5m the million pounds; the words after it say
// what it counts, as the three "points" of 48 points. Dates, times, years, references and phone numbers are no figures here.
import { SMALL_WORDS } from "../../core/index.ts";
import { datesIn } from "./dates.ts";

export interface FigureIn {
  readonly k: "figure";
  readonly text: string;
  readonly at: number;
  /** Its digits with a full stop for its decimals, none that only pad: "1250", "14375.2". */
  readonly n: string;
  readonly unit: string | null;
  /** The words after it up to the next mark, three at most, as stems. */
  readonly of: readonly string[];
  /** Of how many it is, "63" of "48 of 63"; null where the words give none. */
  readonly over: string | null;
}

const S = "[ \\u00a0\\u202f\\u2009]";
const CURRENCY: readonly (readonly [string, RegExp])[] = [
  ["GBP", /^(?:£|GBP)$/u],
  ["EUR", /^(?:€|EUR|Euro)$/iu],
  ["USD", /^(?:\$|US\$|USD)$/u],
  ["CHF", /^(?:CHF|Fr\.)$/u],
  ["kr", /^(?:kr\.?|SEK|NOK|DKK)$/iu],
  ["PLN", /^(?:zł|PLN)$/u],
  ["%", /^(?:%|percent|per cent|Prozent|procent|prosent|pour cent|por ciento|por cento|per cento)$/iu],
];
const BEFORE = `(?:US\\$|[£$€¥]|(?:GBP|EUR|USD|CHF|SEK|NOK|DKK|PLN|kr\\.?)(?=${S}))`;
const AFTER = `(?:[£$€¥%]|(?:GBP|EUR|Euro|USD|CHF|SEK|NOK|DKK|PLN|kr|zł|percent|per cent|Prozent|procent|prosent|pour cent|por ciento|por cento|per cento)(?!\\p{L}))`;
const NUMBER = `(?:\\d{1,3}(?<sep>[.,'’]|${S})\\d{3}(?:\\k<sep>\\d{3})*(?:[.,]\\d{1,2})?|\\d+(?:[.,]\\d+)?)`;
const FIGURE = new RegExp(
  `(?<![\\p{L}\\p{N}]|[\\p{L}\\p{N}][-./:,_#]|[-–−/#])(?<pre>${BEFORE}${S}?)?(?<n>${NUMBER})(?<post>${S}?${AFTER})?(?!\\p{L}|\\p{N}|[-/:_]\\p{N}|[.,]\\p{N})`,
  "gu",
);
const BIG = `(?<big>k|mn?|bn|thousand|millions?|billions?|mio\\.?|mln|mrd\\.?)`;
const COINS = `(?:US\\$|[£$€¥]|(?:GBP|EUR|Euro|USD|CHF|SEK|NOK|DKK|PLN|kr|zł)(?!\\p{L}))`;
/** Money in thousands or millions: "£1.5m", "$40k", "€ 2 million", and "1,5 Mio. €". */
const SHORTS = [
  new RegExp(`(?<![\\p{L}\\p{N}]|[\\p{L}\\p{N}][-./:,_#]|[-–−/#])(?<coin>${COINS})${S}?(?<n>${NUMBER})${S}?${BIG}(?![\\p{L}\\p{N}]|[-/_]\\p{N})`, "giu"),
  new RegExp(`(?<![\\p{L}\\p{N}]|[\\p{L}\\p{N}][-./:,_#]|[-–−/#])(?<n>${NUMBER})${S}?${BIG}${S}?(?<coin>${COINS})(?![\\p{L}\\p{N}])`, "giu"),
];
const BIGS: readonly (readonly [RegExp, string, number])[] = [
  [/^(?:k|thousand)$/iu, "k", 1e3],
  [/^(?:mn?|mio\.?|mln|millions?)$/iu, "m", 1e6],
  [/^(?:bn|mrd\.?|billions?)$/iu, "bn", 1e9],
];
/** Words that name no figure: an e-mail or web address, a reference with a digit in it, a phone number, a time. */
const NO_FIGURE = new RegExp(
  [
    "\\S+@\\S+|https?:\\S+|www\\.\\S+",
    `(?<![\\p{L}\\p{N}])\\+?\\(?0\\d*\\)?(?:${S}|[-/])\\d[\\d ()\\u00a0/-]{3,}\\d`,
    "(?<!\\p{N})\\d{1,2}[:.]\\d{2}(?= ?(?:[ap]\\.?m|Uhr|uur)\\b)|(?<=(?<!\\p{L})(?:at|um|kl\\.?) )\\d{1,2}\\.[0-5]\\d(?![\\p{N}%])|\\d{1,2}:\\d{2}|\\d{1,2} ?[ap]\\.?m\\b",
    "(?<![\\p{L}\\p{N}])(?=[\\p{L}\\p{N}/_-]*\\p{L})[\\p{L}\\p{N}]+(?:[/_-][\\p{L}\\p{N}]+)*[/_-]\\d[\\p{L}\\p{N}/_-]*",
  ].join("|"),
  "gu",
);

const blank = (text: string, at: number, length: number): string =>
  `${text.slice(0, at)}${"\u0000".repeat(length)}${text.slice(at + length)}`;

/** The number's digits, told from its separators: three digits after the only kind of mark are thousands. */
export function digitsOf(written: string): string {
  const tight = written.replace(new RegExp(`${S}|['’]`, "gu"), "");
  const marks = tight.match(/[.,]/gu) ?? [];
  const last = Math.max(tight.lastIndexOf("."), tight.lastIndexOf(","));
  const alone = new Set(marks).size === 1;
  const whole = last < 0 || (alone && !tight.startsWith("0") && tight.length - last === 4) || (alone && marks.length > 1);
  if (whole) return tight.replace(/[.,]/gu, "");
  const [a, b] = [tight.slice(0, last).replace(/[.,]/gu, ""), tight.slice(last + 1).replace(/0+$/u, "")];
  return b === "" ? a : `${a}.${b}`;
}

const unitOf = (words: string | undefined): string | null => {
  const w = (words ?? "").replace(new RegExp(S, "gu"), " ").trim();
  return w === "" ? null : (CURRENCY.find(([, is]) => is.test(w))?.[0] ?? w);
};

/** Words so common that two places with them need not speak of one thing. */
const COMMON = new Set("about after also amount before both date each every from have more number only other over page price their them then there these they this those time total until were when which while will with your".split(" "));
/** Whether a word says what a text is about: three letters or more, and no small or common word. */
export const tells = (word: string): boolean =>
  word.length > 2 && !SMALL_WORDS.has(word.toLowerCase()) && !COMMON.has(word.toLowerCase());

/** A word cut to what its forms share: "repairs", "repaired" and "repair" are "repai". */
export const stem = (word: string): string => word.toLowerCase().slice(0, 5);

function wordsAfter(text: string): string[] {
  const run = /^(?:[ \u00a0-]+\p{L}[\p{L}’']*){1,3}/u.exec(text)?.[0] ?? "";
  return (run.match(/\p{L}[\p{L}’']*/gu) ?? []).filter(tells).map(stem);
}

const OVER = new RegExp(`^ (?:(?:out )?of|von|sur|de|av|af|van de|van|z|su) (?:the |los |las |les |den |di )?(${NUMBER})(?![\\p{L}\\p{N}%]|[.,/:-]\\p{N})`, "u");
const isYear = (n: string, unit: string | null): boolean => unit === null && /^(?:1[89]|20)\d\d$/u.test(n);

/** The sums of a text in thousands or millions; "1.234" of them is no thousand. */
function shortsIn(text: string, left: string): FigureIn[] {
  return SHORTS.flatMap((is) => [...left.matchAll(is)]).flatMap((m): FigureIn[] => {
    const { coin, n: written = "", big = "" } = m.groups ?? {};
    const [, short] = BIGS.find(([of]) => of.test(big)) ?? [];
    const n = /^\d{1,3}\.\d{3}$/u.test(written) ? written.replace(/0+$/u, "").replace(/\.$/u, "") : digitsOf(written);
    return short === undefined ? [] : [{ k: "figure", text: m[0], at: m.index, n, unit: `${unitOf(coin) ?? ""} ${short}`, of: wordsAfter(text.slice(m.index + m[0].length)), over: null }];
  });
}
/** What a figure comes to in its currency alone: £1.5m is 1,500,000 pounds. */
export function worthOf({ n, unit }: FigureIn): { readonly n: number; readonly unit: string | null } {
  const [, , by] = BIGS.find(([, short]) => unit?.endsWith(` ${short}`) === true) ?? [];
  return by === undefined ? { n: Number(n), unit } : { n: Math.round(Number(n) * by), unit: unit?.replace(/ \w+$/u, "") ?? null };
}
/** Whether a figure is money in thousands or millions, rounded as a rule. */
export const isShort = ({ unit }: Pick<FigureIn, "unit">): boolean => unit?.includes(" ") === true;

/** The figures of texts as short as a cell's, which several looks ask for, and how many of them are kept. */
const read = new Map<string, readonly FigureIn[]>();
const [CELL, KEPT] = [60, 100_000];
/** The last few longer ones: each rule in its turn reads the same passage. */
const passages = new Map<string, readonly FigureIn[]>();
const LAST = 8;
/** Each figure in the text, in its order. */
export function figuresIn(text: string): FigureIn[] {
  if (!/\d/u.test(text)) return [];
  const known = read.get(text) ?? passages.get(text);
  if (known !== undefined) return [...known];
  const all = figuresOf(text);
  if (text.length <= CELL) {
    if (read.size >= KEPT) read.clear();
    read.set(text, all);
  } else {
    passages.set(text, all);
    if (passages.size > LAST) for (const [oldest] of passages) { passages.delete(oldest); break; }
  }
  return [...all];
}
function figuresOf(text: string): FigureIn[] {
  let left = datesIn(text).reduce((t, d) => blank(t, d.at, d.text.length), text);
  for (const m of left.matchAll(NO_FIGURE)) left = blank(left, m.index, m[0].length);
  const shorts = shortsIn(text, left);
  for (const s of shorts) left = blank(left, s.at, s.text.length);
  const plain = [...left.matchAll(FIGURE)].flatMap((m): FigureIn[] => {
    const g = m.groups ?? {};
    const written = g["n"] ?? "";
    const [n, unit] = [digitsOf(written), unitOf(g["pre"] ?? g["post"])];
    const year = isYear(n, unit) && !/[.,\s]/u.test(written);
    const rest = text.slice(m.index + m[0].length);
    const whole = unit === null ? OVER.exec(rest) : null;
    const over = whole === null ? null : digitsOf(whole[1] ?? "");
    return year
      ? []
      : [{ k: "figure", text: m[0], at: m.index, n, unit, of: wordsAfter(rest.slice(whole?.[0].length ?? 0)), over }];
  });
  return shorts.length === 0 ? plain : [...plain, ...shorts].toSorted((a, b) => a.at - b.at);
}

/** How many decimals a figure is written with: two for "£41.00", as many as `n` has at least. */
export const decimalsOf = ({ n, text }: FigureIn): number => Math.max(n.split(".")[1]?.length ?? 0, /[.,](\d{1,2})(?!\d)/u.exec(text)?.[1]?.length ?? 0);

/**
 * Half the last place of money in thousands or millions, which is rounded as a rule, by the finest of those beside it:
 * £5m next to £4.5m is £5.0m. None of any other figure, which is meant to the cent.
 */
export const halfOf = (f: FigureIn, beside: readonly FigureIn[] = []): number =>
  isShort(f) ? 0.5 * 10 ** -Math.max(...[f, ...beside].filter((x) => x.unit === f.unit).map(decimalsOf)) : 0;
/** By how much what these figures make may miss by the rounding of those in thousands or millions. */
export const missOf = (made: (all: readonly FigureIn[]) => number, all: readonly FigureIn[]): number =>
  all.reduce((n, f, k) => (isShort(f) ? n + Math.abs(made(all.with(k, { ...f, n: String(Number(f.n) + halfOf(f, all)) })) - made(all)) : n), 0);

const digits = (n: string): number => n.replace(".", "").replace(/^0+|0+$/gu, "").length;
/** Whether a figure is so many digits long that another thing hardly has the same by chance. */
export const telling = (f: FigureIn): boolean =>
  (f.over !== null && digits(f.n) + digits(f.over) >= 3) ||
  digits(f.n) >= 3 || (f.unit !== null && f.unit !== "%" && digits(f.n) >= 2 && worthOf(f).n >= 1000);

/** Whether two figures are the same amount of the same thing, as far as their words say. */
export const sameFigure = (a: FigureIn, b: FigureIn): boolean =>
  a.n === b.n &&
  (a.unit === b.unit || a.unit === null || b.unit === null) &&
  (a.unit === "%") === (b.unit === "%") &&
  (a.over === b.over || a.over === null || b.over === null) &&
  ((telling(a) && telling(b) && a.over === b.over) || a.of.some((w) => b.of.includes(w)));

/** "1,234"; the mark of "0.061" is its point. */
const SEPARATED = /(?<!\d)[1-9]\d{0,2}([.,'’ \u00a0\u202f\u2009])\d{3}(?!\d)/u;

/**
 * The digits `n` written as the figure `like` is: its separators, its decimals and the currency about it. `sep`: what
 * parts the thousands where `like` is too small to show it.
 */
export function digitsLike(n: string, like: string, sep = ""): string {
  const shown = /\d[\d.,'’ \u00a0\u202f\u2009]*\d|\d/u.exec(like)?.[0] ?? like;
  const decimals = /[.,](\d{1,2})$/u.exec(shown)?.[1]?.length ?? 0;
  // "20.21034" and "0.061" show their own point, whatever parts the thousands elsewhere.
  const point = /^(?:\d+(?=[.,]\d{4})|0)([.,])\d{3,}$/u.exec(shown)?.[1];
  const parts = SEPARATED.exec(shown)?.[1] ?? (/^\d{4,}/u.test(shown) ? "" : sep);
  const by = parts === point ? "" : parts;
  const [a = "", b = ""] = n.split(".");
  const whole = a.replace(/\B(?=(?:\d{3})+$)/gu, by);
  const mark = point ?? (decimals > 0 ? shown.at(-decimals - 1) : by === "." ? "," : ".");
  const rest = decimals > 0 ? b.padEnd(decimals, "0") : b;
  return like.replace(shown, rest === "" ? whole : `${whole}${mark ?? "."}${rest}`);
}

/** What the file parts its thousands with, "" where it shows none; read once it is asked for. */
export function thousandsIn(places: readonly { readonly text: string }[]): () => string {
  let mark: string | null = null;
  return () => {
    for (let i = 0; mark === null && i < places.length; i++)
      mark = figuresIn(places[i]?.text ?? "").flatMap((f) => SEPARATED.exec(f.text)?.[1] ?? [])[0] ?? null;
    mark ??= "";
    return mark;
  };
}

/** The figure `to` as the words of `form` write theirs. */
export const figureLike = (to: FigureIn, form: FigureIn): string =>
  digitsLike(to.n, form.text, SEPARATED.exec(to.text)?.[1]);
