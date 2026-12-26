// The sums a text prints with their results, as parts: "0.8 ÷ 1,000 = 0.008", "£12 × 3 nights = £36", "20% of £4,000 is
// £800". Read only where the words can mean nothing else: a dash with no blanks about it is a range, a stroke with none
// a fraction or a code. A figure has every value its form can have: 1.000 is a thousand or one, 102 may be 10².

/** A figure of a sum: each value it can have, with the size of its last place. */
export interface Term {
  readonly ways: readonly { readonly v: number; readonly place: number }[];
  /** Its digits as printed, its currency or %, and the words after it. */
  readonly digits: string;
  readonly money: string;
  readonly percent: boolean;
  readonly unit: string;
  /** What its word multiplies it by: a million for "£1.2m". */
  readonly scale: number;
}
export type Part = "(" | ")" | "+" | "−" | "×" | "÷" | Term;

export interface SumIn {
  /** Where it starts in the text. */
  readonly at: number;
  /** Its words before the "=", and its result as printed. */
  readonly sum: string;
  readonly result: string;
  readonly parts: readonly Part[];
  readonly shows: Term;
  /** What stands before it and after it. */
  readonly before: string;
  readonly after: string;
  /** "A 10% margin on £400 is £40": the result may be the share, or the figure with it or less it. */
  readonly on: boolean;
}

const S = "[ \\u00a0\\u202f\\u2009]";
const MONEY = "(?:US\\$|[£$€¥]|(?:GBP|EUR|USD|CHF|SEK|NOK|DKK|PLN|kr|zł)(?!\\p{L}))";
const DIGITS = `(?:\\d{1,3}(?:[,.'’′]\\d{3})+(?:[.,]\\d+)?|\\d{1,3}(?:${S}\\d{3})+(?:[.,]\\d+)?|\\d+(?:[.,]\\d+)?)(?!\\p{N})`;
/** Small words that are no unit. */
const JOINS = "(?:x|at|times|plus|minus|and|or|to|is|are|of|und|oder|bis|et|ou|à|y|o|a|e|en|och|og|i|von|de|di|van|av|af|z|ist|sind|est|es|è|är|er)(?!\\p{L})";
const UNIT = `${S}?(?!${JOINS})\\p{L}[\\p{L}²³]*(?:/\\p{L}[\\p{L}²³]*)?`;
const FIGURE = `(?:${MONEY}${S}?)?${DIGITS}(?:${S}?(?:%|${MONEY}))?`;
const TERM = `${FIGURE}(?:${UNIT}){0,2}`;
const SIGN = `(?:${S}*[×÷*+−]${S}*|${S}+[-–/·@]${S}+|(?<=\\d)/(?=\\d)|${S}?[xX]${S}?(?=[\\d£$€])|${S}+(?:at|times|plus|minus)${S}+)`;
const REST = "(?:r|rem|remainder|rest|reste|resto)(?!\\p{L})";
/** No sum goes on from its result, nor is the result part of a longer figure, a time or a division with a rest. */
const END = `(?![\\p{N}²³^]|[.,:/]\\p{N}|${S}*[×÷*+^]|${S}*[-−–/xX·]${S}*\\p{N}|${S}\\p{N}|${S}?${REST})`;
const RESULT = `(?<result>[-−]?${FIGURE})${END}`;
const TERMS = `(?<sum>\\(*${TERM}\\)*(?:${SIGN}\\(*${TERM}\\)*)+)`;
const SUM = new RegExp(`${TERMS}${S}*=${S}*${RESULT}`, "gu");
/** The same with no result after it, nor one led up to. */
const ALONE = new RegExp(`${TERMS}(?!${S}*(?:[=≈~≅→×÷*+^:]|[-−–/]))`, "gu");
const SHARE = new RegExp(
  `(?<sum>(?<share>${DIGITS}${S}?%)${S}(?:of|von|de|di|van|av|af|z)${S}(?:the${S})?(?<of>${TERM}))${S}*(?:=|(?:is|are|ist|sind|est|es|è|är|er)(?!\\p{L}))${S}*${RESULT}`,
  "gu",
);

/** "A 10% margin on the £77,100 total is £7,710". */
const SHARE_ON = new RegExp(
  `(?<sum>(?<share>${DIGITS}${S}?%)(?:${S}\\p{L}+){1,2}${S}(?:on|auf|sur|sobre|su|på|op|na)${S}(?:the${S})?(?<of>${TERM}))${S}*(?:=|(?:is|are|equals|comes to|amounts to|would be|ist|sind|est|es|è|är|er)(?!\\p{L}))${S}*${RESULT}`,
  "gu",
);

const SCALES: readonly (readonly [RegExp, number])[] = [
  [/^(?:k|thousand|tausend|tsd|mille|mil)$/iu, 1e3],
  [/^(?:mn?|mio|mill|millions?|millionen|miljoen|milj?oner|mln|millones|milhões|milioni)$/iu, 1e6],
  [/^(?:bn|b|mrd|billions?|milliarden?|milliards?|miliardi|mld)$/iu, 1e9],
];

/** Every value printed digits can have, the likeliest first. */
function waysOf(digits: string, money: boolean): { v: number; place: number }[] {
  const tight = digits.replace(/[ \u00a0\u202f\u2009'’′]/gu, "");
  const marks = tight.match(/[.,]/gu) ?? [];
  const last = Math.max(tight.lastIndexOf("."), tight.lastIndexOf(","));
  const whole = { v: Number(tight.replace(/[.,]/gu, "")), place: 1 };
  if (last < 0) {
    const power = /^(?:\d{1,2}[23]|10[2-9])$/u.test(tight) ? [{ v: Number(tight.slice(0, -1)) ** Number(tight.slice(-1)), place: 1 }] : [];
    // "Step 2 100 + 50" is a hundred after a step's number.
    const blank = tight === digits ? [] : [{ v: Number(digits.slice(-3)), place: 1 }];
    return [whole, ...blank, ...power];
  }
  const decimal = {
    v: Number(`${tight.slice(0, last).replace(/[.,]/gu, "")}.${tight.slice(last + 1)}`),
    place: 10 ** (last + 1 - tight.length),
  };
  const thousands = tight.length - last === 4 && !tight.startsWith("0");
  if (!thousands) return [decimal];
  return new Set(marks).size > 1 ? [decimal] : marks.length > 1 || money ? [whole] : [whole, decimal];
}

export function termOf(written: string, words = ""): Term {
  const digits = new RegExp(DIGITS, "u").exec(written)?.[0] ?? "";
  const money = new RegExp(MONEY, "u").exec(written)?.[0] ?? "";
  const after = `${written.slice(written.indexOf(digits) + digits.length)}${words}`.replace(money, " ");
  const units = after.match(/\p{L}[\p{L}²³/]*/gu) ?? [];
  const scale = SCALES.find(([is]) => is.test(units[0] ?? "") && (money !== "" || (units[0] ?? "").length > 2))?.[1] ?? 1;
  const ways = waysOf(digits, money !== "");
  const large = scale === 1 ? [] : ways.map((w) => ({ v: w.v * scale, place: w.place * scale }));
  return { ways: [...large, ...ways], digits, money, percent: after.trimStart().startsWith("%"), unit: units.join(" "), scale };
}

const signOf = (written: string): Part => {
  const s = written.trim().toLowerCase();
  if (/^(?:×|\*|·|x|@|at|times)$/u.test(s)) return "×";
  return /^[÷/]$/u.test(s) ? "÷" : /^(?:\+|plus)$/u.test(s) ? "+" : "−";
};

/** A sum's figures, signs and brackets in their order. */
function partsOf(sum: string): Part[] | null {
  const [mark, term, sign] = [/[()]/uy, new RegExp(TERM, "uy"), new RegExp(SIGN, "uy")];
  const out: Part[] = [];
  let due = true;
  for (let at = 0; at < sum.length; ) {
    const take = (is: RegExp): string | null => {
      is.lastIndex = at;
      return is.exec(sum)?.[0] ?? null;
    };
    const bracket = take(mark);
    const m = bracket ?? take(due ? term : sign);
    if (m === null || m === "") return null;
    if (bracket !== null) out.push(bracket === "(" ? "(" : ")");
    else {
      out.push(due ? termOf(m) : signOf(m));
      due = !due;
    }
    at += m.length;
  }
  return out;
}

/** Brackets a sum opens and does not close belong to the words about it: "(12 × 3 = 36)". */
function closed(sum: string): string {
  const open = sum.replace(/[^(]/gu, "").length - sum.replace(/[^)]/gu, "").length;
  return open > 0 && /^\(+/u.exec(sum)?.[0].length === open ? sum.slice(open) : sum;
}

/** Each sum the text prints with its result. */
export function sumsIn(text: string): SumIn[] {
  if (!/\d/u.test(text) || !/[=%]/u.test(text)) return [];
  const found = (m: RegExpExecArray, parts: (sum: string) => Part[] | null, on = false): SumIn[] => {
    const [written = "", result = ""] = [m.groups?.["sum"], m.groups?.["result"]];
    const sum = closed(written);
    const [at, after] = [m.index + written.length - sum.length, text.slice(m.index + m[0].length)];
    const read = parts(sum);
    const words = /^(?:[ \u00a0]?\p{L}[\p{L}²³/]*)?/u.exec(after)?.[0] ?? "";
    return read === null ? [] : [{ at, sum: sum.trim(), result: result.trim(), parts: read, shows: termOf(result, words), before: text.slice(0, at), after, on }];
  };
  const share = (m: RegExpExecArray): Part[] => [termOf(m.groups?.["share"] ?? ""), "×", termOf(m.groups?.["of"] ?? "")];
  return [
    ...[...text.matchAll(SUM)].flatMap((m) => found(m, partsOf)),
    ...[...text.matchAll(SHARE)].flatMap((m) => found(m, () => share(m))),
    ...[...text.matchAll(SHARE_ON)].flatMap((m) => found(m, () => share(m), true)),
  ];
}

/** A sum that the text prints and gives no result of. */
export interface SumAlone {
  readonly at: number;
  readonly sum: string;
  readonly parts: readonly Part[];
}

export function sumsAlone(text: string): SumAlone[] {
  return [...text.matchAll(ALONE)].flatMap((m): SumAlone[] => {
    const written = m.groups?.["sum"] ?? "";
    const sum = closed(written);
    const parts = partsOf(sum);
    return parts === null ? [] : [{ at: m.index + written.length - sum.length, sum: sum.trim(), parts }];
  });
}
