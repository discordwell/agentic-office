// What a text works out from two of its numbers by what they are numbers of: "one leader for every eight children, so 40
// children need five leaders", "24 miles at 12 miles an hour take two hours", "12 m long and 4 m wide, an area of
// 48 m²", "The hall holds 80. 65 places are booked, so 15 are left". Told apart from numbers that fit by chance by their
// words: the two of one kind go with the two of the other.
import { COUNTS, numberOf, type Read, type Told, type Twice } from "./said-twice.ts";

interface Counted {
  readonly text: string;
  readonly at: number;
  readonly n: number;
  /** What it is a number of, by the beginning of its word. */
  readonly of: string;
}
const KEPT = /^(?:and|or|of|in|on|at|to|for|a|an|per|each|every|are|is|were|was|as|so|by|out|more|less|than|with|have|has|need|needs|take|takes)$/iu;
const NUMBERED = new RegExp(`(?<![\\p{L}\\p{N}.,/£$€-])(?<n>\\d[\\d,]*(?:\\.\\d+)?|one|${COUNTS})[ \\u00a0-](?:(?<of>\\p{L}+[²³]?)(?![\\p{L}\\p{N}]))`, "giu");
const kindOf = (word: string): string => word.toLowerCase().replace(/(?<=\p{L}{3})(?:ies|y)$/u, "i").replace(/^people$/u, "person").replace(/^children$/u, "child").replace(/(?<=(?:s|x|ch|sh))es$/u, "").replace(/(?<=\p{L}{2})(?<!s)s$/u, "");
const valueOf = (n: string): number => (/^\d/u.test(n) ? Number(n.replaceAll(",", "")) : /^one$/iu.test(n) ? 1 : (numberOf(n) ?? 0));
const countedIn = (text: string): Counted[] =>
  [...text.matchAll(NUMBERED)].flatMap((m) => {
    const of = m.groups?.["of"] ?? "";
    return KEPT.test(of) ? [] : [{ text: m[0], at: m.index, n: valueOf(m.groups?.["n"] ?? ""), of: kindOf(of) }];
  });

/** "Five leaders" with another number. */
const withNumber = (text: string, n: number): string => text.replace(/^[^\s-]+/u, String(n));

const FOR_EVERY = /^[^.;]{0,24}?(?<!\p{L})(?:for (?:every|each)|to (?:every|each)|per|covers?|holds?|seats?|feeds?|serves?|carries|takes?|fits?|does)(?!\p{L})/iu;
/** "One leader for every eight children", with 40 children and five leaders. */
const forEvery: Read = (text) => {
  const all = countedIn(text);
  const one = all.findIndex((c, k) => c.n === 1 && all[k + 1] !== undefined && FOR_EVERY.test(text.slice(c.at + c.text.length, all[k + 1]?.at)));
  const [a, b] = [all[one], all[one + 1]];
  if (a === undefined || b === undefined || a.of === b.of || b.n < 2) return [];
  const [many, them] = [all.filter((c) => c !== b && c.of === b.of), all.filter((c) => c !== a && c.of === a.of)];
  const [n, m] = [many[0], them[0]];
  if (n === undefined || m === undefined || many.length > 1 || them.length > 1) return [];
  const makes = Math.ceil(n.n / b.n - 1e-9);
  return [{ sides: [{ text: `${n.text} at ${b.text} to ${a.text.toLowerCase()}`, at: n.at }, m], agrees: () => m.n === makes, makes: () => withNumber(m.text, makes) }];
};

const RATE = new RegExp(`(?<![\\p{L}\\p{N}.,/£$€-])(?<n>\\d[\\d,]*(?:\\.\\d+)?|${COUNTS}) (?<of>\\p{L}+[²³]?) ?(?:/ ?|(?:an?|per|each|every) )(?<per>\\p{L}+)(?!\\p{L})`, "giu");
/** "12 miles an hour", with 24 miles and two hours. */
const atRate: Read = (text) => {
  const [rate, ...more] = text.matchAll(RATE);
  if (rate === undefined || more.length > 0) return [];
  const [n, of, per] = [valueOf(rate.groups?.["n"] ?? ""), kindOf(rate.groups?.["of"] ?? ""), kindOf(rate.groups?.["per"] ?? "")];
  const others = countedIn(text).filter((c) => c.at < rate.index || c.at >= rate.index + rate[0].length);
  const [all, times] = [others.filter((c) => c.of === of), others.filter((c) => c.of === per)];
  const [a, b] = [all[0], times[0]];
  if (of === per || a === undefined || b === undefined || all.length > 1 || times.length > 1 || n < 2 || b.n < 2) return [];
  const isLast = b.at > a.at;
  const makes = Number((isLast ? a.n / n : b.n * n).toFixed(2));
  return [{ sides: [{ text: `${isLast ? a.text : b.text} at ${rate[0]}`, at: isLast ? a.at : b.at }, isLast ? b : a], agrees: () => makes === (isLast ? b.n : a.n), makes: () => withNumber((isLast ? b : a).text, makes) }];
};

const SIDE = String.raw`(\d[\d,]*(?:\.\d+)?) ?(m|metres?|meters?|cm|mm|km|ft|feet|yards?)?`;
const AREA = new RegExp(String.raw`(?<![\d.,£$€])${SIDE}(?: (?:long|deep|high))? ?(?:by|x|×|and) ?${SIDE}(?: (?:wide|broad|across))?(?![\p{L}\d])[^.;]{0,60}?(?<![\d.,])(\d[\d,]*(?:\.\d+)?) ?(?:(?:m|cm|mm|km|ft)²|(?:sq\.?|square) ?\p{L}+)`, "giu");
/** "12 m long and 4 m wide, an area of 48 m²", "12 m x 4 m (48 m²)". */
const asArea: Read = (text) =>
  [...text.matchAll(AREA)].flatMap((m): Twice[] => {
    const [a, b, c] = [m[1], m[3], m[5]].map((n) => Number((n ?? "").replaceAll(",", ""))) as [number, number, number];
    if (m[4] === undefined || (m[2] !== undefined && m[2] !== m[4])) return [];
    const makes = Math.round(a * b * 100) / 100;
    const step = /\.(\d+)/u.exec(m[5] ?? "")?.[1]?.length ?? 0;
    const at = m.index + m[0].lastIndexOf(m[5] ?? "");
    return [{ sides: [{ text: `${m[1] ?? ""} ${m[4]} by ${m[3] ?? ""} ${m[4]}`, at: m.index }, { text: text.slice(at, m.index + m[0].length), at }], agrees: () => Math.abs(makes - c) <= 0.5 * 10 ** -step + 1e-9, makes: () => withNumber(text.slice(at, m.index + m[0].length), makes) }];
  });

const BARE = /(?<![\p{L}\p{N}.,/£$€:–-])\d[\d,]*(?![\p{N}%:]|[.,–-]\d)/gu;
const LEFT = /^(?: \p{L}+){0,2} (?:(?:is|are|were|remain) )?(?:left|free|remain\p{L}*|over|spare|to go|still open|vacant|unsold)(?!\p{L})/iu;
const LEAVES = /(?<!\p{L})(?:leav(?:es|ing)|another|remaining|rest(?: of)?) $/iu;
const YEAR = /^(?:19|20)\d\d$/u;
/** "The hall holds 80. 65 places are booked, so 15 are left." */
const whatIsLeft: Read = (text) => {
  const all = [...text.matchAll(BARE)].map((m) => ({ text: m[0], at: m.index, n: Number(m[0].replaceAll(",", "")) }));
  const lefts = all.filter((c) => LEFT.test(text.slice(c.at + c.text.length)) || LEAVES.test(text.slice(0, c.at)));
  const [left] = lefts;
  const [a, b, ...more] = all.filter((c) => c !== left);
  if (left === undefined || lefts.length > 1 || a === undefined || b === undefined || more.length > 0 || [a, b].some((c) => YEAR.test(c.text) || c.n < 5)) return [];
  const [most, less] = a.n > b.n ? [a, b] : [b, a];
  const makes = most.n - less.n;
  return [{ sides: [{ text: `${most.text} less ${less.text}`, at: most.at }, left], agrees: () => makes === left.n, makes: () => String(makes) }];
};

const told: Told = (from, now, makes) => ({ was: from, now: `${now} is ${makes}` });
/** What the first of the two makes the second. */
export const WORKED_OUT: readonly (readonly [Read, Told])[] = [[forEvery, told], [atRate, told], [asArea, told], [whatIsLeft, told]];
