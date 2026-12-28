// Slips of the pen in new lines, each told by what the line's own words can not mean, "£1,3000", "9.75 am", "15%%", or by
// the line that stood there before: a full stop, a capital letter or a closing bracket that it had and this one has not.
import { cut, some, type Finding } from "./things.ts";

interface Slip {
  readonly at: number;
  readonly found: string;
  /** What is wrong with it, as the line says it in brackets. */
  readonly why: string;
}

const found = (text: string, mark: RegExp, why: string): Slip[] => [...text.matchAll(mark)].map((m) => ({ at: m.index, found: m[0], why }));
/** A greeting with its name left out, as a list with an empty cell makes one. */
const NOBODY = /^(?:dear|hello|hi) (?:(?:mr|mrs|ms|miss|dr)\.? ?)?,$/iu;
/** Words of a line whose amounts are in millions or thousands, "£515.0 million", "in £m". */
const LARGE = /(?<!\p{L})(?:million|billion|trillion|thousand|[mbt]n|m|k|mrd|mio|mill|000)(?!\p{L})/iu;
/** What no line means to say, whatever stood there before. */
const slipsIn = (text: string): Slip[] => [
  ...(NOBODY.test(text) ? [{ at: 0, found: text, why: "the name is missing" }] : []),
  ...found(text, /(?<![\p{L}\p{N}])(?:mr|mrs|ms|miss)\.? (?:mr|mrs|ms|miss)\.?(?= \p{Lu})/giu, "a title too many"),
  // "£1200.0" is named as a program's own figure.
  ...(LARGE.test(text) ? [] : found(text, /(?<![\p{L}\p{N}])[£$€] ?(?!\d{4,}\.0(?!\d))(?:\d[\d,]*\.0|\d[\d,]{2,}\.\d)(?![\p{L}\p{N}%]|[.,]\d| ?[-–])/gu, "one digit behind the point")),
  ...found(text, /\d ?%%(?![\p{L}\p{N}%])/gu, "a % too many"),
  // One stands off an address so that the mark is no part of it, and off its own name: "a comma , or a semicolon ;".
  ...(NOBODY.test(text) ? [] : found(text, /(?<=\p{L})(?<![/\\@]\S*|(?<!\p{L})(?:comma|period|point|dot|stop))[ \u00a0][.,](?=\s\p{L}|$)/gu, "a space before the mark")),
  ...found(text, /(?<![\p{L}\p{N}])[\w.+-]+@[\w-]+,(?:com|org|net|co|eu|info|example|\p{Ll}{2})(?![\p{L}\p{N}@])/gu, "a comma in the address"),
  ...found(text, /[£$€] ?\d{1,3}(?:,\d{3})*,\d{4,}(?![\d.,]*\d)/gu, "a digit too many behind the comma"),
  ...found(text, /(?<![\p{L}\d.:,£$€])(?:0?\d|1[0-2])[.:][6-9]\d ?[ap]\.?m(?![\p{L}\p{N}])/gu, "no such time"),
  ...found(text, /(?<![\p{L}\d.:,£$€])(?:1[3-9]|2\d)(?:[.:][0-5]\d)? ?pm(?![\p{L}\p{N}])/gu, "no such time"),
];

const words = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
/** The part of a line's words from which on another is held for the same line, reworded. */
const SAME = 0.6;
const LEAST = 4;
/** Finds the line that stood where a new one stands: the one of those gone that shares the most words with it. */
function stoodThere(gone: readonly string[]): (text: string) => string | undefined {
  const all = gone.map((t) => new Set(words(t)));
  const having = new Map<string, number[]>();
  all.forEach((of, k) => {
    for (const word of of) having.set(word, having.get(word) ?? []).get(word)?.push(k);
  });
  /** How many words each of the lines gone shares with the one that is looked for: counted in place, as a long file asks for thousands. */
  const shared = new Uint32Array(all.length);
  return (text) => {
    const own = new Set(words(text));
    if (own.size < LEAST) return undefined;
    shared.fill(0);
    for (const word of own) for (const k of having.get(word) ?? []) shared[k] = (shared[k] ?? 0) + 1;
    let [best, by, isTwice] = [-1, 0, false];
    shared.forEach((n, k) => {
      const part = n / Math.max(own.size, all[k]?.size ?? 0);
      if (part > by) [best, by, isTwice] = [k, part, false];
      else if (part === by) isTwice = true;
    });
    return best < 0 || by < SAME || isTwice ? undefined : gone[best];
  };
}

const PAIRS = [["(", ")"], ["“", "”"], ["[", "]"]] as const;
/** How many of a pair the text opens and does not close; below 0, how many it closes and does not open. */
function left(text: string, [a, z]: (typeof PAIRS)[number]): number {
  const count = (c: string): number => text.split(c).length - 1;
  const by = count(a) - count(z);
  // "a)" and "1)" number things.
  const numbers = (text.match(/(?<=^|\s)(?:\p{L}|\d{1,2}|[ivx]{1,4})\)/gu) ?? []).length;
  return z === ")" && by < 0 && -by <= numbers ? 0 : by;
}
/** Where a mark of a pair stands alone: the last one that nothing closes, or the first that nothing opened. */
function alone(text: string, [a, z]: (typeof PAIRS)[number], isOpen: boolean): number {
  const opened: number[] = [];
  for (const { 0: c, index } of text.matchAll(/[()[\]“”]/gu)) {
    if (c === a) opened.push(index);
    else if (c === z && opened.pop() === undefined && !isOpen) return index;
  }
  return Math.max(0, opened.at(-1) ?? 0);
}
/** A bracket or a quotation that opens and does not close, or the other way round, and where; null for none. */
function open(text: string): { readonly at: number; readonly why: string } | null {
  const [pair, by] = PAIRS.map((p) => [p, left(text, p)] as const).find(([, n]) => n !== 0) ?? [];
  return pair === undefined || by === undefined ? null : { at: alone(text, pair, by > 0), why: by > 0 ? `the ${pair[0]} is not closed` : `no ${pair[0]} before the ${pair[1]}` };
}
/** As many lines a bracket may stand open over, as of a program shown on a slide. */
const OVER = 20;
/** Whether what a line leaves open, the lines under it close, or those over it opened what it closes. */
const isClosedBeside = (lines: readonly string[], text: string): boolean =>
  PAIRS.every((pair) => {
    let by = left(text, pair);
    const [at, step] = [lines.indexOf(text), by > 0 ? 1 : -1];
    for (let k = 1; by !== 0 && k <= OVER; k++) by += left(lines[at + step * k] ?? "", pair);
    return by === 0;
  });
/** A line that stops in the middle, by its last word, or that has its full stops inside as before and none at its end. */
const BROKEN_OFF = /(?:,|(?<![;,] ?)(?<!\p{L}) ?(?:and|or|the|an?|of|to|with|for|from|by|at|in|on|is|are|which|that))$/u;
const STOPS = /[.!?]["”’)]?$/u;
/** A word cut short, whose stop ends no sentence. */
const SHORT = /(?<!\p{L})(?:e\.g|i\.e|etc|cf|vs|viz|approx|incl|excl|resp|esp|no|nr|fig|ca|p|pp|z\.B|d\.h|bzw|usw|f\.eks|dvs|osv|bl\.a|p\. ?ex)\. $/iu;
const inside = (text: string): number => (text.match(/\p{Ll}{2}[.!?] \p{Lu}/gu) ?? []).length;
/** A web address, behind which a full stop would become a part of it. */
const ADDRESS = /(?:^|\s)[(<]?(?:https?:\/\/|www\.)\S+$/iu;
/** What a cell or a paragraph ends with is a point of a list, which has its stop or none. */
const ENDS_IN_LIST = /\n\s*[•‣▪◦·*–-][ \t][^\n]*$/u;
const isCut = (text: string, old: string): boolean => !ENDS_IN_LIST.test(text) && !ADDRESS.test(text) && (BROKEN_OFF.test(text) || (inside(text) > 0 && inside(text) === inside(old) && /[\p{L}\p{N}]$/u.test(text)));
const PHONE = /(?<![\p{L}\d.,/-])(?:\+\d|\(?0)\d[\d ()]{7,16}\d(?![\d.,/-]*\d)/gu;
const digits = (s: string): string => s.replace(/\D/gu, "");
/** The most that two numbers for one phone differ by in their digits, and how many begin both. */
const AS_LONG = 2;
const BEGIN = 5;

/** An amount of thousands without a comma, a time of the day, and one past its end. */
const PLAIN = /[£$€] ?\d{4,}(?![\d.,]*\d)/u;
const TIME = /(?<![\d:.])(?:(?:[01]?\d|2[0-3]):[0-5]\d(?![\d:])|\d{1,2}(?:[.:][0-5]\d)? ?[ap]\.?m(?!\p{L}))/u;
const PAST = /(?<![\d:.])(?:2[5-9]|[3-9]\d):[0-5]\d(?![\d:])/u;

/** What the line has lost that the one which stood there had; a line among others that begin small may begin so. */
function lostIn(text: string, old: string, amongSmall: boolean): Slip[] {
  const end = /\S+$/u.exec(text);
  const [phone, more] = [...text.matchAll(PHONE)];
  const [olds, others] = [...old.matchAll(PHONE)].map((m) => digits(m[0]));
  const [now, was] = [digits(phone?.[0] ?? ""), olds ?? ""];
  const unpaired = open(text);
  const grouped = /[£$€] ?\d{1,3}(?:,\d{3})+/u.exec(old)?.[0];
  return [
    ...(grouped === undefined || PLAIN.test(old) ? [] : found(text, new RegExp(PLAIN, "gu"), `"${grouped}" had its comma`)),
    ...(TIME.test(old) && !PAST.test(old) ? found(text, new RegExp(PAST, "gu"), "no such time") : []),
    ...(STOPS.test(old) && end !== null && isCut(text, old) ? [{ at: end.index, found: end[0], why: "it ends there, without its full stop" }] : []),
    ...(unpaired !== null && open(old) === null ? [{ ...unpaired, found: "" }] : []),
    ...[...text.matchAll(/(?:^|(?<=[.!?] ))\p{Ll}[\p{L}’']*/gu)].flatMap((m): Slip[] => {
      const large = `${m[0].slice(0, 1).toUpperCase()}${m[0].slice(1)}`;
      // A line without a full stop, as of a list, begins either way.
      const isStart = m.index === 0 ? !amongSmall && STOPS.test(old) && new RegExp(`^${large}(?![\\p{L}’'])`, "u").test(old) : !SHORT.test(text.slice(0, m.index)) && new RegExp(`[.!?] ${large}(?![\\p{L}’'])`, "u").test(old);
      return isStart ? [{ at: m.index, found: m[0], why: `"${large}" as before` }] : [];
    }),
    ...[...text.matchAll(/\p{Ll}{2,}\.(\p{Lu}\p{Ll}*)/gu)].flatMap((m): Slip[] => (old.includes(`. ${m[1] ?? ""}`) && !old.includes(m[0]) ? [{ at: m.index, found: m[0], why: "no space behind the full stop" }] : [])),
    ...[...text.matchAll(/(\p{Ll}{2,})- (\p{Ll}{2,})/gu)].flatMap((m): Slip[] => (!old.includes(m[0]) && new RegExp(`(?<!\\p{L})${m[1] ?? ""}-?${m[2] ?? ""}(?!\\p{L})`, "iu").test(old) ? [{ at: m.index, found: m[0], why: "a word in two" }] : [])),
    ...(phone === undefined || more !== undefined || others !== undefined || now === was || was === "" || now.length === was.length || Math.abs(now.length - was.length) > AS_LONG || now.slice(0, BEGIN) !== was.slice(0, BEGIN)
      ? []
      : [{ at: phone.index, found: phone[0], why: `${now.length} digits, and ${was.length} before` }]),
  ];
}

/** Whether a line beside it begins small too, as each line of such a list does. */
const isSmallBeside = (lines: readonly string[], text: string): boolean => {
  const at = lines.indexOf(text);
  return [lines[at - 1], lines[at + 1]].some((l) => /^\p{Ll}/u.test(l ?? ""));
};

/** The words round what was found, as a reader looks for them. */
function round(text: string, { at, found: what }: Slip): string {
  const end = text.indexOf(" ", at + what.length + 12);
  return cut(text.slice(text.lastIndexOf(" ", Math.max(0, at - 16)) + 1, end < 0 ? text.length : end).trim(), 64);
}

export function slips(at: string, was: readonly string[], now: readonly string[]): Finding[] {
  const [had, has] = [new Set(was), new Set(now)];
  const news = [...has].filter((t) => t !== "" && !had.has(t)).map((text) => ({ text, own: slipsIn(text) }));
  if (news.length === 0) return [];
  // The old texts are looked through only where a new one has something to hold against them.
  const known = new Set(news.some(({ own }) => own.length > 0) ? [...had].flatMap(slipsIn).map((s) => s.found) : []);
  const before = stoodThere([...had].filter((t) => !has.has(t)));
  const all = news.map(({ text }) => text).join(" ");
  const said = news.flatMap(({ text, own }) => {
    const old = before(text);
    // A bracket or a quotation that one line opens and another closes is none.
    const lost = (old === undefined ? [] : lostIn(text, old, isSmallBeside(now, text))).filter((s) => s.found !== "" || (open(all) !== null && !isClosedBeside(now, text)));
    return [...own.filter((s) => !known.has(s.found)), ...lost].toSorted((a, b) => a.at - b.at).map((s) => `"${round(text, s)}" (${s.why})`);
  });
  const each = [...new Set(said)];
  return each.length === 0 ? [] : [{ key: `slips ${each.join("|")}`, at, seen: `the new words have a slip of the pen: ${some(each)}`, fix: "Put it right", rank: 2 }];
}
