// A list's lines that have two marks: the one the list draws, a bullet or its number, and one typed at the start of the
// words, "• 1. It goes where …" or "1. 1. Scope". A figure that is part of the words is no mark: "2026 budget", "3 rooms",
// "1.5 mm", "1. May", nor is an initial, "A. Lind". So a typed number is one where it says the list's own again, or where
// those of several lines count on from the first, each before other words.
import type { OpenDocument } from "@agentic-office/contracts";
import { wordRead } from "./word-read.ts";

export interface TwiceMarked {
  /** The mark the list draws. */
  readonly own: string;
  readonly typed: string;
  /** The line's words, the typed mark first. */
  readonly words: string;
  /** The two marks' make, the same for "• 3.1" and "• 3.2". */
  readonly kind: string;
}

interface Line extends Omit<TwiceMarked, "kind"> {
  /** The figures or letters of the typed mark and of the own one, their stops and brackets left out: "1.1", "a". */
  readonly count: string;
  readonly drawn: string;
  /** Whether a stop or a bracket ends the typed mark. */
  readonly closed: boolean;
  /** The first word after it. */
  readonly next: string;
}

const GLYPH = /^([•●○▪■◦‣∙·])\s*(?=[\p{L}\p{N}])/u;
const DASH = /^([-–—*])\s+(?=\p{L})/u;
const NUMBER = /^(\(?(?:\d{1,2}(?:\.\d{1,2})*|\p{L}|[ivx]{1,5}|[IVX]{1,5})[.)]|\d{1,2}(?:\.\d{1,2})*)\s+(?=[\p{L}"“„«'‘(])/u;
/** Before letters that go without spaces: "3.1.2程序". */
const RUN_ON = /^(\d{1,2}(?:\.\d{1,2}){2,})(?=[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}])/u;
const MONTH = /^(?:jan|feb|mar|mär|maa|apr|mai|maj|may|mei|jun|juin|jul|juil|aug|aoû|ago|sep|set|okt|oct|out|nov|dec|dez|des|déc|dic|gen|mag|giu|lug|ott|ene|abr)\p{L}{0,7}\.?,?$/iu;
const UPPER = /^["“„«'‘(]*[\p{Lu}\p{Lo}]/u;

const bare = (mark: string): string => mark.replace(/^\(|[.)]+$/gu, "");
const makeOf = (mark: string): string => mark.replace(/\d+/gu, "1").replace(/\p{L}+/gu, "a");
/** A bullet of a typeface of signs has no letter of its own: Word shows it, and no message can. */
const SIGN = /[\uE000-\uF8FF]/gu;
const isNumber = (l: Line): boolean => /\p{L}|\d/u.test(l.count);

function lineOf(own: string, words: string): Line | null {
  const typed = (GLYPH.exec(words) ?? DASH.exec(words) ?? NUMBER.exec(words) ?? RUN_ON.exec(words))?.[1];
  if (typed === undefined) return null;
  const next = words.slice(typed.length).trim().split(" ")[0] ?? "";
  return MONTH.test(next) ? null : { own, typed, words, count: bare(typed), drawn: bare(own), closed: /[.)]$/u.test(typed), next };
}

/** The mark after `count` in its list: "1.2" after "1.1", "b" after "a". */
function following(count: string): string {
  const parts = count.split(".");
  const last = parts.pop() ?? "";
  const next = /^\d+$/u.test(last) ? String(Number(last) + 1) : String.fromCodePoint((last.codePointAt(0) ?? 0) + 1);
  return [...parts, next].join(".");
}

/** Runs of typed numbers that count on from the first, "1." or "a)", two lines at least, not all before one word. */
function runsIn(lines: readonly Line[]): Line[] {
  const runs: Line[][] = [];
  for (const l of lines) {
    const run = runs.at(-1);
    const last = run?.at(-1);
    if (last !== undefined && last.closed === l.closed && l.count === following(last.count)) run?.push(l);
    else if (/(?:^|\.)1$|^a$/iu.test(l.count)) runs.push([l]);
    else runs.push([]);
  }
  return runs.filter((r) => r.length > 1 && new Set(r.map((l) => l.next.toLowerCase())).size > 1).flat();
}

/** Typed numbers that say the list's own again. One before a small letter, one with no stop and an initial can be chance. */
function saidAgain(lines: readonly Line[]): Line[] {
  const same = lines.filter((l) => l.count === l.drawn);
  const sure = (l: Line): boolean => UPPER.test(l.next) && (l.count.includes(".") || (l.closed && (/^\d/u.test(l.count) || l.typed.endsWith(")"))));
  const loose = same.filter((l) => !l.closed);
  const closed = same.filter((l) => l.closed);
  return [...same.filter(sure), ...(closed.length > 1 ? closed : []), ...(loose.length > 2 && loose.every((l) => UPPER.test(l.next)) ? loose : [])];
}

export interface Marked {
  /** How many lines its lists have in all. */
  readonly lines: number;
  readonly twice: readonly TwiceMarked[];
}

/** The lines of the text's lists that have two marks, in reading order. */
export function twiceMarked(doc: OpenDocument): Marked {
  const listed = wordRead(doc).paras.filter((p) => p.said !== "" && /\S/u.test(p.label ?? ""));
  const lines = listed.flatMap((p) => {
    const l = lineOf((p.label ?? "").trim(), p.said);
    // One a field shows is no typed mark.
    return l === null || !p.words.startsWith(l.typed) ? [] : [l];
  });
  const [numbers, glyphs] = [lines.filter(isNumber), lines.filter((l) => !isNumber(l))];
  // "A. Lind" and "B. Moe" are people, "1.1 Scope" a number and "1.5 mm" a length.
  const counting = (l: Line): boolean => (/^\d/u.test(l.count) ? l.closed || (l.count.includes(".") && UPPER.test(l.next)) : l.typed.endsWith(")"));
  const counted = runsIn(numbers.filter(counting));
  const dashes = glyphs.filter((l) => DASH.test(l.words) && l.own !== l.typed);
  const marks = new Set([...glyphs.filter((l) => !dashes.includes(l)), ...(dashes.length > 1 ? dashes : []), ...saidAgain(numbers), ...counted]);
  return { lines: listed.length, twice: lines.filter((l) => marks.has(l)).map(({ own, typed, words }) => ({ own: own.replace(SIGN, "•"), typed, words, kind: `${makeOf(own)} ${makeOf(typed)}` })) };
}
