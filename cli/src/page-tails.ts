// A page that the text before runs onto and that holds a few lines alone, or the lines to sign apart from the text they
// sign, at the file's end or before a page break: what is said of it, with what brings the lines back or takes the
// text before them along.
import { plural } from "@agentic-office/contracts/view";
import { linesDown } from "./lines-down.ts";
import type { PageEnd } from "./page-ends.ts";
import type { BodyLine } from "./page-lines.ts";
import { asked, empties, isShort, nameOf, quoted, type Laid, type PageNote } from "./page-note.ts";
import { isClosing, namesSigning } from "@agentic-office/service/ao/found";
import { typedFeet } from "./typed-foot.ts";

/** At most this many lines are alone on the last page, and on one the next heading leaves the rest of empty. */
const FEW = 3;
const FEW_BEFORE = 5;
/** At most this many lines to sign, as a block of names and dates runs. */
const SIGNED = 12;

/** A page the text runs onto and that ends the text, at the file's end or a page break: its lines and what is on it. */
export interface Tail {
  readonly at: number;
  /** The end it stands before: the file's, or a page break by the anchor of its line. */
  readonly key: string;
  readonly before: PageEnd;
  readonly count: number;
  /** At most this many lines are a few there. */
  readonly few: number;
  /** The line that starts the page after it, by index; none at the file's end. */
  readonly then: number | undefined;
  /** The folder's lines on it that draw words, by index. */
  readonly on: readonly number[];
  /** Whether a table's empty rows may stand there too, which no drawn word tells of: its words are not all it holds. */
  readonly blank: boolean;
}

export function tails({ pages, lines, placing }: Laid): Tail[] {
  return pages.flatMap((p, at): Tail[] => {
    const before = placing.ends[at - 1];
    const end = placing.ends[at];
    if (before === null || before === undefined || asked(lines, before)) return [];
    if (at < pages.length - 1 && (end === null || end === undefined || !asked(lines, end))) return [];
    const body = placing.body[at] ?? [];
    const of = placing.of[at] ?? [];
    // Words the folder's text does not hold, a note's or a text box's, are no few lines of it.
    if (body.some((own, k) => own && (of[k] ?? -1) < 0)) return [];
    const on = [...new Set(of.filter((x) => x >= 0))].sort((a, b) => a - b);
    const to = end?.last ?? lines.length - 1;
    if (on.length === 0 || lines.slice(before.next, to + 1).some((l) => l.draws.object)) return [];
    const last = at === pages.length - 1;
    const key = last ? "alone at the end" : `alone before ${nameOf(lines, to)}`;
    const then = last ? undefined : end?.next;
    const blank = lines.slice(before.last + 1, then).some((l) => l.row !== undefined && l.draws.words.length === 0);
    return [{ at, key, before, count: linesDown(p, body), few: last ? FEW : FEW_BEFORE, then, on, blank }];
  });
}

/** A line that is no plain text: a row, a heading, a break or a picture. */
const isFixed = (l: BodyLine): boolean =>
  l.row !== undefined || l.table !== undefined || l.heading !== undefined || l.breaks === true || l.draws.object === true;

/** Whether a line can stand among those to sign: it leaves a place to write, or names who does. */
const isLabel = (l: BodyLine | undefined): boolean =>
  l !== undefined && (l.draws.blank === true || isShort(l) || (l.row !== undefined && l.draws.words.length <= SIDES));
/** At most this many words name those who sign side by side, a row for both. */
const SIDES = 16;

/** The lines to sign that a tail is, or ends: those before it, up to the text they sign, that must go over with it. */
interface Signing {
  /** The text, and what stands between it and the tail, the first lines to sign among them where the page cuts them. */
  readonly before: readonly number[];
  readonly cut: boolean;
  /** The end of a letter, its closing and who writes it. */
  readonly closes: boolean;
}

/** The lines to sign a tail is; null where it is none, as most of its lines leave no place to write, or a form's. */
function signingOf(lines: readonly BodyLine[], t: Tail): Signing | null {
  // A heading over them makes them a part of their own.
  if (lines[t.on[0] ?? 0]?.heading !== undefined) return null;
  if (t.before.within || t.count > SIGNED || t.on.some((k) => !isLabel(lines[k]))) return null;
  const before: number[] = [];
  let own = 0;
  for (let k = t.before.next - 1; k >= 0; k--) {
    const l = lines[k];
    // A table to sign in stands right under the text its first row signs.
    if (own === 0 && l?.table !== undefined && lines[t.on[0] ?? 0]?.row?.table === l.anchor) continue;
    if (l === undefined || isFixed(l) || own + t.on.length > SIGNED) return null;
    before.unshift(k);
    if (l.draws.words.length === 0) continue;
    if (!isLabel(l)) break;
    own++;
  }
  const all = [...before, ...t.on].filter((k) => isLabel(lines[k]));
  const blank = all.filter((k) => lines[k]?.draws.blank === true).length;
  if (before.length === 0 || isLabel(lines[before[0] ?? 0])) return null;
  const has = (is: (words: readonly string[]) => boolean): boolean => all.some((k) => is(lines[k]?.draws.words ?? []));
  const closes = has(isClosing);
  // The last rows of a table to fill in are no lines to sign.
  if (!closes && t.on.some((k) => lines[k]?.row !== undefined) && !has(namesSigning)) return null;
  return closes || (blank >= 2 && blank * 2 >= all.length) ? { before, cut: own > 0, closes } : null;
}

const letterEnd = (which: string): string => `the end of the letter, ${which}, apart from its text`;

function signNote({ lines, pages }: Laid, t: Tail, { before, cut, closes }: Signing): PageNote | null {
  if (before.every((k) => lines[k]?.keeps === true)) return null;
  const page = pages[t.at]?.page ?? 0;
  const [from, to] = [nameOf(lines, t.on[0] ?? 0), nameOf(lines, t.on.at(-1) ?? 0)];
  const which = from === to ? from : `${from} to ${to}`;
  return {
    key: `signing ${t.key}`,
    page,
    at: `page ${page}`,
    seen: `it holds only ${closes ? letterEnd(which) : cut ? `the last of the lines to sign, ${which}, apart from the others and the text they sign` : `the lines to sign, ${which}, apart from the text they sign`}`,
    fix: `${kept(lines, before, t.on.length)} takes that text ${cut ? "and all of them" : "along"} to page ${page}`,
  };
}

/** More lines than this in a row are named by the first and the last. */
const LISTED = 3;

/** The word that keeps these lines, the ones before a page's `count`, with what follows, and where it goes. */
function kept(lines: readonly BodyLine[], chain: readonly number[], count: number): string {
  const names = chain.map((k) => nameOf(lines, k));
  const where =
    chain.length > LISTED ? `each line from ${names[0] ?? ""} to ${names.at(-1) ?? ""}` : names.join(", ");
  return `[keep with next] on ${where}, the ${chain.length === 1 ? "line" : "lines"} before ${count === 1 ? "it" : "them"},`;
}

/** A paragraph whose last line has at most this many words gives that line back for a few words less. */
const SHORT_WORDS = 2;

/**
 * The lines from `last` on page `at` back to the page's first, nearest first, that give back a line of the page: an
 * empty one, or one with a short end. A line less on the page before may leave a gap there and give this one nothing,
 * as where this one starts with a heading or a table kept whole.
 */
function gains({ lines, pages, placing }: Laid, at: number, last: number): { readonly at: number; readonly empty: boolean }[] {
  const first = Math.min(...(placing.of[at] ?? []).filter((k) => k >= 0));
  const out: { at: number; empty: boolean }[] = [];
  for (let k = last; k >= first; k--) {
    const l = lines[k];
    if (l === undefined || l.row !== undefined || l.table !== undefined || l.heading !== undefined) continue;
    if (l.draws.words.length === 0 && l.draws.object !== true && l.breaks !== true) {
      out.push({ at: k, empty: true });
      continue;
    }
    const own = pages.flatMap((p, i) => p.lines.filter((_, j) => placing.of[i]?.[j] === k));
    const end = (own.at(-1) ?? "").split(/\s+/u).filter((w) => w !== "");
    if (own.length > 1 && end.length <= SHORT_WORDS) out.push({ at: k, empty: false });
  }
  return out;
}

/** At most this many lines are named. */
const NAMED = 3;

/** What gives a line back on page `at`, of the lines to `last`, in brackets; "" where nothing does. */
export function givesBack(laid: Laid, at: number, last: number): string {
  const found = gains(laid, at, last).slice(0, NAMED);
  const named = (empty: boolean): string[] =>
    found.filter((g) => g.empty === empty).map((g) => nameOf(laid.lines, g.at));
  const [empty, short] = [named(true), named(false)];
  const ways = [
    ...(empty.length === 0
      ? []
      : [`the empty ${empty.length === 1 ? "line" : "lines"} ${empty.join(", ")} taken out`]),
    ...(short.length === 0 ? [] : [`a word or two less in ${short.join(", ")}`]),
  ];
  return ways.length === 0
    ? ""
    : ` (${ways.join(" and ")} ${found.length === 1 ? "gives one" : "give one each"})`;
}

/** At most this many lines move over with a tail: more would leave the page before it short. */
const MOVED = 8;

/**
 * The lines before a tail that take it out of its few lines once they go over with it: as many as make it more than a
 * few, all plain text of the page before; none where that is not so.
 */
function company({ lines, placing }: Laid, t: Tail): number[] {
  if (t.before.within) return [];
  const drawn = placing.of[t.at - 1] ?? [];
  const top = Math.min(...drawn.filter((k) => k >= 0));
  const chain: number[] = [];
  let [high, k] = [t.count, t.before.next - 1];
  for (; high <= t.few && k > top; k--) {
    const l = lines[k];
    if (l === undefined || isFixed(l)) return [];
    if (lines[k - 1]?.anchor === l.anchor) continue;
    chain.unshift(k);
    high += drawn.filter((x) => x === k).length;
  }
  const short = high <= t.few || high - t.count > MOVED;
  return short || chain.every((x) => lines[x]?.keeps === true) ? [] : chain;
}

const median = (of: readonly number[]): number | undefined =>
  [...of].sort((a, b) => a - b)[Math.floor(of.length / 2)];

/**
 * How many lines of running text are as high as what page `at` holds, by index: its lines and the space between its
 * paragraphs. The number of its lines where the drawing gives no places.
 */
function heightInLines({ pages, placing }: Laid, at: number, count: number): number {
  const [within, between]: [number[], number[]] = [[], []];
  const steps = pages.map((p, i) => {
    const own = p.lines.flatMap((_, k) => {
      const foot = p.feet?.[k];
      return placing.body[i]?.[k] === true && foot !== undefined ? [{ foot, of: placing.of[i]?.[k] ?? -1 }] : [];
    });
    return own.slice(1).flatMap((l, k) => {
      const step = l.foot - (own[k]?.foot ?? 0);
      if (step < LEAST_STEP) return [];
      (l.of === own[k]?.of ? within : between).push(step);
      return [step];
    });
  });
  const one = median(within) ?? median(between);
  if (one === undefined) return count;
  const high = (steps[at] ?? []).reduce((a, b) => a + b, median(between) ?? one);
  return Math.max(count, Math.ceil(high / one - PART_LINE));
}
/** Lines nearer than this share of a page's height stand side by side. */
const LEAST_STEP = 0.006;
/** Less than this share of a line over is no line more. */
const PART_LINE = 0.25;

/** What brings a page's few lines back to the page before. */
export function backTo(laid: Laid, at: number, count: number): string {
  const them = count === 1 ? "it" : "them";
  const less = heightInLines(laid, at, count);
  return `Where the words are yours to cut, about ${plural(less, "line")} less before ${them} ${less === 1 ? "brings" : "bring"} ${them} back to page ${(laid.pages[at]?.page ?? 0) - 1}`;
}

function fewNote(laid: Laid, t: Tail): PageNote {
  const { lines, pages } = laid;
  const page = pages[t.at]?.page ?? 0;
  const chain = company(laid, t);
  const along = chain.length === 0 ? "" : `; or ${kept(lines, chain, t.count)} takes ${chain.length === 1 ? "that line" : "those"} along`;
  return {
    key: t.key,
    page,
    at: `page ${page}${t.at === pages.length - 1 ? ", the last" : ""}`,
    seen: `it holds only ${plural(t.count, "line")}, ${t.count === 1 ? "" : "from "}${nameOf(lines, t.on[0] ?? 0)} ${quoted(laid, t.at, t.on[0] ?? 0)}${t.then === undefined ? "" : `, and is empty under ${t.count === 1 ? "it" : "them"}, as ${nameOf(lines, t.then)} starts a new page`}`,
    fix: `${backTo(laid, t.at, t.count)}${givesBack(laid, t.at - 1, t.before.last)}${along}`,
  };
}

/**
 * Each page that holds the lines to sign alone, or a few lines alone; not a table's last row or a page number typed in
 * the text (typed-foot.ts), which have notes of their own.
 */
export function tailNotes(laid: Laid): PageNote[] {
  const feet = new Set(typedFeet(laid.lines).map((f) => f.at));
  return tails(laid).flatMap((t): PageNote[] => {
    if (t.on.some((k) => feet.has(k))) return [];
    const signing = signingOf(laid.lines, t);
    if (signing !== null) {
      const said = signNote(laid, t, signing);
      return said === null ? [] : [said];
    }
    if (t.count > t.few || t.on.every((k) => laid.lines[k]?.row !== undefined) || t.blank) return [];
    return [fewNote(laid, t)];
  });
}
