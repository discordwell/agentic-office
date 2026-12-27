// What a sentence, or a row that gives two days, works out of its own figures and says itself: sales that rose by 12%
// from £100,000 to £112,000, £300 and £450 that make £750, 14 nights from 3 June to 17 June. Once a save changed one of
// them and the others stayed, the sentence contradicts itself. Certain, since it was right before.
import { decimalsOf, digitsLike, figuresIn, halfOf, isShort, missOf, telling, thousandsIn, worthOf, type FigureIn } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";
import { backwardsIn } from "./backwards.ts";
import { outOfStep } from "./in-step.ts";
import { besideIn, untwiceIn, type Untwice } from "./said-twice.ts";
import { isAsLong, lengthLike, momentsIn, stretchesIn } from "./spans.ts";
import { cents, digitsIn } from "./sums.ts";

export interface Unsaid {
  readonly place: Place;
  /** Where the words stand that say what the others make, and the words. */
  readonly at: number;
  readonly shows: string;
  /** What they said before of which others, and what those make now. */
  readonly was: string;
  readonly now: string;
  /** The figures that the sentence has now, and did not have before, with the one that is wrong. */
  readonly figures: readonly string[];
}

/** Figures of one sentence past which it is a list. */
const MOST = 6;
/** Letters beside a figure in which a word says that it is a change. */
const NEAR = 12;
/** Words of a change from one figure to another. */
const CHANGE =
  /(?<!\p{L})(?:ris\p{L}*|rose|grow\p{L}*|grew|increas\p{L}*|up|gain\p{L}*|fell|fall\p{L}*|drop\p{L}*|declin\p{L}*|down|cut|reduc\p{L}*|less|lower|higher|more|dearer|cheaper|sav\p{L}*|chang\p{L}*|steig\p{L}*|stieg\p{L}*|gestiegen|gesunken|sank|sinkt|höher|niedriger|mehr|weniger|off|discount\p{L}*|left|balance|rabatt|remise|hausse|baisse|augment\p{L}*|diminu\p{L}*|plus|moins)(?!\p{L})/iu;
/** Words by which a figure is not meant to the last digit. */
const ABOUT = /(?<!\p{L})(?:about|around|roughly|nearly|almost|over|under|some|approximately|more than|less than|just|circa|ca|etwa|rund|fast|knapp|über|environ|presque|près)(?!\p{L})|~|≈/giu;

const valueOf = (f: FigureIn): number => Number(f.n);
const rounded = (n: number, digits: number): number => Math.round(Math.abs(n) * 10 ** digits + 1e-9) / 10 ** digits;

/** How one figure of a sentence comes from others of it. `rank`: the least where the words say that it does. `made`: what these make, in the figure's form. */
interface Way {
  readonly rank: 0 | 1 | 2;
  readonly from: readonly number[];
  readonly made: (all: readonly FigureIn[]) => number;
  readonly words: (all: readonly FigureIn[]) => string;
}

const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);

/** The ways in which the figures `same` of a sentence can make its figure `k`. */
function waysTo(all: readonly FigureIn[], k: number, same: readonly number[], isChange: boolean, isSaid: boolean): Way[] {
  const c = all[k];
  if (c === undefined) return [];
  const text = (f: readonly FigureIn[], i: number): string => f[i]?.text ?? "";
  const value = (f: readonly FigureIn[], i: number): number => (f[i] === undefined ? Number.NaN : valueOf(f[i]));
  const others = same.filter((i) => i !== k && all[i]?.unit !== "%");
  const pairs = others.flatMap((i) => others.flatMap((j) => (i < j && all[i]?.unit === all[j]?.unit ? [[i, j] as const] : [])));
  if (c.unit === "%")
    return !isChange ? [] : pairs.flatMap(([i, j]): Way[] =>
      ([[i, j], [j, i]] as const).map(([a, b]) => ({ rank: 0, from: [a, b], made: (f) => rounded(((value(f, b) - value(f, a)) / value(f, a)) * 100, decimalsOf(f[k] ?? c)), words: (f) => `the change from ${text(f, a)} to ${text(f, b)}` })));
  // Bare numbers make one another by chance, and so do round amounts.
  const alike = others.filter((i) => all[i]?.unit === c.unit);
  if (c.unit === null || alike.length < 2) return [];
  const sum: Way = { rank: 1, from: alike, made: (f) => alike.reduce((n, i) => n + value(f, i), 0), words: (f) => `${listed(alike.map((i) => text(f, i)))} together` };
  const less = !isChange || digitsIn(valueOf(c)) < 2 ? [] : pairs.filter(([i]) => all[i]?.unit === c.unit).map(([i, j]): Way => ({ rank: isSaid ? 0 : 2, from: [i, j], made: (f) => Math.abs(value(f, i) - value(f, j)), words: (f) => `the difference between ${text(f, i)} and ${text(f, j)}` }));
  return [sum, ...less];
}

function byFigures(was: Place, now: Place, by: () => string): Unsaid[] {
  const [olds, news] = [figuresIn(was.text), figuresIn(now.text)];
  if (olds.length < 3 || olds.length !== news.length || olds.some((f, i) => f.unit !== news[i]?.unit) || olds.every((f, i) => f.n === news[i]?.n)) return [];
  const sentences = olds.map((f) => sentenceAt(was.text, f.at));
  const all = olds.flatMap((c, k): (Unsaid & { readonly rank: number; readonly sentence: string })[] => {
    const [sentence = "", z] = [sentences[k], news[k]];
    const same = olds.flatMap((_, i) => (sentences[i] === sentence ? [i] : []));
    const told = c.unit === "%" ? valueOf(c) > 0 : telling(c) || worthOf(c).n >= 100;
    if (z === undefined || !told || same.length > MOST) return [];
    const near = (t: string): number => t.match(ABOUT)?.length ?? 0;
    if (near(sentenceAt(now.text, z.at)) > near(sentence)) return [];
    const fits = (w: Way, f: readonly FigureIn[]): boolean => cents(w.made(f)) === cents(valueOf(f[k] ?? c));
    // "£1.2m and £2.4m together" may be £3.7m by their rounding.
    const mayFit = (w: Way): boolean => fits(w, news) || (news.some(isShort) && Math.abs(w.made(news) - valueOf(z)) <= missOf(w.made, news) + halfOf(z, news) + 1e-9);
    // "Up £450", "£450 more".
    const isSaid = CHANGE.test(was.text.slice(Math.max(0, c.at - NEAR), c.at).split(/[,;]/u).at(-1) ?? "") || CHANGE.test(was.text.slice(c.at + c.text.length, c.at + c.text.length + NEAR).split(/[,;.]/u)[0] ?? "");
    const held = waysTo(olds, k, same, CHANGE.test(sentence), isSaid).filter((w) => fits(w, olds)).toSorted((a, b) => a.rank - b.rank);
    const [way] = held;
    if (way === undefined || held.some(mayFit)) return [];
    const makes = way.made(news);
    if (!Number.isFinite(makes)) return [];
    const like = c.unit === "%" ? `${makes}%` : digitsLike(String(cents(makes) / 100), z.text, by());
    const changed = [...way.from, k].flatMap((i) => (olds[i]?.n === news[i]?.n ? [] : [news[i]?.text ?? ""]));
    const isOwn = z.n !== c.n && way.from.every((i) => olds[i]?.n === news[i]?.n);
    return [{ rank: way.rank, sentence, place: now, at: z.at, shows: z.text, was: isOwn ? `"${c.text}"` : way.words(olds), now: `${way.words(news)} ${c.unit === "%" ? "is" : way.from.length > 1 && way.words(news).endsWith("together") ? "make" : "is"} ${like}`, figures: [...new Set([z.text, ...changed])] }];
  });
  // Of three figures each comes from the other two: said once, of the one that the words say is worked out.
  return [...Map.groupBy(all, (u) => u.sentence).values()].flatMap((us) => us.toSorted((a, b) => a.rank - b.rank).slice(0, 1)).map(({ place, at, shows, was: had, now: has, figures }) => ({ place, at, shows, was: had, now: has, figures }));
}

/** A stretch of time beside the two days it lies between. */
function byDays(was: Place, now: Place): Unsaid[] {
  const read = ({ text, cells }: Place): { readonly text: string; readonly at: number }[] => {
    if (cells !== undefined) return [{ text, at: 0 }];
    const starts = stretchesIn(text).map((s) => ({ text: sentenceAt(text, s.at) }));
    return starts.map((s) => ({ ...s, at: text.indexOf(s.text) }));
  };
  const one = (place: Place, k: number) => {
    const part = read(place)[k];
    if (part === undefined) return null;
    const [days, long] = [momentsIn(part.text), stretchesIn(part.text)];
    const [[one, two], [stretch]] = [days, long];
    if (days.length !== 2 || long.length !== 1 || one === undefined || two === undefined || stretch === undefined) return null;
    // "A term of 3 years, ending on 31 March 2030, that begins on 1 April 2027."
    const [from, to] = one.n > two.n && one.hasYear ? [two, one] : [one, two];
    return { from, to, stretch, at: part.at };
  };
  return read(was).flatMap((_, k): Unsaid[] => {
    const [old, own] = [one(was, k), one(now, k)];
    if (old === null || own === null || old.stretch.of !== own.stretch.of) return [];
    const { from, to, stretch, at } = own;
    if (!isAsLong(old.from.n, old.to.n, old.stretch) || isAsLong(from.n, to.n, stretch) || to.n < from.n) return [];
    const changed = [from.text, to.text].filter((t) => t !== old.from.text && t !== old.to.text);
    const isOwn = changed.length === 0 && stretch.text !== old.stretch.text;
    return [{ place: now, at: at + stretch.at, shows: stretch.text, was: isOwn ? `"${old.stretch.text}"` : `the time from ${old.from.text} to ${old.to.text}`, now: `from ${from.text} to ${to.text} it is ${lengthLike(from.n, to.n, stretch)}`, figures: [stretch.text, ...changed] }];
  });
}

/** The sentences of a text, each with where it starts. */
function sentencesOf(text: string): { readonly text: string; readonly at: number }[] {
  const out: { text: string; at: number }[] = [];
  for (let at = 0; at < text.length; ) {
    const own = sentenceAt(text.slice(at), 0);
    const next = own.length === 0 ? 1 : own.length;
    if (own.trim() !== "") out.push({ text: own.trimEnd(), at });
    at += next + (/^\s*/u.exec(text.slice(at + next))?.[0].length ?? 0);
  }
  return out;
}

/** One fault that two readings of a sentence name is said by the first. */
const once = (all: readonly Untwice[]): Untwice[] =>
  all.filter((u, k) => !all.slice(0, k).some((o) => o.at < u.at + u.shows.length && u.at < o.at + o.shows.length));

/** What a sentence says in two forms, "twenty (20) days", and in one of them alone anew; two that stand side by side may part at a full stop. */
function byForms(was: Place, now: Place): Unsaid[] {
  const [olds, news] = [sentencesOf(was.text), sentencesOf(now.text)];
  const own = olds.length !== news.length ? [] : news.flatMap(({ text, at }, k) => (text === olds[k]?.text ? [] : once([...untwiceIn(olds[k]?.text ?? "", text), ...backwardsIn(olds[k]?.text ?? "", text), ...outOfStep(olds[k]?.text ?? "", text)]).map((u) => ({ ...u, at: at + u.at }))));
  const beside = besideIn(was.text, now.text).filter((u) => !own.some((o) => o.at === u.at));
  return [...own, ...beside].map((u) => ({ ...u, place: now }));
}

/** What a sentence said rightly of its own figures and days before the save, and does not now. */
export function unsaidIn(before: readonly Place[], after: readonly Place[]): Unsaid[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const by = thousandsIn(before);
  return before.flatMap((was): Unsaid[] => {
    const is = now.get(was.id);
    if (is === undefined || is.text === was.text || was.computed === true) return [];
    const forms = byForms(was, is);
    const days = byDays(was, is).filter((d) => !forms.some((f) => f.at < d.at + d.shows.length && d.at < f.at + f.shows.length));
    return [...forms, ...(was.cells === undefined && forms.length === 0 ? byFigures(was, is, by) : []), ...days];
  });
}
