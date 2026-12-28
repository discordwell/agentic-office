// An old value still standing where a save changed the same value elsewhere: a date moved in six places and left in a
// footnote, a name changed in the text and not in a picture's alt text, a figure of a table that a sentence still
// quotes. Two places with one value need not speak of one thing, so a value is named only where the file shows they do:
// the save changed it in two places or more, or one place that defines it, and the place left speaks of the same thing
// or carries what the whole file is. A row beside a changed row is another thing with the same figure, a record of
// versions says what was so then, and a line that holds the new value too tells of the change.
import { grownIn, sameValue, type Change, type Pair, type Value } from "./changed.ts";
import { DAY_NAMES, datesIn, dateLike, sameDate, type DateIn } from "./dates.ts";
import { isField, oneFact } from "./fields.ts";
import { figureLike, figuresIn, sameFigure, stem, telling, tells, type FigureIn } from "./figures.ts";
import { holdsName, nameFinder, namesIn, wordsOf } from "./names.ts";
import { labelOf, sentenceAt, type Place } from "./places.ts";
import { quotedIn, versionRecords } from "./records.ts";
import { turnedIn } from "./table-columns.ts";
import { ofWhole, versionIn } from "./version.ts";

export interface Left {
  readonly place: Place;
  /** The old value as it stands there, and the new one in its form. */
  readonly text: string;
  readonly at: number;
  readonly now: string;
}
export interface Standing {
  readonly was: string;
  readonly now: string;
  readonly kind: Value["k"];
  /** The places the save changed it in. */
  readonly changed: readonly Place[];
  readonly left: readonly Left[];
  /** The new row of the record of versions that gives the new value (Change). */
  readonly row?: Place;
  /** Only formulas gave the old value, none does now, and the words name no day it was of: they quote what is gone. */
  readonly quoted?: true;
  /** A figure whose words left name no plan and no day it was of: they give it as it is now. */
  readonly present?: true;
  /** The words round it at each place left share a word with those at a place changed. */
  readonly akin?: true;
  /** Each place left points back to the figure, "60% of the £1.5m", and none states it any more. */
  readonly back?: true;
}

/** Words that tell of what was so before: the old value is right there. */
const BEFORE =
  /(?<!\p{L})(?:former|previous|original|earlier|instead of|rather than|replac|supersed|postpon|(?:moved|changed|brought forward|put back) from|no longer|ursprünglich|früher|bisher|ehemal|statt |verschoben|ersetzt|auparavant|ancien|au lieu de|remplac|report[ée]|initialement|anterior|antes|en lugar de|en vez de|sustitu|aplazad|em vez de|substitu|precedent|invece di|sostitu|originari|voorheen|eerder|in plaats van|oorspronkelijk|vervang|tidigare|tidligere|i stället för|i stedet for|istedet|ersätt|erstatt|opprinnelig|oprindelig|ursprung|poprzedni|zamiast|wcześniej)/iu;
const QUOTED = /[“„«"]([^“”„«»"]*)[”“»"]/gu;

/** Words of a figure that need not be the workbook's as it is now: a plan, a limit, or the state on some day. */
const FIXED = /(?<!\p{L})(?:budget|plan|target|limit|forecast|estimate|approved|agreed|signed|as (?:at|of)|then|was|were|last|at the time)(?!\p{L})/iu;

const PLAN = /(?<!\p{L})(?:budget|plan(?:ned)?|target|forecast|estimated?)(?!\p{L})/iu;
const PAST = /(?<!\p{L})(?:came|cost|paid|spent|took|went|this (?:year|season|month))(?!\p{L})/iu;

/** The terms a text defines, `"Tenant" means …`, as contracts and rules do. */
const DEFINED = /(?:^|["“„«])\s*([^"“”„«»]{2,60}?)\s*["“”»]?\s+(?:means?|refers? to|(?:shall |will )?(?:have|has) the (?:same )?meaning|shall mean|bedeutet|bezeichnet|désigne|signifie|significa)(?!\p{L})/gu;
/** Whether the file defines both names, so that each is a term of its own and one put for the other changes none but its own place. */
function bothDefined(after: readonly Place[], c: Change): boolean {
  const terms = new Set(after.flatMap((p) => [...p.text.matchAll(DEFINED)].map((m) => (m[1] ?? "").toLowerCase())));
  return [c.was.text, c.now.text].every((x) => terms.has(x.toLowerCase()));
}

/** Short names of days and months, in one language or another, that are words of their own in small letters. */
const WORDS_TOO = new Set(["may", "march", "out", "set", "sat", "sun"]);
/** "£1.2m more than the Jetty", by how much two things differ and no figure of either. */
export const APART: RegExp = /^ (?:more|less|fewer|higher|lower|above|below|over|under)(?!\p{L})/iu;

/** Whether the words quote what a cell comes to, with no day, month or plan that the figure is of. */
const quotesCell = ({ place: p, at, text }: Left): boolean => {
  const said = sentenceAt(p.text, at);
  const words = (said.match(/\p{L}+/gu) ?? []).filter((w) => !WORDS_TOO.has(w));
  return !FIXED.test(said) && !APART.test(p.text.slice(at + text.length)) && datesIn(said).length === 0 && !words.some((w) => DAY_NAMES.has(w.toLowerCase()));
};

/** Whether a column plans, "Budget", and the words tell what a year brought: "Paint came to £2,150 this year". */
export const tellsPast = (head: string, said: string): boolean => PLAN.test(head) && PAST.test(said);
/** What stands over the cell that a change was made in. */
const headOver = ({ before: p, was }: Pair): string => (p.under ?? "").split(" | ")[p.cells?.findIndex((c) => c.includes(was.text)) ?? -1] ?? "";

/** What the words round a value speak of, as stems: no value of theirs, no day's or month's name, no figure's unit. */
function subjects(p: Place, at: number, own: string): Set<string> {
  const said = `${p.kind === "row" ? p.text : sentenceAt(p.text, at)} | ${p.label ?? ""} ${p.under ?? ""}`;
  // What a bare number counts; money and percents count nothing the next word names.
  const units = new Set(figuresIn(said).flatMap((f) => (f.unit === null ? f.of.slice(0, 1) : [])));
  const words = said.replaceAll(own, " ").match(/\p{L}{3,}/gu) ?? [];
  return new Set(
    words.filter((w) => tells(w) && !DAY_NAMES.has(w.toLowerCase())).map(stem).filter((w) => !units.has(w)),
  );
}

/** Whether the value stands in quoted words, several of them: what somebody said or wrote stays as said. */
export const inQuotes = (text: string, at: number): boolean =>
  [...text.matchAll(QUOTED)].some(
    (m) => m.index < at && at < m.index + m[0].length && (m[1] ?? "").trim().split(/\s+/u).length > 4,
  );

const TITLES = /^(?:Mr|Mrs|Ms|Miss|Mx|Dr|Prof|Sir|Herr|Frau|Hr|Mme|Mlle|M|Sr|Sra|Dña|Sig|Dhr|Mevr|Fru|Pan|Pani)\.?$/u;

/** The one name of `text` at `at`, whole, less a title before it. */
function nameAt(text: string, at: number): string[] {
  const n = namesIn(text).find((x) => x.at <= at && at < x.at + x.text.length);
  const words = n === undefined ? [] : wordsOf(n.text);
  return TITLES.test(words[0] ?? "") ? words.slice(1) : words;
}

/** Whether every name of the file that holds `word` is `full`, or that one word with a title or an initial. */
function onlyOf(word: string, full: readonly string[], places: readonly Place[]): boolean {
  return places.every((p) =>
    namesIn(p.text).every((n) => {
      const words = wordsOf(n.text).filter((w) => !TITLES.test(w) && !/^\p{Lu}\.?$/u.test(w));
      return !words.includes(word) || words.length === 1 || full.every((w) => words.includes(w));
    }),
  );
}

type Found = { readonly at: number; readonly text: string; readonly now: string } | null;

/** The old value in a place's words, in any form, with the new one in that form; null where the place lacks it. */
type Finder = (p: Place) => Found;

const FIGURES = new WeakMap<Place, readonly FigureIn[]>();
/** A place's figures, read once: a change of many cells asks for them for each value it changed. */
function figuresOf(p: Place): readonly FigureIn[] {
  const read = FIGURES.get(p) ?? figuresIn(p.text);
  FIGURES.set(p, read);
  return read;
}
const DATES = new WeakMap<Place, readonly DateIn[]>();
function datesOf(p: Place): readonly DateIn[] {
  const read = DATES.get(p) ?? datesIn(p.text);
  DATES.set(p, read);
  return read;
}

/**
 * What two values that are the same share whatever their form: a figure's number, a date's month and day; none for a
 * name or a version, nor for a short figure with no words about it, which is the same as no other (sameFigure).
 */
const sharedBy = (v: Value): readonly string[] =>
  v.k === "figure" ? (telling(v) || v.of.length > 0 ? [v.n] : []) : v.k === "date" ? v.days.map((d) => `${d.m}.${d.d ?? ""}`) : [];

/** Those of `places` that can hold a change's old value, in their order: all, where it is a name or a version. */
function holdersIn(places: readonly Place[]): (c: Change) => readonly Place[] {
  let by: Map<string, number[]> | null = null;
  const index = (): Map<string, number[]> => {
    const made = new Map<string, number[]>();
    places.forEach((p, i) => {
      for (const k of new Set([...figuresOf(p), ...datesOf(p)].flatMap(sharedBy))) made.set(k, [...(made.get(k) ?? []), i]);
    });
    return made;
  };
  return (c) => {
    if (c.was.k !== "figure" && c.was.k !== "date") return places;
    by ??= index();
    const at = new Set([c.was, ...c.pairs.map((p) => p.was)].flatMap(sharedBy).flatMap((k) => by?.get(k) ?? []));
    return [...at].sort((a, b) => a - b).flatMap((i) => places[i] ?? []);
  };
}

function finderOf(c: Change, before: readonly Place[]): Finder {
  const { was, now } = c;
  if (was.k === "date" && now.k === "date")
    return (p) => {
      const d = datesOf(p).find((x) => sameDate(x, was));
      return d === undefined ? null : { at: d.at, text: d.text, now: dateLike(now, d, was) ?? now.text };
    };
  if (was.k === "figure" && now.k === "figure") {
    const olds = new Map(c.pairs.flatMap((q) => (q.was.k === "figure" ? [[JSON.stringify([q.was.n, q.was.unit, q.was.over, q.was.of]), q.was] as const] : [])));
    return (p) => {
      const f = figuresOf(p).find((x) => [...olds.values()].some((o) => sameFigure(x, o)));
      return f === undefined ? null : { at: f.at, text: f.text, now: figureLike(now, f) };
    };
  }
  if (was.k === "version")
    return (p) => {
      const v = versionIn(p);
      return v?.text === was.text ? { at: v.at, text: v.text, now: now.text } : null;
    };
  const wholes = new Set(c.pairs.flatMap((p) => (p.whole === undefined ? [] : [p.whole])));
  const words = wordsOf(was.text);
  const person = words.length >= 2 && words.length <= 3 && words.every((w) => /^\p{Lu}[\p{L}’'-]+$/u.test(w));
  const parts = person
    ? [words[0] ?? "", words.at(-1) ?? ""].filter((w) => w.length >= 3 && !now.text.includes(w) && onlyOf(w, words, before))
    : [];
  const whole = nameFinder(was.text, now.text);
  const part = parts.map((w) => nameFinder(w, now.text));
  return (p) => {
    const full = whole(p.text);
    if (full !== null) {
      const own = nameAt(p.text, full.at).join(" ");
      if (words.length > 1 || own === was.text || wholes.has(own)) return { ...full, now: caseLike(now.text, full.text) };
    }
    for (const find of part) {
      const m = find(p.text);
      if (m !== null) return { ...m, now: now.text };
    }
    return null;
  };
}

/** Whether the work wrote the words on both sides of the old value anew: "Agrees: £480 paid" to "Was £480, which agreed". */
function saidAnew(was: string, stood: { readonly at: number; readonly text: string }, now: string, at: { readonly at: number; readonly text: string }): boolean {
  const beside = (text: string, v: { readonly at: number; readonly text: string }): (string | undefined)[] => [
    text.slice(0, v.at).match(/[\p{L}\p{N}]+/gu)?.at(-1),
    /[\p{L}\p{N}]+/u.exec(text.slice(v.at + v.text.length))?.[0],
  ];
  const [a, b] = [beside(was, stood), beside(now, at)];
  return a.every((word, k) => word !== b[k]);
}

const caseLike = (now: string, form: string): string => (form === form.toUpperCase() ? now.toUpperCase() : now);

const holdsNow = (c: Change, p: Place): boolean =>
  c.now.k === "date"
    ? datesOf(p).some((d) => c.now.k === "date" && sameDate(d, c.now))
    : c.now.k === "figure"
      ? figuresOf(p).some((f) => c.now.k === "figure" && f.n === c.now.n)
      : c.now.k === "version"
        ? versionIn(p)?.text === c.now.text
        : holdsName(p.text, c.now.text, "\u0000") !== null;

const sameTable = (a: Place, b: Place): boolean => a.table !== undefined && a.table === b.table;
const wide = (p: Place): boolean => p.kind === "running" || p.kind === "unseen" || p.kind === "head";
const strong = (v: Value): boolean =>
  v.k === "date"
    ? (v.days[0]?.y ?? null) !== null && (v.days[0]?.d ?? null) !== null
    : v.k === "figure"
      ? telling(v)
      : wordsOf(v.text).length > 1;

/** A row that holds the old value still, with what its words speak of. */
interface Rival {
  readonly place: Place;
  readonly about: ReadonlySet<string>;
}

/** Whether the word is all that a row's cell or a label's value holds. */
const alone = (p: Place, word: string): boolean => (p.cells ?? [p.text.replace(/^[^:]*:/u, "")]).some((x) => x.trim() === word);
/** Whether a one-word value is each row's own state, "Amber" or "Carried", and no name: it stands alone where the save changed it and where it left it. */
const isState = (c: Change, left: readonly Left[]): boolean =>
  c.was.k === "name" && wordsOf(c.was.text).length === 1 && c.pairs.every((p) => alone(p.before, p.was.text)) && left.some((l) => alone(l.place, l.text));

/** Whether the words at `about` speak of what a place that the save changed spoke of. */
const kinOf = (about: ReadonlySet<string>) => (p: Pair): boolean => [...subjects(p.before, p.was.at, p.was.text)].some((w) => about.has(w));

const POINTS = /(?<!\p{L})(?:the|this|that|these|those|diese[nrsm]?|ces|estos|estas)\s+$/iu;
/** Words after a figure that name nothing of its own, as "deposit" in "the £450 deposit" does. */
const GOES_ON =
  /^\s*(?:$|[^\p{L}\s]|(?:is|are|will|would|can|could|should|must|may|has|have|goes?|comes?|covers?|pays?|buys?|leaves?|needs?|makes?|lasts?|runs?|takes?|gives?|we|you|they|it|i|that|which|for|from|to|in|on|at|by|and|or|as|with|out|over|into|per|each|if|when|once|until|above|below|asked|raised|needed|left|so|but|only|also)(?!\p{L}))/iu;
/** Whether the words point back to a figure that another place states: "60% of the £1.5m goes to the yard", "the 14 boats". */
function pointsBack(text: string, f: FigureIn): boolean {
  const next = text.slice(f.at + f.text.length);
  return POINTS.test(text.slice(0, f.at)) && (f.unit === null ? f.of.length > 0 : GOES_ON.test(next));
}
/**
 * The places that point back to a figure which none of `places` states any more, each with it: a change took it where it
 * was stated, so that they can mean none but that one, however short it is.
 */
function pointingIn(c: Change, places: readonly Place[]): ReadonlyMap<Place, NonNullable<Found>> {
  const { was, now } = c;
  if (was.k !== "figure" || now.k !== "figure" || c.row !== undefined || c.pairs.every((p) => p.was.k !== "figure" || pointsBack(p.before.text, p.was))) return new Map();
  const isIt = (f: FigureIn): boolean => f.n === was.n && f.unit === was.unit && f.over === was.over && (f.unit !== null || (f.of[0] !== undefined && f.of[0] === was.of[0]));
  const all = places.flatMap((p) => figuresOf(p).filter(isIt).map((f) => ({ p, f })));
  return all.every(({ p, f }) => pointsBack(p.text, f)) ? new Map(all.map(({ p, f }) => [p, { at: f.at, text: f.text, now: figureLike(now, f) }])) : new Map();
}

/** Places left for each one changed, past which the save meant the few it changed. */
const MOST = 3;

/**
 * Whether the file shows that the place left speaks of what the save changed; `rivals`: the rows the save left the old
 * value in, which the place can speak of as well.
 */
function sameThing(c: Change, left: Place, at: Found, rivals: readonly Rival[]): boolean {
  if (at === null) return false;
  if (c.row !== undefined) return versionIn(left) !== null || ofWhole(labelOf(left) ?? "");
  if (c.was.k === "version") return true;
  const about = subjects(left, at.at, at.text);
  const kin = kinOf(about);
  const others = rivals.filter((r) => r.place !== left);
  const other = others.some((r) => [...r.about].some((w) => about.has(w)));
  if (others.length > 0 && !c.pairs.some(kin) && (other || c.was.k === "figure")) return false;
  if (other && c.was.k === "figure") return false;
  const [first] = c.pairs;
  if (first !== undefined && isField(left) && isField(first.before))
    return c.pairs.length > 1 ? strong(c.was) : oneFact(c.was.k, first.whole ?? c.was.text, first.before, left);
  const [label, labels] = [labelOf(left), c.pairs.map((p) => labelOf(p.before))];
  // Two sections' headers, two rows or two labelled lines name two things, until the words say it is one.
  const beside =
    c.pairs.some((p) => sameTable(p.before, left)) ||
    (left.kind === "running" && c.pairs.every((p) => p.before.kind === "running")) ||
    (!wide(left) && label !== null && labels.some((l) => l !== null));
  if (beside) return c.pairs.length > 1 && c.was.k !== "figure" && c.pairs.some(kin);
  if (c.pairs.length > 1) return strong(c.was) || c.pairs.some(kin);
  const [only] = c.pairs;
  if (only === undefined) return false;
  const from = only.before;
  if (c.was.k === "figure") {
    const quotes = (from.kind === "row") !== (left.kind === "row");
    return strong(c.was) && (quotes || wide(left) || wide(from)) && (kin(only) || c.was.n.replace(/\D|0+$/gu, "").length > 3);
  }
  // One place alone defines the value when a title or what every page repeats holds it, or a labelled line.
  const [whole, of] = [wide(from), labelOf(from)];
  if ((!whole && of === null) || !strong(c.was)) return false;
  return kin(only) || (wide(left) && (whole || ofWhole(of ?? "")));
}

/**
 * Each value of `changes`, and each a record's new row takes over, that still stands in a place the save left; `before`
 * and `after`: the file's places on either side of it; `unseen`: those of the saved file no line shows.
 */
export function standingIn(
  before: readonly Place[],
  after: readonly Place[],
  changes: readonly Change[],
  unseen: () => readonly Place[],
): Standing[] {
  const [kept, keeps] = [versionRecords(before), versionRecords(after)];
  const grown = grownIn(kept, keeps).filter((g) => !changes.some((c) => sameValue(c.was, g.was)));
  // A row's figure under another heading now is another thing's: "£23" for "Hire a day" does not take the place of "£2,100" for "Hire".
  const isTurned = turnedIn(before, after);
  const turned = ({ was, before: a, after: b }: Pair): boolean => was.k === "figure" && a.cells !== undefined && isTurned(a, b, a.cells.findIndex((x) => x.includes(was.text)));
  const all = [...changes.filter((c) => !c.pairs.every(turned)), ...grown];
  if (all.length === 0) return [];
  const had = new Map(before.map((p) => [p.id, p]));
  const recorded = new Set([...kept, ...keeps].flatMap((r) => [...r.ids]));
  const inFile = quotedIn(after, keeps);
  const [among, amongAll] = [holdersIn(after), holdersIn([...after, ...unseen()])];
  return all.flatMap((c): Standing[] => {
    if (c.row === undefined && c.pairs.every((p) => recorded.has(p.before.id))) return [];
    const find = finderOf(c, before);
    const rivals = among(c).flatMap((p): Rival[] => {
      const at = p.kind === "row" && !recorded.has(p.id) ? find(p) : null;
      return at === null ? [] : [{ place: p, about: subjects(p, at.at, at.text) }];
    });
    const pointing = pointingIn(c, among(c));
    const left = amongAll(c).flatMap((p): Left[] => {
      const was = p.id.startsWith("unseen") ? p : had.get(p.id);
      if (was === undefined || recorded.has(p.id) || p.computed === true) return [];
      const back = pointing.get(p);
      const [stood, at] = back === undefined ? [find(was), find(p)] : [pointingIn(c, [was]).get(was) ?? null, back];
      if (at === null || stood === null || holdsNow(c, p) || saidAnew(was.text, stood, p.text, at)) return [];
      // A version, and what a record's new row says, is of one document: the file, or one quoted in it.
      if ((c.was.k === "version" || c.row !== undefined) && !c.pairs.some((x) => inFile(x.after) === inFile(p))) return [];
      if (BEFORE.test(sentenceAt(p.text, at.at)) || inQuotes(p.text, at.at)) return [];
      return back !== undefined || sameThing(c, p, at, rivals) ? [{ place: p, ...at }] : [];
    });
    if (left.length === 0 || left.length > c.pairs.length * MOST || isState(c, left)) return [];
    if (c.was.k === "name" && bothDefined(after, c)) return [];
    const present = c.was.k === "figure" && left.every(quotesCell) && !left.every((l) => c.pairs.every((x) => tellsPast(headOver(x), sentenceAt(l.place.text, l.at))));
    const quoted = present && rivals.length === 0 && c.pairs.every((x) => x.before.computed === true);
    return [
      {
        was: c.was.text,
        now: c.now.text,
        kind: c.was.k,
        changed: c.pairs.map((p) => p.after),
        left,
        ...(c.row === undefined ? {} : { row: c.row }),
        ...(quoted ? { quoted } : {}),
        ...(present ? { present } : {}),
        ...(left.every((l) => c.pairs.some(kinOf(subjects(l.place, l.at, l.text)))) ? { akin: true as const } : {}),
        ...(left.every((l) => pointing.has(l.place)) ? { back: true as const } : {}),
      },
    ];
  });
}
