// What a save changed, as values: for each date, figure and name it took out of a place and wrote another in its
// stead, the old one, the new one and every place it did so. A value a save deletes, or adds with none taken out,
// changed to nothing and is none here; nor is one that became two things in two places.
import { spansOf } from "../../folder/results/excerpts.ts";
import { datesIn, sameDate, type DateIn } from "./dates.ts";
import { figuresIn, sameFigure, type FigureIn } from "./figures.ts";
import { coreOf, namesIn, type NameIn } from "./names.ts";
import type { Place } from "./places.ts";
import { versionRecords, type VersionRecord } from "./records.ts";
import { versionIn, type VersionIn } from "./version.ts";

export type Value = DateIn | FigureIn | NameIn | VersionIn;

export interface Pair {
  readonly was: Value;
  readonly now: Value;
  /** The place as it was and as it is. */
  readonly before: Place;
  readonly after: Place;
  /** A name whole, with the words the old and the new share. */
  readonly whole?: string;
}

export interface Change {
  readonly was: Value;
  readonly now: Value;
  readonly pairs: readonly Pair[];
  /** The new row of a record of versions that gives the new value, where no place the document stamps itself in does. */
  readonly row?: Place;
}

/** A text longer than this, or longer than this many times rewritten, is not read word by word. */
const LONG = 20_000;

export const sameValue = (a: Value, b: Value): boolean =>
  a.k === "date" && b.k === "date"
    ? sameDate(a, b)
    : a.k === "figure" && b.k === "figure"
      ? sameFigure(a, b)
      : a.k === b.k && a.text === b.text;

type Span = readonly [from: number, to: number];
const meets = (v: Value, [from, to]: Span): boolean => v.at < to && v.at + v.text.length > from;
/** Whether a name stands in the span or beside it, as one whose word went leaves nothing between. */
const touches = (v: Value, [from, to]: Span): boolean => v.at <= to && v.at + v.text.length >= from;

/** So many other words of a stretch are new beside a name in it, and the sentence is another one. */
const REWRITTEN = 2;
/** Whether it may be no name but a sentence's first word, "Why we started" for "Tanner Row today": one word, at the start
 *  of a text or a sentence, whose next words are new as well. */
function isOpening(v: Value, text: string, [from, to]: Span): boolean {
  if (/[ \u00a0]/u.test(v.text) || !/(?:^|[.!?:|“"(])\s*$/u.test(text.slice(0, v.at))) return false;
  const beside = `${text.slice(from, v.at)} ${text.slice(v.at + v.text.length, to)}`;
  return (beside.match(/[\p{L}\p{N}]+/gu) ?? []).length >= REWRITTEN;
}

const counted = (text: string): Value[] => [...datesIn(text), ...figuresIn(text)].sort((a, b) => a.at - b.at);

function pairsIn(before: Place, after: Place): Pair[] {
  if (before.text.length + after.text.length > LONG) return [];
  const [stamp, stamps] = [versionIn(before), versionIn(after)];
  const [had, has] = [counted(before.text), counted(after.text)];
  const [called, calls] = [namesIn(before.text), namesIn(after.text)];
  const out: Pair[] =
    stamp === null || stamps === null || stamp.text === stamps.text ? [] : [{ was: stamp, now: stamps, before, after }];
  const seen = new Set<Value>();
  for (const { was, now } of spansOf(before.text, after.text)) {
    const [a, b] = [had.filter((v) => meets(v, was)), has.filter((v) => meets(v, now))];
    if (a.length === b.length && a.every((v, i) => v.k === b[i]?.k))
      a.forEach((v, i) => {
        const to = b[i];
        if (to !== undefined && !sameValue(v, to) && !seen.has(v)) out.push({ was: v, now: to, before, after });
        seen.add(v);
      });
    if (a.length + b.length > 0) continue;
    const [[old, ...olds], [next, ...nexts]] = [
      called.filter((v) => touches(v, was)),
      calls.filter((v) => touches(v, now)),
    ];
    if (old === undefined || next === undefined || olds.length + nexts.length > 0 || seen.has(old)) continue;
    seen.add(old);
    if (isOpening(old, before.text, was) || isOpening(next, after.text, now)) continue;
    const core = coreOf(old.text, next.text);
    if (core !== null)
      out.push({ was: { ...old, text: core.was }, now: { ...next, text: core.now }, before, after, whole: old.text });
  }
  return out;
}

/** Of a value's pairs, the most that went to one new value, where nearly all did; none where they parted. */
function settled(pairs: readonly Pair[]): readonly Pair[] {
  const by: Pair[][] = [];
  for (const p of pairs) {
    const same = by.find((g) => g[0] !== undefined && sameValue(g[0].now, p.now));
    if (same === undefined) by.push([p]);
    else same.push(p);
  }
  const most = by.reduce<Pair[]>((a, g) => (g.length > a.length ? g : a), []);
  return most.length * 3 >= pairs.length * 2 ? most : [];
}

/** Every value the save changed, `before` and `after` the file's places on either side of it. */
export function changesOf(before: readonly Place[], after: readonly Place[]): Change[] {
  const had = new Map(before.map((p) => [p.id, p]));
  const pairs = after.flatMap((p) => {
    const was = had.get(p.id);
    return was === undefined || was.text === p.text ? [] : pairsIn(was, p);
  });
  const by: Pair[][] = [];
  for (const p of pairs) {
    const same = by.find((g) => g[0] !== undefined && sameValue(g[0].was, p.was));
    if (same === undefined) by.push([p]);
    else same.push(p);
  }
  return by.flatMap((g): Change[] => {
    const kept = settled(g);
    // The fullest form of each: a date with its year, over one without.
    const fullest = (side: "was" | "now"): Value | undefined =>
      kept.map((p) => p[side]).sort((a, b) => weight(b) - weight(a))[0];
    const [was, now] = [fullest("was"), fullest("now")];
    return was === undefined || now === undefined ? [] : [{ was, now, pairs: kept }];
  });
}

/** The version and the day a record's new row takes over from the row that was its newest. */
function grown(was: VersionRecord, now: VersionRecord): Change[] {
  if (was.ids.has(now.newest.place.id)) return [];
  const pair = { before: was.newest.place, after: now.newest.place };
  const row = now.newest.place;
  const [v, next, day, later] = [was.newest.version, now.newest.version, was.newest.day, now.newest.day];
  const version = (text: string): VersionIn => ({ k: "version", text, at: 0 });
  const values: readonly (readonly [Value | null, Value | null])[] = [
    [v === null ? null : version(v), next === null ? null : version(next)],
    [day, later],
  ];
  return values.flatMap(([a, b]) =>
    a === null || b === null || sameValue(a, b) ? [] : [{ was: a, now: b, pairs: [{ was: a, now: b, ...pair }], row }],
  );
}

/** The same record in another state of the file. */
export const sameRecord = (all: readonly VersionRecord[], r: VersionRecord): VersionRecord | undefined =>
  all.find((x) => [...x.ids].some((id) => r.ids.has(id)));

/** What the new rows of the records take over, each record's from its own newest. */
export const grownIn = (had: readonly VersionRecord[], has: readonly VersionRecord[]): Change[] =>
  has.flatMap((now) => {
    const was = sameRecord(had, now);
    return was === undefined ? [] : grown(was, now);
  });

const weight = (v: Value): number =>
  v.k === "date" ? (v.days[0]?.y == null ? 0 : 2) + (v.days.length === 1 ? 1 : 0) : v.text.length;
