// What a person set otherwise by hand, where no line of the text tells of it: a thing that stays and says something else,
// as a note worded anew, a link that leads elsewhere or a picture in the place of another; and what a sheet, a row, a
// slide or a page is set to, as hidden.
import type { Lines, State } from "./lines.ts";
import { placesOfThing } from "./put-in-lost.ts";
import { cut, isNote, thingSaid, thingsSaid, type Holding, type Thing, type ThingKind } from "./things.ts";

const WORDS = 90;
/** What one version sets a part or a thing to, and by what that is known in it. */
interface Setting {
  readonly of: unknown;
  readonly what: string;
  readonly is: string;
}
interface Told {
  /** The part it is told of; "" where the words name it. */
  readonly at: string;
  readonly seen: string;
  /** The number of the row, where those set alike are told together. */
  readonly each?: string | undefined;
}
/** Something set otherwise in the later of two versions: how that is told, and how it is where the old setting is back. */
export interface Apart {
  readonly was: Setting;
  readonly now: Setting;
  readonly said: Told;
  readonly back: Told;
  /** The places it is of, as a check that finds the same names them too. */
  readonly places: readonly string[];
}
/** As it was before: "is hidden now" is "is hidden again". */
const again = (now: string): string => (now === ANOTHER ? "is the old picture again" : `${now.replace(/^is now /u, "is ").replace(/ now$/u, "")} again`);
const ANOTHER = "is another picture now";

const quoted = (t: string): string => `"${cut(t.replace(/\s+/gu, " ").trim(), WORDS)}"`;
/** What is told of a thing that says something else now, after its name; by the kinds a person sets. */
const SAYS: Readonly<Partial<Record<ThingKind, (now: Thing) => string>>> = {
  note: (t) => `is now ${quoted(t.words)}`,
  comment: (t) => `is now ${quoted(t.words)}`,
  picture: () => ANOTHER,
  link: (t) => `leads to ${cut(t.same, WORDS)} now`,
  name: (t) => `is ${cut(t.says ?? "", WORDS)} now`,
  "drop-down": (t) => `offers ${cut(t.says ?? "", WORDS)} now`,
  "input rule": (t) => `is now ${quoted(t.says ?? "")}`,
  "colour rule": (t) => `is now ${quoted(t.says ?? "")}`,
  "form field": (t) => `says ${quoted(t.says ?? "")} now`,
};

/** Those that their own words name, whatever they are set to. */
const NAMED: ReadonlySet<ThingKind> = new Set(["link", "name", "form field"]);
/** Whether what it says is known: a picture whose bytes were not read goes by its name, which tells nothing of it. */
const known = (t: Thing): boolean => (t.kind === "picture" ? /^\d+:\d+$/u.test(t.same) : t.kind !== "form field" || t.says !== undefined);
/** What it says, less the slash that one program puts after an address and another leaves out. */
const valueOf = (t: Thing): string => `${t.kind} ${(t.says ?? t.same).replace(/\/$/u, "")}`;
/** The words of a thing that has a value beside them, by which it is known whatever it says; none for another. */
const nameOf = (t: Thing): string => (NAMED.has(t.kind) && t.words !== t.same ? t.words : "");
const placeOf = (t: Thing): string => [t.kind, t.home, t.place, nameOf(t)].join("|");
/** What reads other cells is as it was where the cells moved. */
const REFERENCE = /\$?\b[A-Z]{1,3}\$?\d{1,7}\b/gu;
const unmoved = (t: string): string => t.replace(REFERENCE, "@");

const thingApart = (o: Thing, n: Thing, what: string, [was, now]: readonly [string, string], [is, had]: readonly [string, string]): Apart => ({
  ...{ was: { of: null, what, is: was }, now: { of: null, what, is: now }, places: placesOfThing(n) },
  ...{ said: { at: "", seen: `${thingSaid(o)} ${is}` }, back: { at: n.home, seen: `${thingsSaid(n.kind, [n])} ${again(had)}` } },
});
/** The things that stay and say something else now. One that stands elsewhere as it was is only moved. */
function changedThings(was: Holding, now: Holding, shifted: boolean): Apart[] {
  const [olds, news] = [was, now].map((h) => h.things.filter((t) => SAYS[t.kind] !== undefined && known(t)));
  if (olds === undefined || news === undefined) return [];
  const [had, has] = [olds, news].map((ts) => new Set(ts.map(valueOf)));
  const [left, put] = [Map.groupBy(olds.filter((t) => has?.has(valueOf(t)) !== true), placeOf), Map.groupBy(news.filter((t) => had?.has(valueOf(t)) !== true), placeOf)];
  return [...left].flatMap(([place, [o, ...others]]): Apart[] => {
    const [n, ...more] = put.get(place) ?? [];
    if (o === undefined || n === undefined || others.length > 0 || more.length > 0) return [];
    if (shifted && unmoved(valueOf(o)) === unmoved(valueOf(n))) return [];
    const says = (t: Thing): string => SAYS[t.kind]?.(t) ?? "";
    return [thingApart(o, n, [o.kind, o.place, nameOf(o)].join("|"), [valueOf(o), valueOf(n)], [says(n), says(o)])];
  });
}

const less = (all: readonly string[], those: readonly string[]): string[] => all.filter((a) => !those.includes(a));
/** Notes that were resolved, opened again or answered. */
function talkedOf(was: Holding, now: Holding): Apart[] {
  const alone = (h: Holding): ReadonlyMap<string, Thing> =>
    new Map([...Map.groupBy(h.things.filter((t) => isNote(t) && t.words !== ""), (t) => `${t.home} ${t.words}`)].flatMap(([k, [t, ...more]]) => (t === undefined || more.length > 0 ? [] : [[k, t] as const])));
  const olds = alone(was);
  return [...alone(now)].flatMap(([k, n]) => {
    const o = olds.get(k);
    if (o === undefined) return [];
    const [had, has] = [o, n].map((t) => (t.answers ?? []).filter((a) => a !== "")) as [string[], string[]];
    const answered = (a: string, isNew: boolean): Apart => {
      const [stands, not] = [`is answered: ${quoted(a)}`, `is without the answer ${quoted(a)} now`];
      return thingApart(n, n, `answer ${n.words} ${a}`, isNew ? ["", a] : [a, ""], isNew ? [stands, not] : [not, stands]);
    };
    return [
      ...(o.answers === undefined || n.answers === undefined ? [] : [...less(has, had).map((a) => answered(a, true)), ...less(had, has).map((a) => answered(a, false))]),
      ...(o.resolved === undefined || n.resolved === undefined || o.resolved === n.resolved ? [] : [thingApart(n, n, `resolved ${n.words}`, [String(o.resolved), String(n.resolved)], [`is ${n.resolved ? "resolved" : "open again"} now`, `is ${o.resolved ? "resolved" : "open"} now`])]),
    ];
  });
}

/** Rows and the like named one by one; past this many they are counted. */
const EACH = 6;
/** What is set otherwise on the parts that stay. */
function changedStates(olds: readonly State[], news: readonly State[], same: ReadonlyMap<unknown, unknown>): Apart[] {
  const had = Map.groupBy(olds.filter((s) => same.has(s.of)), (s) => same.get(s.of));
  const by = new Map([...had].map(([of, states]) => [of, new Map(states.map((s) => [s.key, s] as const))] as const));
  return news.flatMap((n): Apart[] => {
    const o = by.get(n.of)?.get(n.key);
    if (o === undefined || o.is === n.is) return [];
    const [was, now] = [o, n].map(({ of, key: what, is }): Setting => ({ of, what, is })) as [Setting, Setting];
    const said = n.each === undefined ? { at: "", seen: `${n.key === "name" ? o.at : n.at} ${n.is}` } : { at: n.at, seen: n.is, each: n.each };
    return [{ was, now, said, back: { at: n.at, seen: `${n.each === undefined ? "it " : ""}${again(o.is)}`, each: n.each }, places: [] }];
  });
}

/** What is told, the rows of one part that are set alike in one: each with what it is told of. */
function together<T>(all: readonly T[], told: (one: T) => Told): { readonly at: string; readonly seen: string; readonly of: readonly T[] }[] {
  return [...Map.groupBy(all, (x) => (told(x).each === undefined ? x : `${told(x).at} ${told(x).seen}`)).values()].flatMap((of) => {
    const rows = of.flatMap((x) => told(x).each ?? []);
    const [one] = of.map(told);
    if (one === undefined) return [];
    if (rows.length === 0) return [{ at: one.at, seen: one.seen, of }];
    const named = `${rows.slice(0, EACH).join(", ")}${rows.length > EACH ? ` and ${rows.length - EACH} more` : ""}`;
    return [{ at: one.at, seen: rows.length === 1 ? `row ${named} ${one.seen}` : `rows ${named} ${one.seen.replace(/^is /u, "are ")}`, of }];
  });
}

/** What `b` is set to otherwise than `a`. `shifted`: whether rows or columns of it stand elsewhere. */
export function setOtherwise<R>(kind: Lines<R>, a: R, b: R, shifted: boolean): Apart[] {
  const [was, now] = kind.held(a, b);
  return [...changedStates(kind.states(a), kind.states(b), kind.same(a, b)), ...changedThings(was, now, shifted), ...talkedOf(was, now)];
}
/** What is set otherwise, a line each. */
export const setSaid = (all: readonly Apart[]): string[] => together(all, (x) => x.said).map(({ at, seen }) => (at === "" ? seen : `${at}: ${seen}`));

/** Which of `made`, set otherwise from a first version to a second, `after`, what a third is set to otherwise than the second, sets back. */
export function setBack(made: readonly Apart[], after: readonly Apart[]): { readonly at: string; readonly seen: string; readonly places: readonly string[] }[] {
  const isBack = (x: Apart): boolean => after.some((y) => y.was.of === x.now.of && y.was.what === x.now.what && y.was.is === x.now.is && y.now.is === x.was.is);
  return together(made.filter(isBack), (x) => x.back).map(({ at, seen, of }) => ({ at, seen, places: of.flatMap((x) => x.places) }));
}
