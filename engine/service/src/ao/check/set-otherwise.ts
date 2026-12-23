// What a person set otherwise by hand, where no line of the text tells of it: a thing that stays and says something else,
// as a note worded anew, a link that leads elsewhere or a picture in the place of another; and what a sheet, a row, a
// slide or a page is set to, as hidden.
import type { Lines, State } from "./lines.ts";
import { cut, isNote, thingSaid, type Holding, type Thing, type ThingKind } from "./things.ts";

const WORDS = 90;
const quoted = (t: string): string => `"${cut(t.replace(/\s+/gu, " ").trim(), WORDS)}"`;
/** What is told of a thing that says something else now, after its name; by the kinds a person sets. */
const SAYS: Readonly<Partial<Record<ThingKind, (now: Thing) => string>>> = {
  note: (t) => `is now ${quoted(t.words)}`,
  comment: (t) => `is now ${quoted(t.words)}`,
  picture: () => "is another picture now",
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
/** By what a thing is known whatever it says: where it stands, and the words of one that has a value beside them. */
const placeOf = (t: Thing): string => [t.kind, t.home, t.place, NAMED.has(t.kind) && t.words !== t.same ? t.words : ""].join("|");
/** What reads other cells is as it was where the cells moved. */
const REFERENCE = /\$?\b[A-Z]{1,3}\$?\d{1,7}\b/gu;
const unmoved = (t: string): string => t.replace(REFERENCE, "@");

/** The things that stay and say something else now, a line each. One that stands elsewhere as it was is only moved. */
function changedThings(was: Holding, now: Holding, shifted: boolean): string[] {
  const [olds, news] = [was, now].map((h) => h.things.filter((t) => SAYS[t.kind] !== undefined && known(t)));
  if (olds === undefined || news === undefined) return [];
  const [had, has] = [olds, news].map((ts) => new Set(ts.map(valueOf)));
  const [left, put] = [Map.groupBy(olds.filter((t) => has?.has(valueOf(t)) !== true), placeOf), Map.groupBy(news.filter((t) => had?.has(valueOf(t)) !== true), placeOf)];
  return [...left].flatMap(([place, [o, ...others]]): string[] => {
    const [n, ...more] = put.get(place) ?? [];
    if (o === undefined || n === undefined || others.length > 0 || more.length > 0) return [];
    if (shifted && unmoved(valueOf(o)) === unmoved(valueOf(n))) return [];
    return [`${thingSaid(o)} ${SAYS[o.kind]?.(n) ?? ""}`];
  });
}

/** Notes that were resolved, opened again or answered. */
function talkedOf(was: Holding, now: Holding): string[] {
  const alone = (h: Holding): ReadonlyMap<string, Thing> =>
    new Map([...Map.groupBy(h.things.filter((t) => isNote(t) && t.words !== ""), (t) => `${t.home} ${t.words}`)].flatMap(([k, [t, ...more]]) => (t === undefined || more.length > 0 ? [] : [[k, t] as const])));
  const olds = alone(was);
  return [...alone(now)].flatMap(([k, n]) => {
    const o = olds.get(k);
    if (o === undefined) return [];
    const answers = (n.answers ?? []).filter((a) => a !== "" && o.answers?.includes(a) !== true);
    return [
      ...(o.answers === undefined ? [] : answers.map((a) => `${thingSaid(n)} is answered: ${quoted(a)}`)),
      ...(o.resolved === undefined || n.resolved === undefined || o.resolved === n.resolved ? [] : [`${thingSaid(n)} is ${n.resolved ? "resolved" : "open again"} now`]),
    ];
  });
}

/** Rows and the like named one by one; past this many they are counted. */
const EACH = 6;
/** What is set otherwise on the parts that stay; what several of one part are now, in one line. */
function changedStates(olds: readonly State[], news: readonly State[], same: ReadonlyMap<unknown, unknown>): string[] {
  const place = (of: unknown, key: string): string => `${ids.get(of) ?? ""} ${key}`;
  const ids = new Map([...same.values()].map((of, k) => [of, k] as const));
  const had = new Map(olds.flatMap((s) => (same.has(s.of) ? [[place(same.get(s.of), s.key), s] as const] : [])));
  const apart = news.flatMap((n) => {
    const o = ids.has(n.of) ? had.get(place(n.of, n.key)) : undefined;
    return o === undefined || o.is === n.is ? [] : [{ ...n, at: n.key === "name" ? o.at : n.at }];
  });
  return [...Map.groupBy(apart, (s) => (s.each === undefined ? s : `${ids.get(s.of) ?? ""} ${s.is}`)).values()].flatMap((ss): string[] => {
    const [s] = ss;
    if (s === undefined) return [];
    if (s.each === undefined) return [`${s.at} ${s.is}`];
    const named = ss.slice(0, EACH).map((x) => x.each ?? "").join(", ");
    return [`${s.at}: ${ss.length === 1 ? "row" : "rows"} ${named}${ss.length > EACH ? ` and ${ss.length - EACH} more` : ""} ${ss.length === 1 ? s.is : s.is.replace(/^is /u, "are ")}`];
  });
}

/** What `b` is set to otherwise than `a`, a line each. `shifted`: whether rows or columns of it stand elsewhere. */
export function setOtherwise<R>(kind: Lines<R>, a: R, b: R, shifted: boolean): string[] {
  const [was, now] = kind.held(a, b);
  return [...changedStates(kind.states(a), kind.states(b), kind.same(a, b)), ...changedThings(was, now, shifted), ...talkedOf(was, now)];
}
