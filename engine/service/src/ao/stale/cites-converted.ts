// Citations turned from numbers into authors and years, or the other way: each place has to cite the works it cited.
// "[2,5]" becomes "(Tern & Alder, 2019; Heron, 2021)", and a script that knows a work by its first author alone puts in
// all that the author wrote, or leaves one out. The two lists of works tell which number is which name, by their titles.
import type { Place } from "./places.ts";

export interface MisCited {
  readonly place: Place;
  readonly at: number;
  readonly shows: string;
  /** What the place cited, "[2,5]". */
  readonly was: string;
  /** Works it cites now and did not, and works it cited and does not, each by its name in the list that has names. */
  readonly more: readonly string[];
  readonly less: readonly string[];
}

const LIST = /^\s*(?:\d+\.?\s+)?(?:list of )?(?:references|bibliography|literature(?: cited)?|works cited|sources|literatur(?:verzeichnis)?|quellen(?:verzeichnis)?|références|bibliographie)\s*:?\s*$/iu;
const NUMBERED = /^\s*\[(\d{1,3})\]\s*(\S.*)$/su;
const BY_NAME = /^\s*(\p{Lu}[^()]{1,220}?)[.,]?\s*\(?((?:19|20)\d\d[a-z]?)(?:,[^)]{1,30})?\)?[.,:]\s*(\S.*)$/su;
const GROUP = /\[(\d{1,3}(?:\s*[,;–-]\s*\d{1,3})*)\]/gu;
const YEAR = /(?<![\d/])(?:19|20)\d\d[a-z]?(?![\d/\p{L}])/gu;
/** Works a list holds at least, the share of its title's words that two entries have in common, and how far a year stands from its author, at most. */
const [FEW, SAME, REACH] = [3, 0.75, 160];

interface Entry {
  readonly id: string;
  readonly words: ReadonlySet<string>;
  readonly name: { readonly first: string; readonly year: string } | null;
}
const wordsOf = (text: string): Set<string> => new Set((text.replace(/https?:\S+|doi:\S+/giu, " ").toLowerCase().match(/\p{L}{4,}/gu) ?? []));

/** The works listed under the last heading of that kind, all of one style; [] where there is no such list. */
function listOf(places: readonly Place[]): { readonly entries: readonly Entry[]; readonly from: number } | null {
  const from = places.findLastIndex((p) => p.kind === "head" && LIST.test(p.text));
  if (from < 0) return null;
  const after = places.slice(from + 1);
  const to = after.findIndex((p) => p.kind === "head");
  const own = (to < 0 ? after : after.slice(0, to)).filter((p) => p.kind === "line" && p.text.trim() !== "");
  const entries = own.flatMap((p): Entry[] => {
    const n = NUMBERED.exec(p.text);
    if (n !== null) return [{ id: n[1] ?? "", words: wordsOf(n[2] ?? ""), name: null }];
    const [, authors = "", year = ""] = BY_NAME.exec(p.text) ?? [];
    const first = authors.split(",")[0]?.trim() ?? "";
    return first === "" ? [] : [{ id: `${first} ${year}`, words: wordsOf(p.text), name: { first, year } }];
  });
  const named = entries.filter((e) => e.name !== null).length;
  return entries.length < FEW || (named !== 0 && named !== entries.length) || new Set(entries.map((e) => e.id)).size !== entries.length ? null : { entries, from };
}

/** Which entry of one list is which of the other: that whose words it shares most, and no second as much. */
function pairsOf(a: readonly Entry[], b: readonly Entry[]): Map<string, string> {
  const shared = (x: Entry, y: Entry): number => [...x.words].filter((w) => y.words.has(w)).length / Math.max(1, Math.min(x.words.size, y.words.size));
  return new Map(
    a.flatMap((x) => {
      const [best, next] = b.map((y) => ({ y, by: shared(x, y) })).toSorted((p, q) => q.by - p.by);
      return best === undefined || best.by < SAME || (next !== undefined && next.by >= best.by) ? [] : [[x.id, best.y.id] as const];
    }),
  );
}

interface Cites {
  readonly ids: ReadonlySet<string>;
  readonly at: number;
  readonly shows: string;
  /** Where each work is cited, for the brackets round it. */
  readonly each: ReadonlyMap<string, number>;
}
/** The brackets that hold a place of a text, with what is in them. */
function bracketsAt(text: string, at: number): { readonly at: number; readonly shows: string } | null {
  const [open, close] = [Math.max(text.lastIndexOf("(", at), text.lastIndexOf("[", at)), text.slice(at).search(/[)\]]/u)];
  return open < 0 || close < 0 || /[)\]]/u.test(text.slice(open, at)) ? null : { at: open, shows: text.slice(open, at + close + 1) };
}
function byNumber(text: string): Cites | null {
  const groups = [...text.matchAll(GROUP)];
  const ids = groups.flatMap((g) =>
    (g[1] ?? "").split(/[,;]/u).flatMap((part) => {
      const [low = 0, high = low] = part.split(/[–-]/u).map(Number);
      return high < low || high - low > 40 ? [] : Array.from({ length: high - low + 1 }, (_, k) => String(low + k));
    }),
  );
  return groups[0] === undefined ? null : { ids: new Set(ids), at: groups[0].index, shows: groups.map((g) => g[0]).join(", "), each: new Map(ids.map((id) => [id, groups.find((g) => (g[1] ?? "").split(/\D+/u).includes(id))?.index ?? groups[0]?.index ?? 0])) };
}
function byName(text: string, entries: readonly Entry[]): Cites | null {
  const found = [...text.matchAll(YEAR)].flatMap((m) => {
    const before = text.slice(Math.max(0, m.index - REACH), m.index);
    const [near] = entries.flatMap((e) => (e.name?.year === m[0] ? [{ e, at: before.lastIndexOf(e.name.first) }] : [])).filter((x) => x.at >= 0).toSorted((a, b) => b.at - a.at);
    return near === undefined ? [] : [{ id: near.e.id, year: m.index, from: Math.max(0, m.index - REACH) + near.at, to: m.index + m[0].length }];
  });
  const [first, last] = [found[0], found.at(-1)];
  return first === undefined || last === undefined ? null : { ids: new Set(found.map((f) => f.id)), at: first.from, shows: text.slice(first.from, last.to), each: new Map(found.map((f) => [f.id, f.year])) };
}

export function misCited(before: readonly Place[], after: readonly Place[]): MisCited[] {
  const [old, now] = [listOf(before), listOf(after)];
  if (old === null || now === null || (old.entries[0]?.name === null) === (now.entries[0]?.name === null)) return [];
  const toNumbers = now.entries[0]?.name === null;
  const pairs = pairsOf(old.entries, now.entries);
  // Lists that are not one and the same tell nothing of a single place.
  if (pairs.size < old.entries.length || new Set(pairs.values()).size !== pairs.size) return [];
  const back = new Map([...pairs].map(([a, b]) => [b, a]));
  const olds = new Map(before.slice(0, old.from).map((p) => [p.id, p.text]));
  const read = (text: string, list: readonly Entry[], numbers: boolean): Cites | null => (numbers ? byNumber(text) : byName(text, list));
  return after.slice(0, now.from).flatMap((place): MisCited[] => {
    const then = olds.get(place.id);
    if (then === undefined || then === place.text) return [];
    const [was, is] = [read(then, old.entries, !toNumbers), read(place.text, now.entries, toNumbers)];
    if (was === null || is === null || read(place.text, old.entries, !toNumbers) !== null) return [];
    const nameOf = (a: string): string => (toNumbers ? a : (pairs.get(a) ?? a));
    const wanted = new Set([...was.ids].flatMap((id) => pairs.get(id) ?? []));
    // A work that the old list has not was put in by the work itself.
    const more = [...is.ids].filter((id) => !wanted.has(id) && back.has(id)).map((id) => back.get(id) ?? "");
    const less = [...was.ids].filter((id) => pairs.has(id) && !is.ids.has(pairs.get(id) ?? ""));
    const said = (ids: readonly string[]): string[] => ids.map((a) => (toNumbers ? `${a} (${`[${pairs.get(a) ?? ""}]`})` : `${nameOf(a)} (it was [${a}])`));
    if (more.length + less.length === 0) return [];
    const at = [...is.ids].find((id) => more.includes(back.get(id) ?? ""));
    const shown = at === undefined ? null : bracketsAt(place.text, is.each.get(at) ?? 0);
    return [{ place, at: shown?.at ?? is.at, shows: shown?.shows ?? is.shows, was: was.shows, more: said(more), less: said(less) }];
  });
}
