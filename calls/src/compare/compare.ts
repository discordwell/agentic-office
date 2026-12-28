// compare: what two files differ in, line by line, whoever made one of the other. Lines are paired by what they read and
// by Word's id of them (pair.ts); a pair differs where its words, its look or its tracked changes do. For a file that
// `change` gave back the list is the one `change` gave, but for which edit asked for what.
import { DEFAULTS, keyOf, pairLines, turnsOf, turnsSaid, type Item, type Look, type Turn } from "@agentic-office/service/core";
import { lineBefore, orderOf, toldChanges, type SaidChange } from "../changes.ts";
import { openedFile } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import { newRevisions } from "../revisions.ts";
import { linesOf } from "../session.ts";
import type { Note, Pending, Refusal, Refused, WordChange, WordCompared } from "../types.ts";
import { among, changesBeside, styleTurns, type StyleTurns } from "./beside.ts";
import { byHand, habitsOf, NO_HABITS, writtenAnewBy } from "./habits.ts";
import { standing, toldMoves } from "./moves.ts";
import { numbersBetween } from "./numbers.ts";
import { deciderOf, freshIn, revisionsKept, wordsWith } from "./pending.ts";
import { alike, lookOf, sameMeaning, unitsOf, type Unit, type UnitLook } from "./units.ts";

/** Two files' lines, each with what it is in the other. */
export interface Pairs {
  /** The older file's line that each of the newer one was, and the other way. */
  readonly was: ReadonlyMap<Laid, Laid>;
  readonly nowOf: ReadonlyMap<Laid, Laid>;
  /** The newer file's lines that stand elsewhere than they did. */
  readonly moved: ReadonlySet<Laid>;
  readonly units: ReadonlyMap<Laid, Unit>;
}

/** `were`: how a line read before what is tracked in only one of the files. */
const itemOf = (were: ((u: Unit) => string) | null, apart: ReadonlySet<string>) => (u: Unit): Item => {
  const { at, kind, words, markup, of } = u;
  return { at, kind, words, markup, of, id: u.line.para, before: were === null ? null : were(u), ...(apart.has(u.line.line) ? { alone: true } : {}) };
};

/** `known`: lines of the two that are one, by their names; `apart`: lines that are none of the other file's. */
export function pairsOf(before: Layout, after: Layout, known: readonly (readonly [string, string])[] = [], apart: ReadonlySet<string> = new Set()): Pairs {
  if (known.length + apart.size > 0) return pairsIn(before, after, known, apart);
  const held = kept.get(before) ?? new WeakMap<Layout, Pairs>();
  kept.set(before, held);
  const pairs = held.get(after) ?? pairsIn(before, after, known, apart);
  held.set(after, pairs);
  return pairs;
}
/** The pairs of two files that are held open, by the older one. */
const kept = new WeakMap<Layout, WeakMap<Layout, Pairs>>();
function pairsIn(before: Layout, after: Layout, known: readonly (readonly [string, string])[], apart: ReadonlySet<string>): Pairs {
  const [was, nowOf, moved] = [new Map<Laid, Laid>(), new Map<Laid, Laid>(), new Set<Laid>()];
  const units = new Map<Laid, Unit>();
  const [a, b] = [unitsOf(before), unitsOf(after)];
  const { there, gone } = revisionsKept(before, after);
  const fresh = freshIn(after, there);
  const [wereA, wereB] = fresh.size + gone.size === 0 ? [null, null] : [(u: Unit) => wordsWith(u, gone), (u: Unit) => wordsWith(u, fresh)];
  for (const part of new Set([...a.keys(), ...b.keys()])) {
    const [xs, ys] = [a.get(part) ?? [], b.get(part) ?? []];
    for (const u of [...xs, ...ys]) units.set(u.line, u);
    const [atX, atY] = [xs, ys].map((some) => new Map(some.map((u) => [u.line.line as string, u.at] as const)));
    const told = known.flatMap(([x, y]) => {
      const [i, j] = [atX?.get(x), atY?.get(y)];
      return i === undefined || j === undefined ? [] : [[i, j] as const];
    });
    const p = pairLines(xs.map(itemOf(wereA, apart)), ys.map(itemOf(wereB, apart)), told);
    for (const [i, j] of p.of) {
      const [x, y] = [xs[i]?.line, ys[j]?.line];
      if (x === undefined || y === undefined) continue;
      was.set(y, x);
      nowOf.set(x, y);
      // Notes and page heads stand where their marks and sections do.
      if (part === "body" && p.moved.has(i)) moved.add(y);
    }
  }
  return { was, nowOf, moved, units };
}

const sameLook = (x: UnitLook, y: UnitLook): boolean => {
  const all = ({ own, paras }: UnitLook): string =>
    [...own.map(keyOf), ...paras.map((p) => [keyOf(p.own), ...p.words.map((w) => `${keyOf(w.look)}\u0002${w.words}`)].join("\u0003"))].join("\u0004");
  return all(x) === all(y);
};

/** What two looks of one line differ in, less what the files' styles do; of the words' looks, where they are the same. */
function lookTurns(x: UnitLook, y: UnitLook, sameWords: boolean, styles: StyleTurns): Turn[] {
  const byStyle = (name: string | undefined, t: Turn): boolean =>
    [...(styles.get(name ?? "") ?? []), ...(styles.get(DEFAULTS) ?? [])].some((s) => s.name === t.name && s.was === t.was && s.now === t.now);
  const out: Turn[] = [];
  const add = (p: Look, q: Look, style?: string): void => void out.push(...turnsOf(p, q).filter((t) => !byStyle(style, t)));
  if (x.own.length === y.own.length) x.own.forEach((p, k) => add(p, y.own[k] ?? new Map()));
  if (x.paras.length !== y.paras.length) return out;
  x.paras.forEach((p, k) => {
    const q = y.paras[k];
    if (q === undefined) return;
    const style = p.own.get("style") === q.own.get("style") ? p.own.get("style") : undefined;
    add(p.own, q.own, style);
    if (!sameWords) return;
    // The stretches of both, cut where either begins a new one.
    let [i, j, usedI, usedJ] = [0, 0, 0, 0];
    while (i < p.words.length && j < q.words.length) {
      const [s, t] = [p.words[i], q.words[j]];
      if (s === undefined || t === undefined) break;
      if (s.words.trim() !== "" || t.words.trim() !== "") add(s.look, t.look, style);
      const step = Math.min(s.words.length - usedI, t.words.length - usedJ);
      [usedI, usedJ] = [usedI + step, usedJ + step];
      if (usedI >= s.words.length) [i, usedI] = [i + 1, 0];
      if (usedJ >= t.words.length) [j, usedJ] = [j + 1, 0];
    }
  });
  return out;
}

/** What each line of the newer file that was one of the older looks like otherwise. */
function turnsBetween(before: Layout, after: Layout, { was, units }: Pairs, styles: StyleTurns): Map<Laid, readonly Turn[]> {
  const out = new Map<Laid, readonly Turn[]>();
  const meaning = sameMeaning(before, after);
  for (const [now, old] of was) {
    const [x, y] = [units.get(old), units.get(now)];
    if (x === undefined || y === undefined || (meaning && alike(x, y))) continue;
    const [p, q] = [lookOf(before, x), lookOf(after, y)];
    if (sameLook(p, q)) continue;
    const turns = lookTurns(p, q, x.words === y.words, styles);
    if (turns.length > 0) out.set(now, turns);
  }
  return out;
}

/** A pending change of the older file that the newer one has no more, and which way it was decided. */
interface Decision {
  readonly pending: Pending;
  readonly kind: "accepted" | "rejected";
}

export interface Difference {
  readonly changes: WordChange[];
  readonly notes: Note[];
  /** What the program that wrote the newer file did all through (habits.ts). */
  readonly habit: (t: Turn) => boolean;
  /** What each style's look is otherwise, by its name. */
  readonly styles: StyleTurns;
}
export function changesBetween(before: Layout, after: Layout, all: Pairs): Difference {
  const pairs = standing(all);
  const { was, nowOf, units } = pairs;
  const styles = styleTurns(before, after);
  const program = writtenAnewBy(before, after, pairs);
  const found = turnsBetween(before, after, pairs, styles);
  const habits = program === null ? NO_HABITS : habitsOf(found, before, after, pairs, program);
  const turns = new Map([...found].map(([l, some]) => [l, some.filter((t) => !habits.is(t))] as const));
  const gone = before.lines.filter((l) => !nowOf.has(l));
  const kept = revisionsKept(before, after);
  const revisions = newRevisions(before, after, was, gone, true, kept.there);
  const looksSame = (l: Laid): boolean => {
    const [p, q] = [units.get(l), units.get(nowOf.get(l) as Laid)];
    return p !== undefined && q !== undefined && sameLook(lookOf(before, p), lookOf(after, q));
  };
  const decide = deciderOf(before, nowOf, after, kept.gone.size === 0 ? [] : after.lines.filter((l) => !was.has(l)), looksSame);
  const news = new Set(after.lines);
  const changes = orderOf(before, after, nowOf).flatMap((l): SaidChange[] => {
    const isGone = !news.has(l);
    const old = isGone ? l : was.get(l);
    const now = isGone ? null : l;
    const place = {
      part: l.part,
      line: l.line,
      para: l.para,
      oldLine: old?.line ?? null,
      oldPara: old?.para ?? null,
      ...(old === undefined ? { after: lineBefore(after, l) } : {}),
      was: old?.text ?? null,
      now: now?.text ?? null,
    };
    const decisions = (old?.pending ?? []).flatMap((pending): Decision[] =>
      old !== undefined && pending.id.split("+").every((id) => kept.gone.has(id)) ? [{ pending, kind: decide(old, pending) }] : [],
    );
    const decided = decisions.map((d) => ({ kind: d.kind, ...place, revisions: d.pending.id.split("+").map(Number) }));
    const own = ownKind(old, now, pairs, decisions, revisions.has(l), turns.get(l) ?? [], program !== null);
    if (own === null) return decided;
    return [{ kind: own.kind, ...place, ...(own.what === undefined ? {} : { what: own.what }), revisions: revisions.get(l) ?? [] }, ...decided];
  });
  const own = new Map([...styles].map(([name, some]) => [name, program === null ? some : some.filter(byHand)] as const));
  const beside = changesBeside(before, after, all, own);
  const told = toldMoves(changes, all);
  const numbers = numbersBetween(before, after, all, told);
  const restarted = [...numbers.turned].flatMap(([l, what]): SaidChange[] => {
    const old = was.get(l);
    if (old === undefined || told.some((c) => c.line === l.line)) return [];
    const { part, line, para, text } = l;
    return [{ kind: "format", part, line, para, oldLine: old.line, oldPara: old.para, was: old.text, now: text, what, revisions: [] }];
  });
  const notes = [habits.note, numbers.note].filter((x) => x !== null);
  return { changes: toldChanges(among(told, [...restarted, ...beside], after)), notes, habit: habits.is, styles: own };
}

/** What a line's own change is, beside the pending ones decided on it; null for none. */
function ownKind(
  old: Laid | undefined,
  now: Laid | null,
  { units }: Pairs,
  decisions: readonly Decision[],
  revised: boolean,
  turns: readonly Turn[],
  anew: boolean,
): { readonly kind: WordChange["kind"]; readonly what?: string } | null {
  if (old === undefined) return { kind: "added" };
  const x = units.get(old);
  const rejected = new Set(decisions.filter((d) => d.kind === "rejected").flatMap((d) => d.pending.id.split("+")));
  if (now === null) return x !== undefined && rejected.size > 0 && wordsWith(x, rejected) === "" ? null : { kind: "removed" };
  const y = units.get(now);
  if (x === undefined || y === undefined) return null;
  const [p, q] = rejected.size === 0 ? [x.words, y.words] : [wordsWith(x, rejected), wordsWith(y, new Set())];
  // A program that writes the file anew may drop the spaces at a line's end.
  const same = p === q || (anew && p.replace(/\s+/gu, " ").trim() === q.replace(/\s+/gu, " ").trim());
  const said = turnsSaid(turns);
  const what = said === "" ? {} : { what: said };
  if (x.kind !== "table" && x.kind !== "pages" && !same) return { kind: old.text === now.text ? "format" : "text", ...what };
  if (decisions.length > 0) return null;
  if (turns.length === 0) return revised ? { kind: "format" } : null;
  return { kind: x.kind === "pages" ? "pages" : "format", ...what };
}

/** A file laid out as its lines. */
export async function laidOut(file: Uint8Array): Promise<{ readonly ok: true; readonly layout: Layout } | { readonly ok: false; readonly refused: Refusal }> {
  const opened = openedFile(file);
  return opened.ok ? { ok: true, layout: await linesOf(opened.file) } : opened;
}

/** What `now` has otherwise than `old`. */
export async function compareWord(old: Uint8Array, now: Uint8Array): Promise<WordCompared | Refused> {
  const [a, b] = [await laidOut(old), await laidOut(now)];
  const refused = [
    ...(a.ok ? [] : [{ ...a.refused, said: `The older file: ${a.refused.said}` }]),
    ...(b.ok ? [] : [{ ...b.refused, said: `The newer file: ${b.refused.said}` }]),
  ];
  if (!a.ok || !b.ok) return { ok: false, refused };
  const { changes, notes } = changesBetween(a.layout, b.layout, pairsOf(a.layout, b.layout));
  return { ok: true, format: "word", changes, notes };
}
