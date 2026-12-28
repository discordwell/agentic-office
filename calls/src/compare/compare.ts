// compare: what two files differ in, line by line, whoever made one of the other. Lines are paired by what they read and
// by Word's id of them (pair.ts); a pair differs where its words, its look or its tracked changes do. For a file that
// `change` gave back the list is the one `change` gave, but for which edit asked for what.
import { DEFAULTS, keyOf, pairLines, styleLooks, turnsOf, turnsSaid, viewOf, type Item, type Look, type Turn } from "@agentic-office/service/core";
import { giveWay } from "@agentic-office/contracts/turns";
import { lineBefore, orderOf, toldChanges, type SaidChange } from "../changes.ts";
import { commentChanges, commentedLines, commentPairs } from "../comments.ts";
import { openedFile } from "../file.ts";
import { placed, unsectioned, unworded, type Laid, type Layout } from "../layout.ts";
import { lastPageRevisions, newRevisions } from "../revisions.ts";
import { drawingLines, drawnOtherwise } from "../objects/drawn.ts";
import { itemTurns } from "../repeats.ts";
import { linesOf } from "../session.ts";
import type { Note, Pending, Refusal, Refused, Renamed, WordChange, WordCompared } from "../types.ts";
import { among, lastPageChange, PAGE, stylesBeside, styleTurns, type StyleTurns } from "./beside.ts";
import { cutsBetween } from "./cuts.ts";
import { byHand, habitsOf, NO_HABITS, rebuilt, ownAnew, writtenAnewBy } from "./habits.ts";
import { standing, toldMoves } from "./moves.ts";
import { numbersBetween } from "./numbers.ts";
import { struckBetween, struckRenamed, struckTold } from "./struck.ts";
import { deciderOf, freshIn, revisionsKept, tracks, wordsWith } from "./pending.ts";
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
  return { at, kind, words, markup, of, id: u.line.para, before: were === null ? null : were(u), fields: u.names.some((name) => /^fld:~|~\d+$/u.test(name)) ? null : u.names.join("|"), ...(apart.has(u.line.line) ? { alone: true } : {}) };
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
/** As pairsOf, for a call, which gives way before and after. */
export async function paired(before: Layout, after: Layout): Promise<Pairs> {
  for (const x of [before, after]) {
    unitsOf(x);
    await giveWay();
  }
  const pairs = pairsOf(before, after);
  await giveWay();
  return pairs;
}
/**
 * The lines of page heads that are one: those of the part of one name first, by all that tells lines apart, and only then
 * those of a part that one file alone has, as where Word numbered them anew. A header for some pages that says what the
 * one for all pages does is no other place of that.
 */
function headsPaired(xs: readonly Unit[], ys: readonly Unit[], item: (u: Unit) => Item): (readonly [number, number])[] {
  const of = (some: readonly Unit[]): Map<string, Unit[]> => {
    const out = new Map<string, Unit[]>();
    for (const u of some) out.set(u.line.partName, [...(out.get(u.line.partName) ?? []), u]);
    return out;
  };
  const [partsX, partsY] = [of(xs), of(ys)];
  const out: (readonly [number, number])[] = [];
  for (const [name, some] of partsX) {
    const others = partsY.get(name);
    if (others === undefined) continue;
    const among = (units: readonly Unit[]): Item[] => units.map((u, at) => ({ ...item(u), at, of: units.findIndex((t) => t.at === u.of) }));
    for (const [i, j] of pairLines(among(some), among(others)).of) out.push([some[i]?.at ?? 0, others[j]?.at ?? 0]);
  }
  const free = new Set([...partsY].flatMap(([name, some]) => (partsX.has(name) ? [] : some)));
  for (const [name, some] of partsX)
    for (const x of partsY.has(name) ? [] : some) {
      const y = [...free].find((u) => unsectioned(u.line.text) === unsectioned(x.line.text));
      if (y === undefined) continue;
      free.delete(y);
      out.push([x.at, y.at]);
    }
  return out;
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
  // A line without a name of its own is known by a comment on it, however short it is.
  const named = new Map(commentedLines(before, after).flatMap(([x, y], k) => (x.para !== null && y.para !== null ? [] : [x, y].map((l) => [l, `comment ${String(k)}`] as const))));
  for (const part of new Set([...a.keys(), ...b.keys()])) {
    const [xs, ys] = [a.get(part) ?? [], b.get(part) ?? []];
    for (const u of [...xs, ...ys]) units.set(u.line, u);
    const [atX, atY] = [xs, ys].map((some) => new Map(some.map((u) => [u.line.line as string, u.at] as const)));
    const told = known.flatMap(([x, y]) => {
      const [i, j] = [atX?.get(x), atY?.get(y)];
      return i === undefined || j === undefined ? [] : [[i, j] as const];
    });
    if ((part === "header" || part === "footer") && known.length === 0) told.push(...headsPaired(xs, ys, (u) => itemOf(null, apart)(u)));
    const cuts = part === "body" && known.length + apart.size === 0 ? cutsBetween(xs, ys) : null;
    if (cuts !== null) told.push(...cuts.told);
    const item = (were: ((u: Unit) => string) | null) => (u: Unit): Item => ({ ...itemOf(were, apart)(u), ...(named.has(u.line) ? { id: named.get(u.line) ?? null } : {}), ...(cuts?.apart.has(u) === true ? { alone: true as const } : {}) });
    const p = pairLines(xs.map(item(wereA)), ys.map(item(wereB)), told);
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

/** What comes with another style: the values that the two styles differ in, each as its file has it. */
type Restyled = (was: string | undefined, now: string | undefined) => readonly Turn[];
function restyledBetween(before: Layout, after: Layout): Restyled {
  let looks: readonly ReadonlyMap<string, Look>[] | null = null;
  return (was, now) => {
    looks ??= [before, after].map(({ doc }) => styleLooks(doc, viewOf(doc).wdoc));
    return turnsOf(looks[0]?.get(was ?? "") ?? new Map(), looks[1]?.get(now ?? "") ?? new Map());
  };
}

/** What two looks of one line differ in, less what the files' styles do or another style brings; of the words' looks, where they are the same. */
function lookTurns(x: UnitLook, y: UnitLook, sameWords: boolean, styles: StyleTurns, restyled: Restyled): Turn[] {
  const out: Turn[] = [];
  const add = (p: Look, q: Look, style?: readonly Turn[]): void =>
    void out.push(...turnsOf(p, q).filter((t) => ![...(style ?? []), ...(styles.get(DEFAULTS) ?? [])].some((s) => s.name === t.name && s.was === t.was && s.now === t.now)));
  if (x.own.length === y.own.length) x.own.forEach((p, k) => add(p, y.own[k] ?? new Map()));
  if (x.paras.length !== y.paras.length) return out;
  x.paras.forEach((p, k) => {
    const q = y.paras[k];
    if (q === undefined) return;
    const [a, b] = [p.own.get("style"), q.own.get("style")];
    const style = a === b ? styles.get(a ?? "") : restyled(a, b);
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

/** Of what a rewritten file's styles say otherwise, what every line of the style shows: programs move values about. */
function shown(styles: StyleTurns, lines: ReadonlyMap<Laid, readonly Turn[]>, { was, units }: Pairs): StyleTurns {
  const of = new Map<string, (readonly Turn[])[]>();
  for (const now of was.keys()) {
    const body = units.get(now)?.blocks[0]?.body;
    if (body?.k === "text") of.set(body.style, [...(of.get(body.style) ?? []), lines.get(now) ?? []]);
  }
  const all = (name: string, t: Turn): boolean => {
    const some = of.get(name) ?? [];
    return some.length > 0 && some.every((turns) => turns.some((x) => x.name === t.name && x.was === t.was && x.now === t.now));
  };
  return new Map([...styles].map(([name, turns]) => [name, name === DEFAULTS ? [] : turns.filter((t) => all(name, t))] as const));
}

/** What each line of the newer file that was one of the older looks like otherwise. */
function turnsBetween(before: Layout, after: Layout, { was, units }: Pairs, styles: StyleTurns): Map<Laid, readonly Turn[]> {
  const out = new Map<Laid, readonly Turn[]>();
  const meaning = sameMeaning(before, after);
  const restyled = restyledBetween(before, after);
  for (const [now, old] of was) {
    const [x, y] = [units.get(old), units.get(now)];
    if (x === undefined || y === undefined || (meaning && alike(x, y))) continue;
    const [p, q] = [lookOf(before, x), lookOf(after, y)];
    if (sameLook(p, q)) continue;
    const turns = lookTurns(p, q, x.words === y.words, styles, restyled);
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
  /** The newer file was written whole by another program. */
  readonly anew: boolean;
  /** What each style's look is otherwise, by its name. */
  readonly styles: StyleTurns;
}
const BREAK = "⟦page break⟧";
/** `changes` without a new page that is said in another way: by a break at the end of a line, or by the look of the next line. */
function withoutSamePage(changes: readonly SaidChange[]): SaidChange[] {
  const same = new Set<SaidChange>();
  for (const c of changes) {
    if (c.kind !== "text" || c.was === null || c.now === null || c.revisions.length > 0) continue;
    const turn = c.was === `${c.now}${BREAK}` ? "page break before off → on" : c.now === `${c.was}${BREAK}` ? "page break before on → off" : null;
    const next = turn === null ? undefined : changes.find((x) => x.kind === "format" && x.what === turn && x.revisions.length === 0 && x.partName === c.partName && x.at === (c.at ?? -2) + 1 && x.oldAt === (c.oldAt ?? -2) + 1);
    if (next !== undefined) same.add(c).add(next);
  }
  return same.size === 0 ? [...changes] : changes.filter((c) => !same.has(c));
}

/** `known`: what is known to be a program's doing before the two are looked at. */
export function changesBetween(before: Layout, after: Layout, all: Pairs, known: (t: Turn) => boolean = () => false): Difference {
  const pairs = standing(all);
  const { was, nowOf, units } = pairs;
  const program = writtenAnewBy(before, after, pairs);
  const defined = styleTurns(before, after);
  const styles = program === null || ownAnew(before, after) ? defined : shown(defined, turnsBetween(before, after, pairs, new Map()), pairs);
  const found = turnsBetween(before, after, pairs, styles);
  const habits = program === null ? NO_HABITS : habitsOf(found, before, after, pairs, program);
  // What the pictures and charts of a line show otherwise, whichever way the file writes them.
  const drawings = new Map<Laid, string>();
  for (const l of drawingLines(after)) {
    const old = was.get(l);
    const what = old === undefined ? null : drawnOtherwise(before, old, after, l);
    if (what !== null) drawings.set(l, what);
  }
  for (const [l, what] of itemTurns(before, after, was)) drawings.set(l, [drawings.get(l), what].filter((x) => x !== undefined).join(" · "));
  // An object that floats has a line of its own, and its paragraph's line shows nothing of it.
  const other = (l: Laid): boolean => (found.get(l) ?? []).length > 0 || units.get(l)?.words !== units.get(was.get(l) as Laid)?.words;
  const floats = new Set([...found].some(([, some]) => some.some(ofObject)) ? [...was.keys()].flatMap((l) => (l.kind === "opaque" && other(l) ? [`${l.scope} ${l.el}`] : [])) : []);
  const beside = (l: Laid): boolean => l.kind !== "opaque" && floats.has(`${l.scope} ${l.el}`) && !drawings.has(l);
  const turns = new Map([...found].map(([l, some]) => [l, some.filter((t) => !habits.is(t) && !known(t) && !(ofObject(t) && beside(l)))] as const));
  const gone = before.lines.filter((l) => !nowOf.has(l));
  const kept = revisionsKept(before, after);
  const revisions = tracks(after) ? newRevisions(before, after, was, gone, true, kept.there) : new Map<Laid, number[]>();
  const ofPage = lastPageRevisions(after, revisions);
  const looksSame = (l: Laid): boolean => {
    const [p, q] = [units.get(l), units.get(nowOf.get(l) as Laid)];
    return p !== undefined && q !== undefined && sameLook(lookOf(before, p), lookOf(after, q));
  };
  const decider = deciderOf(before, nowOf, after, kept.gone.size === 0 ? [] : after.lines.filter((l) => !was.has(l)), looksSame);
  // A change that took lines away is told by what became of them, and any other by the words of the line it is on.
  const struck = struckBetween(before, after, pairs);
  const decide = (l: Laid, p: Pending): Decision["kind"] => struck.decided(p) ?? decider(l, p);
  const news = new Set(after.lines);
  const isSame = (x: Laid, y: Laid): boolean => units.get(x)?.words === units.get(y)?.words;
  const comments = commentChanges(before, after, { nowOf: all.nowOf, ids: commentPairs(before, after, all.nowOf), isSame });
  const built = new Set<SaidChange>();
  const order = orderOf(before, after, nowOf);
  const changes = order.flatMap((l): SaidChange[] => {
    const isGone = !news.has(l);
    const old = isGone ? l : was.get(l);
    if (!isGone && old !== undefined && old.pending.length === 0 && !comments.has(l) && !turns.has(l) && !drawings.has(l) && !revisions.has(l) && units.get(old)?.words === units.get(l)?.words) return [];
    const now = isGone ? null : l;
    const place = {
      ...placed(l, old),
      ...(old === undefined ? { after: lineBefore(after, l) } : {}),
      was: old?.text ?? null,
      now: now?.text ?? null,
    };
    const decisions = (old?.pending ?? []).flatMap((pending): Decision[] =>
      old !== undefined && pending.id.split("+").every((id) => kept.gone.has(id)) ? [{ pending, kind: decide(old, pending) }] : [],
    );
    const decided = decisions.map((d): SaidChange => ({ kind: d.kind, ...place, revisions: d.pending.id.split("+").map(Number) }));
    const some = turns.get(l) ?? [];
    const drawn = drawings.get(l) ?? null;
    const own = ownKind(old, now, pairs, decisions, revisions.has(l), some, drawn, program !== null);
    decided.push(...(comments.get(l) ?? []));
    if (own === null) return decided;
    const change: SaidChange = { kind: own.kind, ...place, ...(own.what === undefined ? {} : { what: own.what }), revisions: revisions.get(l) ?? [] };
    if (program !== null && (rebuilt(units.get(l)) || (old !== undefined && rebuilt(units.get(old))))) built.add(change);
    return [change, ...decided];
  });
  const own = new Map([...styles].map(([name, some]) => [name, program === null ? some : some.filter(byHand)] as const));
  const page = lastPageChange(before, after);
  const ofNoLine = [...(page === null && ofPage.length === 0 ? [] : [{ ...(page ?? PAGE), revisions: ofPage }]), ...stylesBeside(before, after, own, program === null).map((s) => s.change)];
  // What a program builds anew from the rest is nobody's change, if it wrote the whole file.
  const told = toldMoves(withoutSamePage(built.size === 0 ? changes : changes.filter((c) => !built.has(c))), all);
  const numbers = numbersBetween(before, after, all, told);
  const restarted = [...numbers.turned].flatMap(([l, what]): SaidChange[] => {
    const old = was.get(l);
    if (old === undefined || told.some((c) => c.line === l.line)) return [];
    return [{ kind: "format", ...placed(l, old), was: old.text, now: l.text, what, revisions: [] }];
  });
  const contents: Note | null =
    program === null || built.size === 0 ? null : { code: "contents_anew", line: null, said: `${program} wrote the table of contents or an index its own way: what its lines have otherwise is not among the changes.` };
  const notes = [habits.note, numbers.note, contents].filter((x) => x !== null);
  return { changes: toldChanges(struckTold(among(told, [...restarted, ...ofNoLine], after), struck, order, pairs)), notes, habit: habits.is, anew: program !== null, styles: own };
}

/** Whether a turn is of a picture or a chart, which `drawnOtherwise` says better. */
const ofDrawing = ({ name, was, now }: Turn): boolean => /^~(?:the (?:picture|chart)|cut of the picture)$/u.test(name) || (name === "size" && / × /u.test(`${was}${now}`));

/** Whether a turn is of an object at all: how it is drawn, where it floats, what it says to one who cannot see it. */
const ofObject = (t: Turn): boolean => ofDrawing(t) || ["alt text", "turned", "~fill or line of the object", "~place on the page", "~look of the words in it"].includes(t.name);

/** What a line's own change is, beside the pending ones decided on it; null for none. */
function ownKind(
  old: Laid | undefined,
  now: Laid | null,
  { units }: Pairs,
  decisions: readonly Decision[],
  revised: boolean,
  turns: readonly Turn[],
  drawn: string | null,
  anew: boolean,
): { readonly kind: WordChange["kind"]; readonly what?: string } | null {
  if (old === undefined) return { kind: "added" };
  const x = units.get(old);
  const rejected = new Set(decisions.filter((d) => d.kind === "rejected").flatMap((d) => d.pending.id.split("+")));
  // A line whose move was refused is back where it was: gone from here, and there again.
  const isBack = decisions.some((d) => d.kind === "rejected" && d.pending.kind === "move");
  if (now === null) return x !== undefined && rejected.size > 0 && !isBack && wordsWith(x, rejected) === "" ? null : { kind: "removed" };
  const y = units.get(now);
  if (x === undefined || y === undefined) return null;
  const [p, q] = rejected.size === 0 ? [x.words, y.words] : [wordsWith(x, rejected), wordsWith(y, new Set())];
  // A program that writes the file anew may drop the spaces at the end of a line or a cell.
  const even = (s: string): string => s.replace(/\s+/gu, " ").replace(/ ?([\u0001\u0002]|$) ?/gu, "$1");
  const same = p === q || (anew && even(p) === even(q));
  const said = [drawn, turnsSaid(drawn === null ? turns : turns.filter((t) => !ofDrawing(t)))].filter((x) => x !== null && x !== "").join(" · ");
  const what = said === "" ? {} : { what: said };
  if (x.kind !== "table" && x.kind !== "pages" && !same) return { kind: unworded(old.text) === unworded(now.text) ? "format" : "text", ...what };
  if (decisions.length > 0) return null;
  if (turns.length === 0 && drawn === null) return revised ? { kind: "format" } : null;
  return { kind: x.kind === "pages" ? "pages" : "format", ...what };
}

/** A file laid out as its lines. */
export async function laidOut(file: Uint8Array): Promise<LaidOut> {
  const opened = await openedFile(file);
  return opened.ok ? { ok: true, layout: await linesOf(opened.file) } : opened;
}
export type LaidOut = { readonly ok: true; readonly layout: Layout } | { readonly ok: false; readonly refused: Refusal };

/** The lines that the newer file calls otherwise. */
export const renamedIn = ({ was }: Pairs): Renamed[] => [...was].flatMap(([now, old]) => (now.line === old.line ? [] : [{ from: old.line, to: now.line }]));

/** What `now` has otherwise than `old`. */
export async function compareWord(old: Uint8Array, now: Uint8Array): Promise<WordCompared | Refused> {
  const a = await laidOut(old);
  const b = await laidOut(now);
  const refused = [
    ...(a.ok ? [] : [{ ...a.refused, said: `The older file: ${a.refused.said}` }]),
    ...(b.ok ? [] : [{ ...b.refused, said: `The newer file: ${b.refused.said}` }]),
  ];
  if (!a.ok || !b.ok) return { ok: false, refused };
  await giveWay();
  const pairs = await paired(a.layout, b.layout);
  const { changes, notes } = changesBetween(a.layout, b.layout, pairs);
  await giveWay();
  const stood = standing(pairs);
  return { ok: true, format: "word", changes, renamed: [...renamedIn(pairs), ...struckRenamed(a.layout, b.layout, pairs, struckBetween(a.layout, b.layout, stood))], notes };
}
