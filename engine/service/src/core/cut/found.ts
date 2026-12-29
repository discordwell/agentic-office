// The paragraphs of a cut in a file that has moved on since the cut was made. Word's id of a paragraph tells which it is;
// else its words do, with the lines beside it, which a cut keeps note of; and a line that somebody wrote anew is the one
// between the same two others. One that nothing tells is not guessed at: what was typed into it would land in another.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { hash32 } from "../anchors/mint.ts";
import { packageParts } from "../opc/index.ts";
import { attr, namedPart, readDocument, type Named } from "../wml/index.ts";
import { alike, wordsOf } from "./align.ts";
import type { Asked } from "./asked.ts";
import type { Block, Standing } from "./paste.ts";
import { oncePerPart, paragraphsIn } from "./units.ts";

/** A line of the long file near one of the cut, by which that one is found again. */
export interface LineBeside {
  readonly part: PartName;
  /** The number of its paragraph in its part, Word's id of it, and what its words come to. */
  readonly at: number;
  readonly para: string | null;
  readonly words: string;
}

interface Paragraph {
  readonly el: number;
  /** Word's id, where it is the paragraph's own for good. */
  readonly para: string | null;
  readonly text: string;
  readonly words: string;
}

/** Ids below this are counted up from 1, as some programs write them, and name no paragraph for good. */
const COUNTED = 0x10000;
export const BLANK = "";
const sumOf = (text: string): string => (text.trim() === "" ? BLANK : hash32(text).toString(36));

/** The paragraphs of a part, in its order. */
const paragraphsOf = oncePerPart((n): readonly Paragraph[] => {
  const ids = new Map<string, number>();
  const idAt = (el: number): string => (attr(n, el, "w14", "paraId") ?? "").toUpperCase();
  const all = n.name.flatMap((name, i) => (name === "w:p" ? [i] : []));
  for (const el of all) ids.set(idAt(el), (ids.get(idAt(el)) ?? 0) + 1);
  return all.map((el) => {
    const [id, text] = [idAt(el), wordsOf(n, el)];
    return { el, para: Number.parseInt(id, 16) >= COUNTED && ids.get(id) === 1 ? id : null, text, words: sumOf(text) };
  });
});

/** The words of a paragraph of a part, as a LineBeside keeps them. */
export const wordsAt = (n: Named | undefined, at: number): string | undefined => (n === undefined ? undefined : paragraphsOf(n)[at]?.words);

/** Some of the words of a text, always the same ones, by a few letters each: texts that share two thirds of theirs are alike. */
const SOME = 8;
const sketchOf = (text: string): string =>
  [...new Set(text.toLowerCase().match(/[\p{L}\p{N}\p{M}]+/gu) ?? [])]
    .map((w) => hash32(w) % 36 ** 4)
    .sort((a, b) => a - b)
    .slice(0, SOME)
    .map((h) => h.toString(36))
    .join(".");
/** How a line that is out is known when it comes back: by its words, by Word's id of its paragraph, and by some of its words. */
const keyOf = ({ words, para, text }: Pick<Paragraph, "words" | "para" | "text">): string => `${words} ${para ?? ""} ${sketchOf(text)}`;
export const keyAt = (n: Named, at: number): string => {
  const p = paragraphsOf(n)[at];
  return p === undefined ? BLANK : keyOf(p);
};
export type LineBy = "id" | "words" | "likeness";
/** The keys of all paragraphs of a part. */
export const keysOf = (n: Named): string[] => paragraphsOf(n).map(keyOf);
/** Whether two such keys are of one line: by the id, by the words, or as one of which some words were changed since. */
export function isLine(a: string, b: string, by: LineBy): boolean {
  const [[words, id = "", some = ""], [others, its, more = ""]] = [a, b].map((key) => key.split(" ")) as [string[], string[]];
  if (by === "id") return id !== "" && id === its;
  if (by === "words") return words === others;
  const [x, y] = [some, more].map((sketch) => sketch.split(".").filter((h) => h !== "")) as [string[], string[]];
  const both = x.filter((h) => y.includes(h)).length;
  return both > 1 && 3 * both >= 2 * Math.max(x.length, y.length);
}
/** Word's id in such a key. */
export const idIn = (key: string): string | null => key.split(" ")[1] || null;
export const isBlankKey = (key: string): boolean => key.split(" ")[0] === BLANK;

/** The numbers of the paragraphs that read otherwise in a part with as many of them. */
export function linesApart(was: Named | undefined, now: Named | undefined): number[] {
  if (was === undefined || now === undefined || was.t.source === now.t.source) return [];
  const before = paragraphsOf(was);
  return paragraphsOf(now).flatMap((p, at) => (p.words === before[at]?.words ? [] : [at]));
}

/** So many lines with words are kept note of on each side of a stretch of the cut, where it has few stretches, and among so many paragraphs. */
const LINES = 3;
const WITHIN = 10;
const FEW = 12;

/** The lines beside the stretches of a cut in one part of the long file. */
export function besideOf(n: Named, part: PartName, places: readonly Pick<Block, "at" | "count">[]): LineBeside[] {
  const blocks = places.filter((b) => b.count > 0);
  const all = paragraphsOf(n);
  const own = new Set(blocks.flatMap(({ at, count }) => Array.from({ length: count }, (_, k) => at + k)));
  const ends = blocks.flatMap(({ at, count }) => [...(own.has(at - 1) ? [] : [{ from: at - 1, by: -1 }]), ...(own.has(at + count) ? [] : [{ from: at + count, by: 1 }])]);
  const most = ends.length > 2 * FEW ? 1 : LINES;
  const out = new Map<number, LineBeside>();
  for (const { from, by } of ends) {
    let lines = 0;
    for (let k = 0; k < WITHIN && lines < most; k++) {
      const at = from + by * k;
      const p = all[at];
      if (p === undefined || own.has(at)) break;
      if (p.words === BLANK) continue;
      out.set(at, { part, at, para: p.para, words: p.words });
      lines++;
    }
  }
  return [...out.values()].sort((a, b) => a.at - b.at);
}

/** A paragraph as the cut or its notes of the lines beside it have it. */
interface Known {
  readonly at: number;
  readonly para: string | null;
  readonly words: string;
  /** Its words themselves, of a paragraph of the cut. */
  readonly text: string | null;
}

/** So far to either side of where it is due a line is looked for, and so like it must one be that was changed. */
const NEAR = 40;
const LIKE = 0.5;
/** So far around a line others are looked at that tell it from one that reads the same. */
const AROUND = 12;
/** So many paragraphs may have come or gone between two lines that stood so far apart. */
const LOOSE = 3;

/** Where each of these paragraphs, in their order, stands among `all`; left out where that is not told. */
function placesAmong(known: readonly Known[], all: readonly Paragraph[]): Map<Known, number> {
  const at = new Map<Known, number>();
  const used = new Set<number>();
  const likeThere = new Map<Known, boolean>();
  const take = (x: Known, j: number | undefined): void => {
    if (j === undefined || used.has(j) || at.has(x)) return;
    used.add(j);
    at.set(x, j);
  };
  const byPara = new Map(all.flatMap((p, j) => (p.para === null ? [] : [[p.para, j] as const])));
  const byWords = Map.groupBy(all.keys(), (j) => all[j]?.words ?? BLANK);
  for (const x of known) if (x.para !== null) take(x, byPara.get(x.para));
  // Where ids are kept, a paragraph with another one is another paragraph, whatever it says.
  const kept = at.size > 0;
  const another = (x: Known, j: number): boolean => kept && x.para !== null && all[j]?.para !== null;

  /** The nearest line found before and after the k-th. */
  const beside = (k: number, by: 1 | -1): Known | undefined => {
    for (let i = k + by; i >= 0 && i < known.length; i += by) if (at.has(known[i] as Known)) return known[i];
    return undefined;
  };
  const due = (k: number): number | null => {
    const x = known[k] as Known;
    const near = [beside(k, -1), beside(k, 1)].filter((y) => y !== undefined).sort((a, b) => Math.abs(a.at - x.at) - Math.abs(b.at - x.at))[0];
    return near === undefined ? null : (at.get(near) ?? 0) + x.at - near.at;
  };
  /** Whether a line of the cut stands under its old number, changed since: in a file of which nothing moved it is that one. */
  const isChanged = (y: Known, p: number): boolean => {
    if (p !== y.at || y.text === null || y.words === BLANK) return false;
    let like = likeThere.get(y);
    if (like === undefined) likeThere.set(y, (like = alike(y.text, all[p]?.text ?? "") >= LIKE));
    return like;
  };
  /** How much the lines round the k-th stand round place `j` as they stood round it. */
  const around = (k: number, j: number): number => {
    const x = known[k] as Known;
    let sum = 0;
    for (const by of [-1, 1])
      for (let i = k + by; i >= 0 && i < known.length && Math.abs((known[i] as Known).at - x.at) <= AROUND; i += by) {
        const y = known[i] as Known;
        const own = j + y.at - x.at;
        const there = (p: number): boolean => (at.has(y) ? at.get(y) === p : all[p]?.words === y.words && !used.has(p));
        const worth = y.words === BLANK ? 0.1 : 1;
        if (there(own) || (!at.has(y) && isChanged(y, own))) sum += worth;
        else if (y.words !== BLANK && Array.from({ length: 2 * LOOSE + 1 }, (_, d) => own - LOOSE + d).some((p) => Math.sign(p - j) === by && there(p))) sum += worth / 2;
      }
    return sum;
  };
  const lonely = known.length === 1;

  // Lines that read the same: those most like in what stands round them first, since each one found tells of the next.
  for (let more = true; more;) {
    more = false;
    const told = known.flatMap((x, k): { x: Known; k: number; j: number; sure: number }[] => {
      if (at.has(x)) return [];
      const own = due(k);
      const some = (byWords.get(x.words) ?? []).filter((j) => !used.has(j) && !another(x, j) && (own === null || x.words !== BLANK || Math.abs(j - own) <= NEAR));
      if (some.length === 0 || (x.words === BLANK && own === null)) return [];
      // Somebody may have changed it, and another that reads as it did stand elsewhere: what stands round its place tells.
      // Where as many read so about there as the cut and what stands round it had, none of them was changed.
      const close = some.filter((j) => Math.abs(j - (own ?? x.at)) <= LOOSE).length;
      const unchanged = x.text === null || x.words === BLANK || close >= known.filter((y) => y.words === x.words && !at.has(y)).length;
      const places = unchanged ? [] : own === null ? [x.at] : Array.from({ length: 2 * LOOSE + 1 }, (_, d) => own - LOOSE + d);
      const changed = places.filter((j) => !some.includes(j) && !used.has(j) && !another(x, j) && alike(x.text ?? "", all[j]?.text ?? "") >= LIKE);
      // One that reads as it did and stands right there is it; one far away is less so than one that was changed in its place.
      const off = (j: number): number => (own === null ? Number(!changed.includes(j)) : Math.abs(j - own) + (changed.includes(j) ? LOOSE : 0));
      const tried = [...some, ...changed].map((j) => ({ x, k, j, sure: around(k, j), off: off(j) })).sort((a, b) => b.sure - a.sure || a.off - b.off);
      const [best, next] = tried;
      // In a short file whose other lines were changed, the one line that reads so and stands about where it stood.
      const alone = tried.length === 1 && (lonely || (best !== undefined && x.words !== BLANK && Math.abs(best.j - x.at) <= LOOSE));
      if (best === undefined || (best.sure === 0 && !alone)) return [];
      return next !== undefined && next.sure === best.sure && next.off === best.off ? [] : [best];
    });
    // The lines beside the cut first, which nobody is known to have changed: each tells of the cut's.
    const sooner = told.some((t) => t.x.text === null) ? told.filter((t) => t.x.text === null) : told;
    const least = Math.min(1, Math.max(0, ...sooner.map((t) => t.sure)));
    const begun = at.size;
    for (const t of sooner.sort((a, b) => b.sure - a.sure)) {
      // What was found just now can speak against it, as the cells of one of two tables that read alike.
      if (t.sure < least || (at.size > begun && around(t.k, t.j) < least)) continue;
      const before = at.size;
      take(t.x, t.j);
      more ||= at.size > before;
    }
  }

  // A line that somebody changed stands between the same two others.
  for (const [k, x] of known.entries()) {
    if (at.has(x) || x.text === null) continue;
    const [prev, next, own] = [beside(k, -1), beside(k, 1), due(k)];
    if (own === null) {
      // Nothing that stood beside it is there any more: the line that is most like it, or the first of as many as the cut has alike.
      const like = all.flatMap((p, j) => (p.words === BLANK || used.has(j) || another(x, j) ? [] : [{ j, like: alike(x.text ?? "", p.text) }]));
      const most = Math.max(0, ...like.map((l) => l.like));
      const best = like.filter((l) => l.like === most);
      if (x.words !== BLANK && most >= LIKE && best.length <= known.filter((y) => !at.has(y) && y.words === x.words).length) take(x, best[0]?.j);
      continue;
    }
    const from = Math.max(0, own - NEAR, prev === undefined ? 0 : (at.get(prev) ?? 0) + 1);
    const to = Math.min(all.length - 1, own + NEAR, next === undefined ? all.length : (at.get(next) ?? 0) - 1);
    const some = Array.from({ length: Math.max(0, to - from + 1) }, (_, i) => from + i).filter((j) => !used.has(j) && !another(x, j));
    const [best] = some.map((j) => ({ j, like: alike(x.text ?? "", all[j]?.text ?? "") })).sort((a, b) => b.like - a.like || Math.abs(a.j - own) - Math.abs(b.j - own));
    if (best === undefined) continue;
    const alone = from === to && prev?.at === x.at - 1 && next?.at === x.at + 1;
    if (alone || (x.words !== BLANK && best.like >= LIKE)) take(x, best.j);
  }
  return at;
}

/**
 * Before which paragraph a line that is gone stood, whose number was `own`, or what a change took out before it (`gone` 0),
 * as far from the lines found nearest to it as then; null where none is found.
 */
function spotOf(own: number, gone: 0 | 1, known: readonly Known[], at: ReadonlyMap<Known, number>): number | null {
  const [prev, next] = [known.findLast((y) => y.at < own && at.has(y)), known.find((y) => y.at >= own + gone && at.has(y))];
  // The cut's own lines between that are gone too take no place.
  const lost = (from: number, to: number): number => known.filter((y) => y.text !== null && !at.has(y) && y.at > from && y.at < to && y.at !== own).length;
  const after = prev === undefined ? null : (at.get(prev) ?? 0) + own - prev.at - lost(prev.at, own);
  const before = next === undefined ? null : (at.get(next) ?? 0) - (next.at - own - gone) + lost(own - 1 + gone, next.at);
  if (prev === undefined || next === undefined || after === null || before === null) return after ?? (before === null ? null : Math.max(0, before));
  const near = own - prev.at <= next.at - own ? after : before;
  return Math.min(Math.max(near, (at.get(prev) ?? 0) + 1), at.get(next) ?? 0);
}

/** A block of the cut with what of it the long file has now, and its words. */
export interface FoundBlock {
  readonly asked: readonly Asked[];
  readonly words: string;
  /** Where it stood, of one that is not there any more and that somebody wrote in since, or that a change took out before. */
  readonly spot: Pick<Block, "part" | "at" | "gone"> | null;
  /** Where it is now, of an empty line whose words were deleted in the cut, and which these were. */
  readonly emptied?: Pick<Block, "part" | "at" | "gone">;
  /** Where a line is now that is only shown. */
  readonly shown?: Pick<Block, "part" | "at">;
  /** Somebody wrote in it since, and nothing tells where it stood. */
  readonly lost: boolean;
}

/** The words of the paragraphs that `theirs` has more than the cut, with these, of those it has fewer, and how many blank ones it has more. */
function changedIn(theirs: OpenDocument, small: OpenDocument): { readonly came: ReadonlySet<string>; readonly paragraphs: readonly Paragraph[]; readonly went: ReadonlySet<string>; readonly blanks: number } {
  const all = (doc: OpenDocument): Paragraph[] => packageParts(doc).flatMap(({ name }) => {
    const n = namedPart(doc, name);
    return n === null ? [] : paragraphsOf(n);
  });
  const more = new Map<string, number>();
  for (const [doc, by] of [[theirs, 1], [small, -1]] as const) for (const { words } of all(doc)) if (words !== BLANK) more.set(words, (more.get(words) ?? 0) + by);
  const some = (sign: 1 | -1): ReadonlySet<string> => new Set([...more].flatMap(([words, n]) => (Math.sign(n) === sign ? [words] : [])));
  const came = some(1);
  const blank = (doc: OpenDocument): number => all(doc).filter((p) => p.words === BLANK).length;
  return { came, paragraphs: all(theirs).filter((p) => came.has(p.words)), went: some(-1), blanks: blank(theirs) - blank(small) };
}

const xmlRoot = (n: Named): string => n.name[n.t.root] ?? "";

/** What the blocks of a cut, and the lines beside it, are in `long` now. `small`: the cut, which `stood` so in the file as it was; `theirs`: what somebody made of it. */
export function foundIn(small: OpenDocument, stood: Standing, long: OpenDocument, theirs: OpenDocument): { readonly blocks: readonly FoundBlock[]; readonly beside: readonly LineBeside[] } {
  const { blocks, beside, renamed } = stood;
  const ownPart = (part: PartName): PartName => (renamed.find((r) => r.what === "part" && r.of === part)?.cut ?? part) as PartName;
  const paraNow = new Map(renamed.flatMap((r) => (r.what === "para" ? [[r.cut, r.of] as const] : [])));
  const stories = readDocument(long).stories;
  const out = new Map<Block, FoundBlock>();
  const besideNow: LineBeside[] = [];
  let edits: ReturnType<typeof changedIn> | null = null;
  const edited = (): ReturnType<typeof changedIn> => (edits ??= changedIn(theirs, small));
  for (const [part, own] of Map.groupBy(blocks, (b) => b.part)) {
    const c = namedPart(small, ownPart(part));
    if (c === null) continue;
    const mine = paragraphsOf(c);
    const of = new Map<Known, Block>();
    const known = beside.filter((x) => x.part === part).map((x): Known => ({ ...x, text: null }));
    for (const b of own)
      for (let k = 0; k < b.count; k++) {
        const p = mine[b.cutAt + k];
        if (p === undefined) continue;
        const x: Known = { at: b.at + k, para: p.para === null ? null : (paraNow.get(p.para) ?? p.para), words: p.words, text: p.text };
        known.push(x);
        of.set(x, b);
      }
    known.sort((a, b) => a.at - b.at);
    // A program that writes the file anew may number its headers and footers otherwise.
    const parts = packageParts(long).flatMap(({ name }) => {
      const n = namedPart(long, name);
      return n !== null && xmlRoot(n) === xmlRoot(c) ? [{ name, n }] : [];
    });
    const tried = parts.map(({ name, n }) => ({ name, n, at: placesAmong(known, paragraphsOf(n)) }));
    const [best] = tried.sort((a, b) => b.at.size - a.at.size || Number(b.name === part) - Number(a.name === part));
    const scope = stories.find((s) => s.part === best?.name)?.scope;
    if (best === undefined || scope === undefined) continue;
    const there = paragraphsOf(best.n);
    const taken = new Set(best.at.values());
    for (const [x, at] of best.at) if (x.text === null) besideNow.push({ part: best.name, at, para: x.para, words: x.words });
    /** Lines that `theirs` has new and the long file has already, before or after a place in it: they come once. */
    const came = (at: number): Asked[] =>
      [-1, 1].flatMap((by) => {
        const some: Asked[] = [];
        let blanks = 0;
        const from = by < 0 ? at - 1 : at;
        let j = from;
        for (let k = 0; j >= 0 && j < there.length && !taken.has(j) && k < AROUND; j += by, k++) {
          const p = there[j];
          if (p === undefined) break;
          if (p.words === BLANK) blanks++;
          if (edited().came.has(p.words)) some.push({ scope, el: p.el });
        }
        // Blank lines are known by their number alone: more than there were between the same two lines.
        const [near, far] = [from - by, j].map((place) => [...best.at].find(([, own]) => own === place)?.[0]);
        const were = near === undefined || far === undefined ? blanks : Math.abs(far.at - near.at) - 1;
        const more = Math.min(blanks - were, edited().blanks);
        for (let i = from, left = more; left > 0 && i !== j; i += by) {
          const p = there[i];
          if (p?.words !== BLANK) continue;
          some.push({ scope, el: p.el });
          left--;
        }
        return some;
      });
    /** The other parts of a line that somebody cut in several since: beside each other, they read as it did. */
    const partsOf = (x: Known, at: number): Asked[] => {
      const bare = (text = ""): string => text.replace(/\s+/gu, "");
      const whole = bare(x.text ?? "");
      const isFree = (j: number): boolean => there[j] !== undefined && !taken.has(j) && Math.abs(j - at) <= AROUND;
      let read = bare(there[at]?.text);
      if (read === "" || read.length >= whole.length) return [];
      for (let from = at; whole.includes(read); read = bare(there[--from]?.text) + read) {
        let to = at;
        for (let on = read; on.length < whole.length && isFree(to + 1); ) if ((on += bare(there[++to]?.text)) === whole) return there.slice(from, to + 1).flatMap(({ el }, k) => (from + k === at ? [] : [{ scope, el }]));
        if (read === whole) return there.slice(from, at).map(({ el }) => ({ scope, el }));
        if (!isFree(from - 1)) break;
      }
      return [];
    };
    /** What `theirs` made of some lines of the cut, by the words of its paragraphs. */
    const typedInto = (lines: readonly Paragraph[]): string[] => {
      const like = edited().paragraphs.filter((p) => lines.some((x) => (x.para !== null && x.para === p.para) || alike(x.text, p.text) >= LIKE));
      return (like.length > 0 ? like : edited().paragraphs).map(keyOf);
    };
    for (const b of own) {
      if (b.count === 0) {
        // What was taken out before stood between the same two lines.
        const at = spotOf(b.at, 0, known, best.at);
        out.set(b, { asked: at === null ? [] : came(at), words: "", spot: at === null ? null : { part: best.name, at, gone: b.gone ?? [] }, lost: at === null && edited().came.size > 0 });
        continue;
      }
      const first = mine[b.cutAt]?.el ?? -1;
      const up = heldBy(c, first, b.count);
      const asked = [...of].flatMap(([x, block]): Asked[] => {
        const at = block === b ? best.at.get(x) : undefined;
        const el = there[at ?? -1]?.el;
        return at === undefined || el === undefined ? [] : [{ scope, el: climbed(best.n, el, up) }, ...partsOf(x, at), ...came(at), ...came(at + 1)];
      });
      const itsAt = b.count === 1 && b.gone !== undefined ? [...of].flatMap(([x, block]) => (block === b ? (best.at.get(x) ?? []) : []))[0] : undefined;
      const shownAt = b.shown === true ? [...of].flatMap(([x, block]) => (block === b ? (best.at.get(x) ?? []) : []))[0] : undefined;
      const emptied = itsAt === undefined || there[itsAt]?.words !== BLANK ? {} : { emptied: { part: best.name, at: itsAt, gone: b.gone ?? [] } };
      const [begins] = [...of].flatMap(([x, block]) => (block === b ? [x] : []));
      const typed = (): boolean => edited().came.size > 0 && mine.slice(b.cutAt, b.cutAt + b.count).some((x) => edited().went.has(x.words));
      const wrote = asked.length === 0 && typed();
      const stood = !wrote || begins === undefined ? null : spotOf(begins.at, 1, known, best.at);
      if (stood !== null) asked.push(...came(stood));
      out.set(b, { asked, words: b.shown === true ? "" : Array.from({ length: b.count }, (_, k) => mine[b.cutAt + k]?.text ?? "").join(" ").trim(), spot: stood === null || asked.length > 0 ? null : { part: best.name, at: stood, gone: typedInto(mine.slice(b.cutAt, b.cutAt + b.count)) }, lost: wrote && stood === null, ...emptied, ...(shownAt === undefined ? {} : { shown: { part: best.name, at: shownAt } }) });
    }
  }
  return { blocks: blocks.map((b) => out.get(b) ?? { asked: [], words: "", spot: null, lost: true }), beside: besideNow };
}

/**
 * The controls that a block of so many paragraphs has whole, by their names, from its first paragraph outwards; one that
 * has no more than a paragraph or a table is told by that.
 */
function heldBy(n: Named, first: number, count: number): string[] {
  const out: string[] = [];
  let had = 1;
  for (let el = n.t.parent[first] ?? -1; el >= 0; el = n.t.parent[el] ?? -1) {
    const [name, has] = [n.name[el] ?? "", paragraphsIn(n, el)];
    if (has > count) break;
    if (name === "w:sdt" && has > had) out.push(name);
    if (name === "w:tbl" || name === "w:sdt") had = has;
  }
  return out;
}

/** The outermost of these round an element, which are named from inside out. */
function climbed(n: Named, from: number, names: readonly string[]): number {
  let at = from;
  for (const name of names) {
    let up = n.t.parent[at] ?? -1;
    while (up >= 0 && n.name[up] !== name) up = n.t.parent[up] ?? -1;
    if (up < 0) return at;
    at = up;
  }
  return at;
}
