// Which page of one state of a file is which page of another. A page has no name that every program keeps, so it is
// known by what it prints: its streams as they stand in the file, else its words, else its place among the rest.
import { digest } from "@agentic-office/crypto/keyless";
import { blackDrawn } from "@agentic-office/service/core/pdf/black";
import { arrayOf, dictOf, refOf, type ObjectDoc, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { pageTree, resolve, type PageNode } from "@agentic-office/service/core/pdf/read";
import type { Box } from "../types.ts";
import type { Read } from "./open.ts";
import type { PdfLine } from "./types.ts";

/** A page as it is known again. */
export interface Face {
  /** The page's object in the file. */
  readonly key: string;
  /** The streams it is drawn from; two pages with one print show the same. */
  readonly print: string;
  readonly words: readonly string[];
}

export interface PagesPaired {
  /** For each page of the new file, from 0, the one of the old file that it is; null for one that was put in. */
  readonly was: readonly (number | null)[];
  /** The pages of the new file that are drawn from the same streams as before. */
  readonly alike: ReadonlySet<number>;
  /** Those that stand in another order among the rest than they did: as few as say it all. */
  readonly moved: ReadonlySet<number>;
  /** The black boxes that pages of the new file have, by their place from 0, and the old ones had not. */
  readonly black?: ReadonlyMap<number, readonly Box[]>;
  /** The black boxes that the old ones had, and these pages have not. */
  readonly bared?: ReadonlyMap<number, readonly Box[]>;
}

/** Every page is the one that it was, and prints what it printed. */
export function asTheyWere(count: number): PagesPaired {
  const all = Array.from({ length: count }, (_, i) => i);
  return { was: all, alike: new Set(all), moved: new Set() };
}

/** The pages paired, with what is blacked out on each. */
export function withBlack(pages: PagesPaired, old: Read, now: Read): PagesPaired {
  const nodes = new Map([old, now].map((r) => [r, pageTree(r.doc)] as const));
  const boxes = (read: Read, i: number | null): Box[] => {
    const node = nodes.get(read)?.[i ?? -1];
    const drawn = [...(read.model.pages[i ?? -1]?.darkBoxes ?? []).map((b) => b.rect), ...(node === undefined ? [] : blackDrawn(read.doc, node))];
    return drawn.map((r) => [r.x0, r.top, r.x1 - r.x0, r.bottom - r.top] as const);
  };
  /** By the place of the pages from 0, the boxes that one of the two states has and the other has not. */
  const alone = (of: (i: number | null, j: number) => readonly [has: Box[], other: Box[]]): Map<number, Box[]> =>
    new Map(pages.was.flatMap((i, j) => {
      const [has, other] = pages.alike.has(j) ? [[], []] : of(i, j);
      const only = has.filter((b) => !other.some((h) => h.every((v, n) => Math.abs(v - (b[n] ?? 0)) < 0.5)));
      return only.length === 0 ? [] : [[j, only] as const];
    }));
  const black = alone((i, j) => [boxes(now, j), boxes(old, i)]);
  const bared = alone((i, j) => [boxes(old, i), boxes(now, j)]);
  return { ...pages, black, bared };
}

/** So much of a stream tells it from another, beside its length. */
const TOLD = 4096;

function printOf(doc: ObjectDoc, page: PageNode): string {
  const parts: Uint8Array[] = [];
  const seen = new Set<string>();
  const take = (v: PdfValue | null | undefined): void => {
    const ref = refOf(v);
    if (ref !== null && seen.has(ref)) return;
    if (ref !== null) seen.add(ref);
    const s = resolve(doc, v);
    if (s?.t !== "stream") return void arrayOf(s)?.forEach(take);
    const { raw, dict } = s.v;
    parts.push(new TextEncoder().encode(` ${raw.length} `), raw.subarray(0, TOLD), raw.subarray(Math.max(TOLD, raw.length - TOLD)));
    drawn(dict.get("Resources"));
  };
  const drawn = (resources: PdfValue | null | undefined): void => {
    for (const [name, x] of dictOf(resolve(doc, dictOf(resolve(doc, resources))?.get("XObject"))) ?? []) {
      parts.push(new TextEncoder().encode(name));
      take(x);
    }
  };
  take(page.dict.get("Contents"));
  drawn(page.resources);
  return digest("sha256", Buffer.concat(parts));
}

/** What is no part of how a field or a mark is: where it hangs, and the number a program gives another object. */
const HANGS: ReadonlySet<string> = new Set(["P", "Kids", "Popup", "StructParent", "Dest", "A", "AA"]);

/** All that a page's fields and marks say and look like, as one text: two pages with the same have the same on them. */
function onIt(doc: ObjectDoc, page: PageNode): string {
  const told = (v: PdfValue | null | undefined, depth: number): unknown => {
    const at = resolve(doc, v);
    if (at === null || depth > 5) return null;
    if (at.t === "stream") return [at.v.raw.length, digest("sha256", at.v.raw.subarray(0, TOLD))];
    if (at.t === "str") return new TextDecoder("latin1").decode(at.v);
    if (at.t === "array") return at.v.map((x) => told(x, depth + 1));
    if (at.t === "dict") return [...at.v].filter(([k]) => !HANGS.has(k)).sort(([a], [b]) => (a < b ? -1 : 1)).map(([k, x]) => [k, told(x, depth + 1)]);
    return at.v;
  };
  return JSON.stringify((arrayOf(resolve(doc, page.dict.get("Annots"))) ?? []).map((a) => [refOf(a), told(a, 0)]));
}

/** The pages that have to be read to tell two states of a file apart, from 0: those that print, hold or are something else. */
export function unlike(old: ObjectDoc, now: ObjectDoc, { was, alike, moved }: PagesPaired): readonly [old: Set<number>, now: Set<number>] {
  const [olds, news] = [pageTree(old), pageTree(now)];
  const kept = new Set(was);
  const [a, b] = [new Set(olds.flatMap((_, i) => (kept.has(i) ? [] : [i]))), new Set<number>()];
  for (const [j, i] of was.entries()) {
    const [x, y] = [olds[i ?? -1], news[j]];
    const same = x !== undefined && y !== undefined && alike.has(j) && !moved.has(j) && x.rotate === y.rotate && x.boxes.crop.join() === y.boxes.crop.join() && onIt(old, x) === onIt(now, y);
    if (same) continue;
    b.add(j);
    if (i !== null) a.add(i);
  }
  return [a, b];
}

/** The pages of a file as they are known again, with the words that its lines have of them. */
export function facesOf(doc: ObjectDoc, lines: readonly PdfLine[]): Face[] {
  const words = Map.groupBy(lines.filter((l) => l.part === "words"), (l) => l.page);
  return pageTree(doc).map((p, i) => ({ key: p.key, print: printOf(doc, p), words: (words.get(i + 1) ?? []).map((l) => l.text) }));
}

/** The longest run of `order` that rises, by its places in it: what stays while the rest moves. */
export function staying(order: readonly number[]): Set<number> {
  const ends: number[] = [];
  const before = order.map((n, i) => {
    let [lo, hi] = [0, ends.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((order[ends[mid] ?? 0] ?? 0) < n) lo = mid + 1;
      else hi = mid;
    }
    ends[lo] = i;
    return lo === 0 ? -1 : (ends[lo - 1] ?? -1);
  });
  const out = new Set<number>();
  for (let i = ends.at(-1) ?? -1; i >= 0; i = before[i] ?? -1) out.add(i);
  return out;
}

/** How much two texts have in common of their words, from 0 to 1. */
export function sharedWords(a: string, b: string): number {
  const count = (text: string): Map<string, number> => {
    const out = new Map<string, number>();
    for (const w of text.split(/\s+/u)) if (w !== "") out.set(w, (out.get(w) ?? 0) + 1);
    return out;
  };
  const [x, y] = [count(a), count(b)];
  const size = (m: Map<string, number>): number => [...m.values()].reduce((s, n) => s + n, 0);
  const both = [...x].reduce((s, [w, n]) => s + Math.min(n, y.get(w) ?? 0), 0);
  return both / Math.max(1, size(x), size(y));
}

/** Whether a program gave the pages other numbers when it wrote the file anew, so that a page's number says nothing of which it is. */
function numberedAnew(old: readonly Face[], now: readonly Face[]): boolean {
  const once = (faces: readonly Face[]): Map<string, string> => new Map([...Map.groupBy(faces, (f) => f.print)].flatMap(([print, on]) => (on.length === 1 ? [[print, on[0]?.key ?? ""]] : [])));
  const [a, b] = [once(old), once(now)];
  const both = [...a].filter(([print]) => b.has(print));
  if (both.length > 0) return both.every(([print, key]) => b.get(print) !== key);
  const [olds, news] = [new Set(old.map((f) => f.key)), new Set(now.map((f) => f.key))];
  return olds.difference(news).size > 0 && news.difference(olds).size > 0;
}

export function pairPages(old: readonly Face[], given: readonly Face[]): PagesPaired {
  const now = numberedAnew(old, given) ? given.map((f, j) => ({ ...f, key: `anew ${j}` })) : given;
  const was: (number | null)[] = now.map(() => null);
  const taken = new Set<number>();
  const pair = (i: number, j: number): void => {
    was[j] = i;
    taken.add(i);
  };
  /** Pairs what has one key in both, the first with the first. */
  const alikeBy = (key: (f: Face) => string | null): void => {
    const left = new Map<string, number[]>();
    for (const [i, f] of old.entries()) {
      const k = taken.has(i) ? null : key(f);
      if (k !== null) left.set(k, [...(left.get(k) ?? []), i]);
    }
    for (const [j, f] of now.entries()) {
      const i = was[j] === null ? left.get(key(f) ?? "")?.shift() : undefined;
      if (i !== undefined) pair(i, j);
    }
  };
  alikeBy((f) => `${f.key} ${f.print}`);
  // A page that prints other things now is still itself, where its object is, and not a copy of what it was.
  const prints = new Set(old.map((f) => f.print));
  const changed = new Set(now.flatMap((f, j) => (was[j] === null && !prints.has(f.print) ? [f.key] : [])));
  alikeBy((f) => (changed.has(f.key) ? null : f.print));
  for (const [j, f] of now.entries()) {
    const i = changed.has(f.key) && was[j] === null ? old.findIndex((o, k) => o.key === f.key && !taken.has(k)) : -1;
    const [a, b] = [old[i]?.words.join(" ") ?? "", f.words.join(" ")];
    if (i >= 0 && (a === "" || b === "" || sharedWords(a, b) >= 0.5)) pair(i, j);
  }
  alikeBy((f) => f.print);
  alikeBy((f) => (f.words.length === 0 ? null : f.words.join("\n")));
  const rest = (): [number[], number[]] => [old.flatMap((_, i) => (taken.has(i) ? [] : [i])), now.flatMap((_, j) => (was[j] === null ? [j] : []))];
  const [olds, news] = rest();
  const near = olds.flatMap((i) => news.map((j) => ({ i, j, share: sharedWords(old[i]?.words.join(" ") ?? "", now[j]?.words.join(" ") ?? "") }))).filter((x) => x.share >= 0.5);
  for (const { i, j } of near.sort((a, b) => b.share - a.share)) if (!taken.has(i) && was[j] === null) pair(i, j);
  // What prints other things altogether is the page that stands in its place between the same two.
  const [lost, found] = rest();
  const gap = (j: number): string => `${was.slice(0, j).findLast((i) => i !== null) ?? -1} ${was.slice(j).find((i) => i !== null) ?? old.length}`;
  for (const [between, js] of Map.groupBy(found, gap)) {
    const [from = 0, to = 0] = between.split(" ").map(Number);
    const is = lost.filter((i) => i > from && i < to);
    if (is.length === js.length) for (const [n, i] of is.entries()) pair(i, js[n] ?? 0);
  }
  alikeBy((f) => f.key);
  const kept = was.flatMap((i, j) => (i === null ? [] : [{ i, j }]));
  const stay = staying(kept.map((k) => k.i));
  return {
    was,
    alike: new Set(kept.filter(({ i, j }) => old[i]?.print === now[j]?.print).map((k) => k.j)),
    moved: new Set(kept.filter((_, n) => !stay.has(n)).map((k) => k.j)),
  };
}
