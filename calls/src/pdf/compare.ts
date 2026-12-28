// What is different between two states of a PDF, line by line: a field by its name, a mark by the name or the number the
// file gives it, a page's words by what they say and where they stand.
import { withIds } from "../change-id.ts";
import type { Box } from "../types.ts";
import { sharedWords, type PagesPaired } from "./same-pages.ts";
import type { PdfChange, PdfField, PdfHeld, PdfLine, PdfMark, PdfPage, PdfRunning, PdfWords } from "./types.ts";

/** A line of the old file and the one of the new file that it is now; null for one put in or taken out. */
export type Pair = readonly [was: PdfLine | null, now: PdfLine | null];

/** What is left of a printed line beside black that was drawn in it: one line as it was, read as several now. */
interface Parted extends PdfWords {
  readonly parts: readonly PdfWords[];
}
const joined = (parts: readonly [PdfWords, ...PdfWords[]]): Parted => ({ ...parts[0], text: parts.map((p) => p.text).join(" "), parts });
/** The lines that a printed line of a pair is made of; itself where it is one. */
export const partsOf = (l: PdfWords): readonly PdfWords[] => ("parts" in l ? (l as Parted).parts : [l]);

/** The second of two alike told apart. */
function counted<T>(items: readonly T[], key: (t: T) => string): Map<string, T> {
  const seen = new Map<string, number>();
  return new Map(
    items.map((t) => {
      const k = key(t);
      const nth = seen.get(k) ?? 0;
      seen.set(k, nth + 1);
      return [`${k}\n${nth}`, t];
    }),
  );
}

function byKey<T extends PdfLine>(was: readonly T[], now: readonly T[], key: (t: T) => string): Pair[] {
  const [olds, news] = [counted(was, key), counted(now, key)];
  return [
    ...[...news].map(([k, n]): Pair => [olds.get(k) ?? null, n]),
    ...[...olds].flatMap(([k, o]): Pair[] => (news.has(k) ? [] : [[o, null]])),
  ];
}

const partOf = <P extends PdfLine["part"]>(lines: readonly PdfLine[], part: P): Extract<PdfLine, { part: P }>[] =>
  lines.filter((l): l is Extract<PdfLine, { part: P }> => l.part === part);

/** How much of the smaller of two boxes lies in the other, from 0 to 1. */
export function over(a: Box, b: Box): number {
  const side = (i: 0 | 1): number => Math.max(0, Math.min(a[i] + a[i + 2 as 2 | 3], b[i] + b[i + 2 as 2 | 3]) - Math.max(a[i], b[i]));
  return (side(0) * side(1)) / Math.max(0.01, Math.min(a[2] * a[3], b[2] * b[3]));
}

/** What a printed line says. Whether it is a heading is told from how large the rest of its page is, and is no difference that anybody sees. */
const words = (l: PdfWords): string => l.text.replace(/^# /u, "");

/** Words without what parts them as lines, rows or cells. */
export const bare = (text: string): string => text.replace(/ [|\u00b7] |\s+/gu, "");

/** Whether a text is another one with some of its letters gone, or has most of its words from it. */
function leaves(all: string, some: string): boolean {
  let k = 0;
  const [from, left] = [bare(all), bare(some)];
  for (const ch of from) if (ch === left[k]) k++;
  const [had, has] = [new Set(all.split(/\s+/u)), some.split(/\s+/u)];
  return k === left.length || has.filter((w) => had.has(w)).length >= has.length / 2;
}

/**
 * The words of one page in two states: a line is the one that says the same, or else the one that stood in its place.
 * `black`: where the new state alone is black, and `bared` where the old one alone was.
 */
function wordsOf(was: readonly PdfWords[], now: readonly PdfWords[], black: readonly Box[], bared: readonly Box[]): Pair[] {
  // What is left of a line beside the black in it is one line, however far apart its words stand now.
  const cut = was.filter((w) => black.some((b) => over(w.box, b) > 0.1) && !now.some((n) => words(n) === words(w)));
  if (cut.length > 0) {
    const rest = new Set(now);
    const left = cut.map((w): Pair => {
      const parts = now.filter((n) => rest.has(n) && over(n.box, w.box) >= 0.5 && leaves(words(w), words(n)));
      for (const p of parts) rest.delete(p);
      const [first, ...more] = parts;
      return [w, first === undefined ? null : more.length === 0 ? first : joined([first, ...more])];
    });
    return [...left, ...wordsOf(was.filter((w) => !cut.includes(w)), now.filter((n) => rest.has(n)), [], bared)];
  }
  // The same the other way round.
  if (bared.length > 0) return wordsOf(now, was, bared, []).map(([n, w]): Pair => [w, n]);
  const pairs = byKey(was, now, words);
  const gone = pairs.flatMap(([w, n]) => (n === null && w?.part === "words" ? [w] : []));
  const instead = new Map<PdfLine, PdfWords>();
  for (const [w, n] of pairs) {
    if (w !== null || n?.part !== "words") continue;
    const at = gone.findIndex((g) => over(g.box, n.box) >= 0.5);
    if (at >= 0) instead.set(n, ...(gone.splice(at, 1) as [PdfWords]));
  }
  // Lines that say together what others said together in their place are the same words, read as other lines.
  // One that is worded otherwise and stands elsewhere, as the lines over it are more or fewer now.
  for (const [w, n] of pairs) {
    if (w !== null || n?.part !== "words" || instead.has(n)) continue;
    const beside = gone.filter((g) => Math.abs(g.box[0] - n.box[0]) < 2 && Math.abs(g.box[1] - n.box[1]) < 5 * Math.max(8, Math.min(g.box[3], n.box[3])));
    const near = beside.map((g) => ({ g, share: sharedWords(words(g), words(n)) })).sort((a, b) => b.share - a.share)[0];
    if (near !== undefined && near.share >= 0.5) instead.set(n, ...(gone.splice(gone.indexOf(near.g), 1) as [PdfWords]));
  }
  const fresh = pairs.flatMap(([w, n]) => (w === null && n?.part === "words" && !instead.has(n) ? [n] : []));
  const told = new Set<PdfLine>();
  const regrouped = (ones: readonly PdfWords[], others: readonly PdfWords[]): void => {
    for (const one of ones) {
      const parts = others.filter((o) => !told.has(o) && over(one.box, o.box) >= 0.5);
      if (parts.length > 0 && bare(parts.map(words).join("")) === bare(words(one))) for (const l of [one, ...parts]) told.add(l);
    }
  };
  regrouped(gone, fresh);
  regrouped(fresh, gone);
  const split = [...instead].flatMap(([n, w]): PdfWords[] => {
    // A line that took the place of another may be a part of it, the rest standing beside it.
    const parts = now.filter((l) => l === n || (fresh.includes(l) && !told.has(l) && over(l.box, w.box) >= 0.5));
    if (parts.length > 1 && bare(parts.map(words).join("")) === bare(words(w))) for (const l of parts) told.add(l);
    return told.has(n) ? [w] : [];
  });
  const left = new Set<PdfLine>(gone.filter((g) => !told.has(g)));
  const silent = new Set<PdfLine>(split);
  return pairs.flatMap(([w, n]): Pair[] => {
    if (n === null) return w !== null && left.has(w) && !silent.has(w) ? [[w, null]] : [];
    return told.has(n) ? [] : [[w ?? instead.get(n) ?? null, n]];
  });
}

/**
 * The marks of two states. A mark is the one of its name; one without a name is the one that says the same in the same
 * place, as a program that writes a file anew gives it another number, and else the one of its number.
 */
function marksOf(was: readonly PdfMark[], now: readonly PdfMark[], pages: PagesPaired): Pair[] {
  const left = new Set(was);
  const found = new Map<PdfMark, PdfMark>();
  const take = (same: (w: PdfMark, n: PdfMark) => boolean): void => {
    for (const n of now) {
      const w = found.has(n) ? undefined : [...left].find((x) => same(x, n));
      if (w === undefined) continue;
      found.set(n, w);
      left.delete(w);
    }
  };
  const alike = (w: PdfMark, n: PdfMark): boolean => w.kind === n.kind && w.words === n.words && pages.was[n.page - 1] === w.page - 1 && samePlace(w.box, n.box, 1);
  const nameless = (w: PdfMark, n: PdfMark): boolean => w.id === null || n.id === null;
  take((w, n) => w.line === n.line && w.id === n.id && (w.id !== null || alike(w, n)));
  take((w, n) => w.id !== null && w.id === n.id);
  take((w, n) => nameless(w, n) && alike(w, n));
  take((w, n) => nameless(w, n) && w.line === n.line && w.kind === n.kind);
  return [...now.map((n): Pair => [found.get(n) ?? null, n]), ...[...left].map((w): Pair => [w, null])];
}

/** The words of a page in two states, held against each other as they lie on it before it is turned either way. */
function upright(was: readonly PdfWords[], now: readonly PdfWords[], { black, bared }: Readonly<Record<"black" | "bared", readonly Box[]>>, from: PdfPage | undefined, to: PdfPage | undefined): Pair[] {
  if (from?.turn === to?.turn) return wordsOf(was, now, black, bared);
  const laid = (lines: readonly PdfWords[], page: PdfPage | undefined): PdfWords[] => lines.map((l) => ({ ...l, box: unturned(l.box, page) }));
  const shown = (l: PdfLine | null, lines: readonly PdfWords[]): PdfLine | null => {
    const [first, ...more] = l?.part !== "words" ? [] : partsOf(l).flatMap((p) => lines.find((x) => x.line === p.line) ?? []);
    return first === undefined ? null : more.length === 0 ? first : joined([first, ...more]);
  };
  return wordsOf(laid(was, from), laid(now, to), black.map((b) => unturned(b, to)), bared.map((b) => unturned(b, from))).map(([w, n]): Pair => [shown(w, was), shown(n, now)]);
}

/**
 * The words of a page that prints what it printed: each line is the one in its place, however the page is turned now.
 * One that is read together with others there has none, and neither has any where one of the two pages was not read.
 */
function standing(was: readonly PdfWords[], now: readonly PdfWords[], from: PdfPage | undefined, to: PdfPage | undefined): Pair[] {
  const left = new Set(now);
  return was.flatMap((w): Pair[] => {
    const n = [...left].find((x) => bare(words(x)) === bare(words(w)) && samePlace(unturned(w.box, from), unturned(x.box, to), 1));
    if (n === undefined) return [];
    left.delete(n);
    return [[w, n]];
  });
}

/**
 * Each line of both files with the one that it is in the other. A page that comes or goes stands for all that it prints;
 * its fields and marks are told by themselves. The words of a page drawn from the same streams are as they were.
 */
export function pairsOf(was: readonly PdfLine[], now: readonly PdfLine[], pages: PagesPaired): Pair[] {
  const onPages = (lines: readonly PdfLine[]): Map<number, PdfWords[]> => Map.groupBy(partOf(lines, "words"), (l) => l.page - 1);
  const [oldWords, newWords] = [onPages(was), onPages(now)];
  const [oldPages, newPages] = [partOf(was, "pages"), partOf(now, "pages")];
  const kept = new Set(pages.was);
  // On a page that is turned its running lines are read as words of the page, and are the ones they were.
  const turned = new Set(pages.was.flatMap((i, j) => (i !== null && pages.alike.has(j) && oldPages[i]?.turn !== newPages[j]?.turn ? [j] : [])));
  const still = (l: PdfRunning, on: (page: number) => number): boolean => turned.size === 0 || !l.pages.every((p) => pages.alike.has(on(p)));
  const olds = partOf(was, "running").filter((l) => still(l, (p) => pages.was.indexOf(p - 1)));
  const news = partOf(now, "running").filter((l) => still(l, (p) => p - 1));
  const running = byKey(olds, news, (l) => `${l.at} ${l.words}`);
  const reworded = running.flatMap(([w, n]) => (n === null && w?.part === "running" ? [w] : []));
  return [
    ...pages.was.flatMap((i, j) => {
      const [olds, news] = [oldWords.get(i ?? -1) ?? [], newWords.get(j) ?? []];
      if (!pages.alike.has(j)) return i === null ? [] : upright(olds, news, { black: pages.black?.get(j) ?? [], bared: pages.bared?.get(j) ?? [] }, oldPages[i], newPages[j]);
      return standing(olds, news, oldPages[i ?? -1], newPages[j]);
    }),
    ...byKey(partOf(was, "fields"), partOf(now, "fields"), (l) => l.field),
    ...marksOf(partOf(was, "marks"), partOf(now, "marks"), pages),
    ...running.flatMap(([w, n]): Pair[] => {
      if (w !== null) return n === null ? [] : [[w, n]];
      const at = reworded.findIndex((r) => n?.part === "running" && r.at === n.at && same(onNow(r.pages, pages), n.pages));
      return [[at < 0 ? null : (reworded.splice(at, 1)[0] ?? null), n]];
    }),
    ...reworded.map((w): Pair => [w, null]),
    ...newPages.map((p, j): Pair => [oldPages[pages.was[j] ?? -1] ?? null, p]),
    ...oldPages.flatMap((p, i): Pair[] => (kept.has(i) ? [] : [[p, null]])),
  ];
}

/** Pages of the old file, from 1, by the numbers they have in the new one. */
const onNow = (numbers: readonly number[], pages: PagesPaired): number[] =>
  numbers.flatMap((n) => { const j = pages.was.indexOf(n - 1); return j < 0 ? [] : [j + 1]; }).sort((a, b) => a - b);

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);
/** Places are read to a hundredth of a point, which another program's save may round otherwise. */
const NEAR = 0.05;
const samePlace = (a: Box, b: Box, more = 0): boolean => a.every((v, i) => Math.abs(v - (b[i] ?? 0)) <= NEAR + more);

/** Words begin where they began, on the same line: how wide they run differs by a hair where a program sets each letter by itself. */
const sameStart = (a: Box, b: Box): boolean =>
  Math.abs(a[0] - b[0]) <= NEAR && Math.min(Math.abs(a[1] - b[1]), Math.abs(a[1] + a[3] - b[1] - b[3])) <= 0.5 && Math.abs(a[2] - b[2]) <= Math.max(NEAR, 0.02 * a[2]);

const looks = (l: PdfLine): unknown => {
  switch (l.part) {
    case "marks":
      return ((m: PdfMark) => [m.kind, m.colour, m.hidden, m.author, m.answers === null])(l);
    case "pages":
      return ((p: PdfPage) => [p.turn, p.width, p.height])(l);
    case "running":
      return ((r: PdfRunning) => [r.size, r.numbered])(l);
    case "fields":
      return [l.kind, l.choices.map((c) => c.value), l.required, l.most, l.multiline];
    case "words":
      return null;
  }
};
/** A field's value. A number is the same however many zeros it is kept with, where the field shows it in a form of its own. */
const valued = ({ value, format }: PdfField): unknown => (format !== null && typeof value === "string" && /^-?\d+(?:\.\d+)?$/u.test(value) ? Number(value) : value);
const says = (l: PdfLine): unknown => (l.part === "fields" ? valued(l) : l.part === "marks" || l.part === "running" ? l.words : l.part === "pages" ? null : words(l));

/** A box as it lies on its page before the page is turned. */
function unturned(box: Box, page: PdfPage | undefined): Box {
  const [x, y, w, h] = box;
  if (page === undefined || page.turn === 0) return box;
  if (page.turn === 90) return [y, page.width - x - w, h, w];
  return page.turn === 180 ? [page.width - x - w, page.height - y - h, w, h] : [page.height - y - h, x, h, w];
}

/** What tells whether a line stands where it stood: on the page that its page is now, however that is turned. */
interface Places {
  readonly pages: PagesPaired;
  readonly was: readonly PdfPage[];
  readonly now: readonly PdfPage[];
  /** Pages with black on them that no printed line lost words to, from 0. */
  readonly blackAlone: ReadonlySet<number>;
}
function stands(was: PdfLine, now: PdfLine, { pages, was: olds, now: news }: Places): boolean {
  if (now.part === "pages") return !pages.moved.has(now.page - 1);
  const there = pages.was[now.page - 1] === was.page - 1;
  if (was.part === "running" && now.part === "running" && !there) return same(onNow(was.pages, pages), now.pages);
  if (!there || (was.part === "running" && now.part === "running" && !same(onNow(was.pages, pages), now.pages))) return false;
  if (was.box === null || now.box === null) return was.box === now.box;
  const [from, to] = [olds[was.page - 1], news[now.page - 1]];
  if (was.part === "words" && from?.turn === to?.turn) return sameStart(was.box, now.box);
  if (was.part === "words") return sameStart(unturned(was.box, from), unturned(now.box, to));
  // An icon stands upright on a page however that is turned, about one of its corners.
  const upright = now.part === "marks" && now.kind === "note" && from?.turn !== to?.turn;
  return samePlace(unturned(was.box, from), unturned(now.box, to), upright ? Math.max(now.box[2], now.box[3]) : 0);
}

/** Whether black lies now where a printed line stood. */
function isBlack(was: PdfLine, { pages, was: olds, now: news }: Places): boolean {
  const j = pages.was.indexOf(was.page - 1);
  const [from, to] = [olds[was.page - 1], news[j]];
  return was.part === "words" && (pages.black?.get(j) ?? []).some((b) => over(unturned(was.box, from), unturned(b, to)) > 0.1);
}

/** What became of a line that is in both files; null where it is as it was. */
function kindOf(was: PdfLine, now: PdfLine, places: Places): PdfChange["kind"] | null {
  if (now.part === "pages" && places.blackAlone.has(now.page - 1)) return "blacked_out";
  if (!same(says(was), says(now))) return isBlack(was, places) ? "blacked_out" : "text";
  if (!stands(was, now, places)) return "moved";
  return same(looks(was), looks(now)) ? null : "format";
}

const heldBy = (l: PdfLine | null): PdfHeld | null => (l?.part === "fields" ? { value: l.value, shown: l.shown } : null);

/** What a pair of lines says is different; null for a line that is as it was. */
function changeOf([was, now]: Pair, places: Places): Omit<PdfChange, "id"> | null {
  const line = now ?? was;
  if (line === null) return null;
  const kind = was === null ? "added" : now === null ? (isBlack(was, places) ? "blacked_out" : "removed") : kindOf(was, now, places);
  if (kind === null) return null;
  const moved = was !== null && now !== null && !stands(was, now, places);
  return {
    kind,
    part: line.part,
    line: line.line,
    was: was?.text ?? null,
    now: now?.text ?? null,
    page: line.page,
    field: line.field,
    box: line.box,
    held: heldBy(was),
    holds: heldBy(now),
    ...(moved ? { from: { page: was.page, box: was.box } } : {}),
  };
}

/** The changes from one state of a file to another, in the order of the pages, each with the pair it is of; and `about`, those of the file as a whole, of which none is. */
export function changesOf(was: readonly PdfLine[], now: readonly PdfLine[], pages: PagesPaired, about: readonly Omit<PdfChange, "id">[], pairs: readonly Pair[] = pairsOf(was, now, pages)): { readonly change: PdfChange; readonly pair: Pair }[] {
  // Black that no printed line lost words to is told of its page.
  const [olds, news] = [partOf(was, "pages"), partOf(now, "pages")];
  const lost = (j: number, boxes: readonly Box[]): boolean =>
    pairs.some(([w, n]) => w?.part === "words" && w.page - 1 === pages.was[j] && (n === null || says(w) !== says(n)) && boxes.some((b) => over(unturned(w.box, olds[w.page - 1]), unturned(b, news[j])) > 0.1));
  const blackAlone = new Set([...(pages.black ?? [])].flatMap(([j, boxes]) => (lost(j, boxes) ? [] : [j])));
  const places = { pages, was: olds, now: news, blackAlone };
  const at = (l: PdfLine | null): readonly number[] => [l?.page ?? 0, l?.box?.[1] ?? 0, l?.box?.[0] ?? 0];
  const before = (a: readonly number[], b: readonly number[]): number => a.map((v, i) => v - (b[i] ?? 0)).find((d) => d !== 0) ?? 0;
  const lines = pairs
    .map((pair) => ({ pair, place: at(pair[1] ?? pair[0]) }))
    .sort((a, b) => before(a.place, b.place))
    .flatMap(({ pair }) => {
      const change = changeOf(pair, places);
      return change === null ? [] : [{ change, pair }];
    });
  const found = [...lines, ...about.map((change) => ({ change, pair: [null, null] as Pair }))];
  const ids = withIds(found.map((f) => f.change));
  return found.flatMap(({ pair }, i) => (ids[i] === undefined ? [] : [{ change: ids[i], pair }]));
}
