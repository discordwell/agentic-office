// What is different between two states of a PDF, line by line: a field by its name, a mark by the name or the number the
// file gives it, a page's words by what they say and where they stand.
import { withIds } from "../change-id.ts";
import type { Box } from "../types.ts";
import type { PagesPaired } from "./same-pages.ts";
import type { PdfChange, PdfLine, PdfMark, PdfPage, PdfRunning, PdfWords } from "./types.ts";

/** A line of the old file and the one of the new file that it is now; null for one put in or taken out. */
export type Pair = readonly [was: PdfLine | null, now: PdfLine | null];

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
function over(a: Box, b: Box): number {
  const side = (i: 0 | 1): number => Math.max(0, Math.min(a[i] + a[i + 2 as 2 | 3], b[i] + b[i + 2 as 2 | 3]) - Math.max(a[i], b[i]));
  return (side(0) * side(1)) / Math.max(0.01, Math.min(a[2] * a[3], b[2] * b[3]));
}

/** What a printed line says. Whether it is a heading is told from how large the rest of its page is, and is no difference that anybody sees. */
const words = (l: PdfWords): string => l.text.replace(/^# /u, "");

/** The words of one page in two states: a line is the one that says the same, or else the one that stood in its place. */
function wordsOf(was: readonly PdfWords[], now: readonly PdfWords[]): Pair[] {
  const pairs = byKey(was, now, words);
  const gone = pairs.flatMap(([w, n]) => (n === null && w?.part === "words" ? [w] : []));
  const instead = new Map<PdfLine, PdfWords>();
  for (const [w, n] of pairs) {
    if (w !== null || n?.part !== "words") continue;
    const at = gone.findIndex((g) => over(g.box, n.box) >= 0.5);
    if (at >= 0) instead.set(n, ...(gone.splice(at, 1) as [PdfWords]));
  }
  const left = new Set<PdfLine>(gone);
  return pairs.flatMap(([w, n]): Pair[] => (n === null ? (w !== null && left.has(w) ? [[w, null]] : []) : [[w ?? instead.get(n) ?? null, n]]));
}

/**
 * The marks of two states: a mark is the one of its object and its name, else of its name, else of its object; and in a
 * file that a program wrote anew, with other numbers and without names, the one that says the same in the same place.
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
  take((w, n) => w.line === n.line && w.id === n.id && w.kind === n.kind);
  take((w, n) => w.id !== null && w.id === n.id);
  take((w, n) => w.line === n.line && w.kind === n.kind && (w.id === null || n.id === null));
  take((w, n) => (w.id === null || n.id === null) && w.kind === n.kind && w.words === n.words && pages.was[n.page - 1] === w.page - 1 && samePlace(w.box, n.box, 1));
  return [...now.map((n): Pair => [found.get(n) ?? null, n]), ...[...left].map((w): Pair => [w, null])];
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
  const running = byKey(partOf(was, "running"), partOf(now, "running"), (l) => `${l.at} ${l.words}`);
  const reworded = running.flatMap(([w, n]) => (n === null && w?.part === "running" ? [w] : []));
  return [
    ...pages.was.flatMap((i, j) => {
      const [olds, news] = [oldWords.get(i ?? -1) ?? [], newWords.get(j) ?? []];
      if (!pages.alike.has(j)) return i === null ? [] : wordsOf(olds, news);
      // One of the two may not have been read.
      return olds.length === news.length ? olds.map((l, k): Pair => [l, news[k] ?? null]) : [];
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

const looks = (l: PdfLine): unknown => {
  switch (l.part) {
    case "marks":
      return ((m: PdfMark) => [m.kind, m.colour, m.hidden, m.author, m.answers === null])(l);
    case "pages":
      return ((p: PdfPage) => [p.turn, p.width, p.height])(l);
    case "running":
      return ((r: PdfRunning) => [r.size, r.numbered])(l);
    case "fields":
      return [l.kind, l.choices, l.required, l.most, l.multiline];
    case "words":
      return null;
  }
};
const says = (l: PdfLine): unknown => (l.part === "fields" ? l.value : l.part === "marks" || l.part === "running" ? l.words : l.part === "pages" ? null : words(l));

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
}
function stands(was: PdfLine, now: PdfLine, { pages, was: olds, now: news }: Places): boolean {
  if (now.part === "pages") return !pages.moved.has(now.page - 1);
  const there = pages.was[now.page - 1] === was.page - 1;
  if (was.part === "running" && now.part === "running" && !there) return same(onNow(was.pages, pages), now.pages);
  if (!there || (was.part === "running" && now.part === "running" && !same(onNow(was.pages, pages), now.pages))) return false;
  if (was.box === null || now.box === null) return was.box === now.box;
  const [from, to] = [olds[was.page - 1], news[now.page - 1]];
  // An icon stands upright on a page however that is turned, about one of its corners.
  const upright = now.part === "marks" && now.kind === "note" && from?.turn !== to?.turn;
  return samePlace(unturned(was.box, from), unturned(now.box, to), upright ? Math.max(now.box[2], now.box[3]) : 0);
}

/** What became of a line that is in both files; null where it is as it was. */
function kindOf(was: PdfLine, now: PdfLine, places: Places): PdfChange["kind"] | null {
  if (!same(says(was), says(now))) return "text";
  if (!stands(was, now, places)) return "moved";
  return same(looks(was), looks(now)) ? null : "format";
}

/** What a pair of lines says is different; null for a line that is as it was. */
function changeOf([was, now]: Pair, places: Places): Omit<PdfChange, "id"> | null {
  const line = now ?? was;
  if (line === null) return null;
  const kind = was === null ? "added" : now === null ? "removed" : kindOf(was, now, places);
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
    ...(moved ? { from: { page: was.page, box: was.box } } : {}),
  };
}

/** The changes from one state of a file to another, in the order of the pages, each with the pair it is of. */
export function changesOf(was: readonly PdfLine[], now: readonly PdfLine[], pages: PagesPaired, pairs: readonly Pair[] = pairsOf(was, now, pages)): { readonly change: PdfChange; readonly pair: Pair }[] {
  const places = { pages, was: partOf(was, "pages"), now: partOf(now, "pages") };
  const at = (l: PdfLine | null): readonly number[] => [l?.page ?? 0, l?.box?.[1] ?? 0, l?.box?.[0] ?? 0];
  const before = (a: readonly number[], b: readonly number[]): number => a.map((v, i) => v - (b[i] ?? 0)).find((d) => d !== 0) ?? 0;
  const found = pairs
    .map((pair) => ({ pair, place: at(pair[1] ?? pair[0]) }))
    .sort((a, b) => before(a.place, b.place))
    .flatMap(({ pair }) => {
      const change = changeOf(pair, places);
      return change === null ? [] : [{ change, pair }];
    });
  const ids = withIds(found.map((f) => f.change));
  return found.flatMap(({ pair }, i) => (ids[i] === undefined ? [] : [{ change: ids[i], pair }]));
}
