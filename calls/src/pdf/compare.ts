// What is different between two states of a PDF, line by line: a field by its name, a mark by the name or the number the
// file gives it, a page's words by what they say and where they stand.
import { digest } from "@agentic-office/crypto/keyless";
import type { Box } from "../types.ts";
import type { PdfChange, PdfLine, PdfMark, PdfPage, PdfRunning } from "./types.ts";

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

export function pairsOf(was: readonly PdfLine[], now: readonly PdfLine[]): Pair[] {
  const of = <P extends PdfLine["part"]>(lines: readonly PdfLine[], part: P): Extract<PdfLine, { part: P }>[] =>
    lines.filter((l): l is Extract<PdfLine, { part: P }> => l.part === part);
  return [
    ...byKey(of(was, "words"), of(now, "words"), (l) => `${l.page} ${l.text}`),
    ...byKey(of(was, "fields"), of(now, "fields"), (l) => l.field),
    ...byKey(of(was, "marks"), of(now, "marks"), (l) => l.line),
    ...byKey(of(was, "running"), of(now, "running"), (l) => `${l.at} ${l.words}`),
    ...byKey(of(was, "pages"), of(now, "pages"), (l) => l.line),
  ];
}

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);
/** Places are read to a hundredth of a point, which another program's save may round otherwise. */
const NEAR = 0.05;
export const samePlace = (a: Box | null, b: Box | null): boolean =>
  a === null || b === null ? a === b : a.every((v, i) => Math.abs(v - (b[i] ?? 0)) <= NEAR);

const looks = (l: PdfLine): unknown => {
  switch (l.part) {
    case "marks":
      return ((m: PdfMark) => [m.kind, m.colour, m.hidden, m.author, m.answers])(l);
    case "pages":
      return ((p: PdfPage) => [p.turn, p.width, p.height, p.label])(l);
    case "running":
      return ((r: PdfRunning) => [r.size, r.numbered])(l);
    case "fields":
      return [l.kind, l.choices, l.required, l.most, l.multiline, l.fixed];
    case "words":
      return null;
  }
};
const says = (l: PdfLine): unknown => (l.part === "fields" ? l.value : l.part === "marks" || l.part === "running" ? l.words : l.part === "pages" ? null : l.text);

/** What became of a line that is in both files; null where it is as it was. */
function kindOf(was: PdfLine, now: PdfLine): PdfChange["kind"] | null {
  if (!same(says(was), says(now))) return "text";
  if (was.part === "running" && now.part === "running" && !same(was.pages, now.pages)) return "moved";
  if (was.page !== now.page || !samePlace(was.box, now.box)) return "moved";
  return same(looks(was), looks(now)) ? null : "format";
}

/** The change that a pair is; null for a line that is as it was. */
export function changeOf([was, now]: Pair, nth: number): PdfChange | null {
  const line = now ?? was;
  if (line === null) return null;
  const kind = was === null ? "added" : now === null ? "removed" : kindOf(was, now);
  if (kind === null) return null;
  const moved = was !== null && now !== null && (was.page !== now.page || !samePlace(was.box, now.box));
  return {
    id: digest("sha256", new TextEncoder().encode(JSON.stringify([line.part, was?.text ?? null, now?.text ?? null, nth]))).slice("sha256:".length, "sha256:".length + 12),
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
export function changesOf(was: readonly PdfLine[], now: readonly PdfLine[]): { readonly change: PdfChange; readonly pair: Pair }[] {
  const nths = new Map<string, number>();
  const at = (l: PdfLine | null): readonly number[] => [l?.page ?? 0, l?.box?.[1] ?? 0, l?.box?.[0] ?? 0];
  return pairsOf(was, now)
    .map((pair) => ({ pair, place: at(pair[1] ?? pair[0]) }))
    .sort((a, b) => a.place.map((v, i) => v - (b.place[i] ?? 0)).find((d) => d !== 0) ?? 0)
    .flatMap(({ pair }) => {
      const key = JSON.stringify([pair[0]?.text, pair[1]?.text]);
      const nth = nths.get(key) ?? 0;
      const change = changeOf(pair, nth);
      if (change === null) return [];
      nths.set(key, nth + 1);
      return [{ change, pair }];
    });
}
