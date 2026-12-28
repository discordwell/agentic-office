// A stretch of lines that only `theirs` changed is not merged: its lines are taken as they stand there, with their looks,
// their marks and all. Only what has a number or a name in each file is put right: what stood in the lines of `now` that
// they come in the place of goes by the name that it has there.
import { attr, children, type Named } from "../wml/index.ts";
import type { Carrying } from "./carry.ts";
import type { Side } from "./side.ts";

export interface Stretch {
  readonly theirs: readonly number[];
  readonly now: readonly number[];
  /** By line of `theirs` that is as it was, the one of `now` that it is: that one stays. */
  readonly stays: ReadonlyMap<number, number>;
  /** By its number in `theirs`, the number in `now` of each comment that both have. */
  readonly comments: ReadonlyMap<string, string>;
}
interface Half {
  /** What it is of, as `now` calls it: a bookmark by its name, a comment or a range that some may edit by its number; null for a comment that `now` has not. */
  readonly of: string | null;
  readonly key: string;
  readonly id: string;
}

const bookmarksIn = (n: Named): Map<string, string> => new Map(n.name.flatMap((name, i) => (name === "w:bookmarkStart" ? [[attr(n, i, "w", "id") ?? "", attr(n, i, "w", "name") ?? ""] as const] : [])));
function halvesIn(n: Named, lines: readonly number[] | null, bookmarks: ReadonlyMap<string, string>, comments: ReadonlyMap<string, string> | null): Half[] {
  const out: Half[] = [];
  const look = (from: number, to: number): void => {
    for (let i = from; i <= to; i++) {
      const [, kind, half] = /^w:(bookmark|perm|comment(?:Range)?)(Start|End|Reference)$/u.exec(n.name[i] ?? "") ?? [];
      if (kind === undefined || half === undefined) continue;
      const id = attr(n, i, "w", "id") ?? "";
      const own = kind === "bookmark" ? bookmarks.get(id) : kind === "perm" || comments === null ? id : comments.get(id);
      const of = own === undefined ? null : `${kind.replace("Range", "")} ${own}`;
      out.push({ of, key: `${of ?? ""} ${half}`, id });
    }
  };
  if (lines === null) look(0, n.name.length - 1);
  else for (const el of lines) look(el, n.t.pair[el] ?? el);
  return out;
}

/**
 * The lines of a stretch as `now` holds them then, by their elements in `theirs`; null where a mark reaches out of it
 * otherwise than in `now`, or stands between two lines: then the stretch is made one word by word. `keeps` is told the
 * comments, by their numbers in `theirs`, that are those of `now`.
 */
export function takenLines(t: Side, n: Side, { theirs, now, stays, comments }: Stretch, carry: Carrying, keeps: (comment: string) => void): Map<number, string> | null {
  const isWhole = (s: Side, lines: readonly number[]): boolean => {
    const beside = children(s.n, s.n.t.parent[lines[0] ?? -1] ?? -1);
    return lines.every((el, k) => k === 0 || beside.indexOf(el) === beside.indexOf(lines[k - 1] as number) + 1);
  };
  if (!isWhole(t, theirs) || !isWhole(n, now)) return null;
  const kept = new Set(stays.values());
  const [come, go] = [theirs.filter((y) => !stays.has(y)), now.filter((z) => !kept.has(z))];
  const [marksT, marksN] = [bookmarksIn(t.n), bookmarksIn(n.n)];
  const [allT, allN] = [halvesIn(t.n, null, marksT, comments), halvesIn(n.n, null, marksN, null)];
  const [its, own] = [halvesIn(t.n, come, marksT, comments), halvesIn(n.n, go, marksN, null)];
  const keysOf = (some: readonly Half[]): string[] => some.flatMap((h) => (h.of === null ? [] : [h.key]));
  const [there, here] = [keysOf(its), keysOf(own)];
  if (new Set(there).size < there.length || new Set(here).size < here.length) return null;
  const known = new Set(allN.map((h) => h.of));
  const count = (all: readonly Half[], of: string | null): number => all.filter((h) => h.of === of).length;
  // One that `now` has stands in the lines that go as it does in those that come, and a new one is in these with all its halves.
  if (its.some((h) => h.of !== null && (known.has(h.of) ? !here.includes(h.key) : count(its, h.of) < count(allT, h.of)))) return null;
  const left = new Set(allT.map((h) => h.of));
  if (own.some((h) => (left.has(h.of) ? !there.includes(h.key) : count(own, h.of) < count(allN, h.of)))) return null;
  const numbers = new Map(allN.flatMap((h) => (h.of === null || h.of.startsWith("comment ") ? [] : [[h.of, h.id] as const])));
  carry.instead(n.n, go, new Map(its.flatMap((h) => ((id) => (id === undefined ? [] : [[h.id, id] as const]))(numbers.get(h.of ?? "")))));
  for (const h of its) if (h.of?.startsWith("comment ") === true) keeps(h.id);
  return new Map(come.map((y) => [y, carry.element(t.n, t.story.part, y, n.story.part)] as const));
}
