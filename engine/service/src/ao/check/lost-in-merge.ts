// A document that two or more people's drafts of one text were joined into. A change that one of them made where the
// others left the text as it was belongs in it, whoever leads: one that is not there was dropped by whoever joined them,
// and its author reads the old words. What two of them changed is a choice, and is not told of.
import { increasing } from "../../core/compare/index.ts";
import type { Part } from "./lines.ts";

/** A draft by its name, with its parts as `Lines.parts` gives them. */
export interface Draft {
  readonly name: string;
  readonly parts: readonly Part[];
}
/** A change of the draft `by` that the joined document lacks. */
export interface LostChange {
  readonly by: string;
  /** The part of the joined document where it belongs. */
  readonly on: Part;
  /** What stands there still, null for a text put in; and what the draft has there. */
  readonly was: string | null;
  readonly now: string;
  /** What a text that was put in follows. */
  readonly after: string;
}

/** Lines below which a text is too short to be known as a draft of another. */
const ENOUGH = 8;
/** The share of a draft's lines that stand in the joined document: of the text all started from only those that nobody changed. */
const LIKE = 0.3;
/** The share of a draft's own changes that stand there, and of the words that a line and what it was changed to have in common. */
const MOST = 0.5;
/** A draft's own lines in the joined document from which on it was joined in and not only like it. */
const JOINED = 2;
/** Words of a text put in, below which it is told of nowhere. */
const WORDS = 3;

interface Line {
  readonly key: string;
  readonly said: string;
  readonly part: Part;
  /** Its number among the lines of its draft. */
  readonly n: number;
}
interface Read {
  readonly name: string;
  readonly lines: readonly Line[];
  /** How often each line stands there. */
  readonly times: ReadonlyMap<string, number>;
}

/** A line by its letters and digits: another dash, quote or capital is no change of anyone's. */
const keyOf = (text: string): string => text.normalize("NFKC").toLowerCase().replace(/[^\p{L}\p{M}\p{N}]+/gu, " ").trim();

function readOf({ name, parts }: Draft): Read {
  const lines = parts.flatMap((part) => part.lines.map((l) => ({ key: keyOf(l.text), said: l.said, part }))).filter((l) => l.key !== "").map((l, n) => ({ ...l, n }));
  const times = new Map<string, number>();
  for (const { key } of lines) times.set(key, (times.get(key) ?? 0) + 1);
  return { name, lines, times };
}

const share = (of: Iterable<string>, there: Read): number => {
  const keys = [...of];
  return keys.length === 0 ? 0 : keys.filter((k) => there.times.has(k)).length / keys.length;
};
/** How many lines stand in one of two drafts and not in the other. */
const apart = (a: Read, b: Read): number => [...new Set([...a.times.keys(), ...b.times.keys()])].reduce((n, k) => n + Math.abs((a.times.get(k) ?? 0) - (b.times.get(k) ?? 0)), 0);

const wordsIn = (l: Line): string[] => l.key.split(" ");
/** The share of the words of two lines that stand in both. */
function alike(a: Line, b: Line): number {
  const [x, y] = [wordsIn(a), wordsIn(b)];
  return (2 * x.filter((w) => y.includes(w)).length) / (x.length + y.length);
}

/** A line that a draft has in the place of one of the text it was made from; `was`: null for one that it puts in. */
interface Change {
  readonly was: Line | null;
  readonly now: Line;
}

/** What stands between two lines that both have: line for line where they are as many, else those most alike. */
function changesOf(out: readonly Line[], put: readonly Line[]): Change[] {
  if (out.length === put.length) return put.map((now, k) => ({ was: out[k] ?? null, now }));
  const left = new Set(out);
  return put.map((now) => {
    const was = [...left].filter((o) => alike(o, now) >= MOST).toSorted((a, b) => alike(b, now) - alike(a, now))[0] ?? null;
    if (was !== null) left.delete(was);
    return { was, now };
  });
}

/** What a draft changed in the text it was made from, and put into it, between the lines that stand once in both. */
function changed(base: Read, draft: Read): Change[] {
  const at = new Map(draft.lines.map((l) => [l.key, l.n] as const));
  const both = increasing(base.lines.flatMap((l) => (base.times.get(l.key) === 1 && draft.times.get(l.key) === 1 ? [[l.n, at.get(l.key) ?? 0] as const] : [])));
  return [...both, [base.lines.length, draft.lines.length] as const].flatMap(([i, j], k) => {
    const [i0, j0] = both[k - 1] ?? [-1, -1];
    return changesOf(base.lines.slice(i0 + 1, i).filter((l) => !draft.times.has(l.key)), draft.lines.slice(j0 + 1, j).filter((l) => !base.times.has(l.key)));
  });
}

/** What the document `joined` lacks of the changes of the drafts it was joined from; none where it is no such document,
 *  or the text that they all started from is not among them. */
export function lostInMerge(joined: Draft, drafts: readonly Draft[]): LostChange[] {
  const now = readOf(joined);
  const like = drafts.map(readOf).filter((d) => d.lines.length >= ENOUGH && share(d.times.keys(), now) >= LIKE);
  const reads = like.filter((d, i) => like.findIndex((o) => apart(d, o) === 0) === i);
  const far = (d: Read): number => reads.reduce((n, o) => n + apart(d, o), 0);
  const base = reads.toSorted((a, b) => far(a) - far(b))[0];
  if (base === undefined || reads.length < 3) return [];
  const own = (d: Read): string[] => [...d.times.keys()].filter((k) => reads.every((o) => o === d || !o.times.has(k)));
  const isIn = (d: Read): boolean => own(d).filter((k) => now.times.has(k)).length >= JOINED && share(own(d), now) >= MOST;
  const from = reads.filter((d) => d !== base && isIn(d));
  if (from.length < 2 || isIn(base)) return [];

  const text = ` ${now.lines.map((l) => l.key).join("  ")} `;
  const place = new Map(now.lines.map((l) => [l.key, l.n] as const));
  /** The line of the document that says what `l` does, where one alone does. */
  const here = (l: Line | undefined): Line | undefined => (l !== undefined && now.times.get(l.key) === 1 ? now.lines[place.get(l.key) ?? -1] : undefined);
  return from.flatMap((d) => {
    const isLost = (l: Line): boolean => !text.includes(` ${l.key} `) && reads.every((o) => o === d || !o.times.has(l.key));
    const changes = changed(base, d);
    const put = new Set(changes.flatMap((c) => (c.was === null ? [c.now.n] : [])));
    return changes.flatMap(({ was, now: is }): LostChange[] => {
      if (!isLost(is)) return [];
      if (was !== null) {
        const old = here(was);
        const isLeft = base.times.get(was.key) === 1 && reads.every((o) => o === d || o.times.has(was.key));
        return old === undefined || !isLeft ? [] : [{ by: d.name, on: old.part, was: was.said, now: is.said, after: "" }];
      }
      // Of texts put in one after another the first is told of. A line that no draft has may say in other words what they did.
      const before = d.lines[is.n - 1];
      const above = here(before);
      const next = above === undefined ? undefined : now.lines[above.n + 1];
      const isBare = above !== undefined && (next === undefined || reads.some((o) => o.times.has(next.key)));
      return !isBare || put.has(is.n - 1) || wordsIn(is).length < WORDS ? [] : [{ by: d.name, on: above.part, was: null, now: is.said, after: before?.said ?? "" }];
    });
  });
}
