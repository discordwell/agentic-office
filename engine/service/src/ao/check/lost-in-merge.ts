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
  /** What stands there still, null for a text put in; and what the draft has there, null for a text taken out. */
  readonly was: string | null;
  readonly now: string | null;
  /** What a text that was put in follows; null for the first of a slide's notes, where the slide has none here. */
  readonly after: string | null;
  /** How many more lines of the passage that was taken out stand there. */
  readonly more: number;
}

/** Lines below which a text is too short to be known as a draft of another. */
const ENOUGH = 8;
/** The share of a draft's lines that stand in the joined document: of the text all started from only those that nobody changed. */
const LIKE = 0.3;
/** The share of a draft's own changes that stand there, and of the words that a line and what it was changed to have in common. */
const MOST = 0.5;
/** A draft's own lines in the joined document from which on it was joined in and not only like it. */
const JOINED = 2;
/** The share of what a document has otherwise than the text all started from that stands in a draft, and how much that is
 *  at least, from which on it is nothing but their work joined, however little of one draft it took. */
const THEIRS = 0.7;
const MUCH = 4;
/** Which of the drafts a document was joined from, by how much of what each changed alone stands in it (`there` of `all`)
 *  and how much of what the document says each alone says (`only`); `theirs` of its `own` changes are some draft's too. */
export function joinedFrom<D>(drafts: readonly { readonly draft: D; readonly there: number; readonly all: number; readonly only: number }[], { own, theirs }: { readonly own: number; readonly theirs: number }): D[] {
  const isOnlyTheirs = theirs >= MUCH && theirs >= own * THEIRS;
  const from = drafts.filter(({ there, all, only }) => (isOnlyTheirs && only >= JOINED) || (there >= JOINED && there >= all * MOST));
  return from.length < 2 ? [] : from.map((f) => f.draft);
}
/** Words of a text put in or taken out, below which it is told of nowhere. */
const WORDS = 3;

interface Line {
  readonly key: string;
  readonly said: string;
  /** What the first cell of a table's row says; "" for another line, and for a row that only has a number there. */
  readonly head: string;
  /** Whether it stands in a slide's notes. */
  readonly noted: boolean;
  readonly part: Part;
  /** Its number among the lines of its draft. */
  readonly n: number;
}
interface Read {
  readonly name: string;
  readonly lines: readonly Line[];
  readonly times: Times;
}

/** A line by its letters and digits: another dash, quote or capital is no change of anyone's. */
const keyOf = (text: string): string => text.normalize("NFKC").toLowerCase().replace(/[^\p{L}\p{M}\p{N}]+/gu, " ").trim();

/** How often each of these stands there. */
type Times = ReadonlyMap<string, number>;
export function timesOf(keys: readonly string[]): Times {
  const times = new Map<string, number>();
  for (const key of keys) times.set(key, (times.get(key) ?? 0) + 1);
  return times;
}

function headOf({ cells }: Part["lines"][number]): string {
  const head = keyOf(cells?.get(0)?.shown ?? "");
  return /\p{L}/u.test(head) ? head : "";
}

function readOf({ name, parts }: Draft): Read {
  const lines = parts.flatMap((part) => part.lines.map((l) => ({ key: keyOf(l.text), said: l.said, head: headOf(l), noted: l.noted, part }))).filter((l) => l.key !== "").map((l, n) => ({ ...l, n }));
  return { name, lines, times: timesOf(lines.map((l) => l.key)) };
}

/** All its lines, each between spaces. */
const textOf = (r: Read): string => ` ${r.lines.map((l) => l.key).join("  ")} `;

const share = (of: Iterable<string>, there: Times): number => {
  const keys = [...of];
  return keys.length === 0 ? 0 : keys.filter((k) => there.has(k)).length / keys.length;
};
/** How much stands in one of two drafts and not in the other. */
const apart = (a: Times, b: Times): number => [...new Set([...a.keys(), ...b.keys()])].reduce((n, k) => n + Math.abs((a.get(k) ?? 0) - (b.get(k) ?? 0)), 0);

/** Of drafts of what `joined` is, each once, the one nearest to all others, which they started from; null for fewer than two others. */
export function startedFrom<D extends { readonly times: Times }>(joined: Times, drafts: readonly D[]): { readonly first: D; readonly others: readonly D[] } | null {
  const like = drafts.filter((d) => share(d.times.keys(), joined) >= LIKE);
  const each = like.filter((d, i) => like.findIndex((o) => apart(d.times, o.times) === 0) === i);
  const far = (d: D): number => each.reduce((n, o) => n + apart(d.times, o.times), 0);
  const first = each.toSorted((a, b) => far(a) - far(b))[0];
  return first === undefined || each.length < 3 ? null : { first, others: each.filter((d) => d !== first) };
}

const wordsIn = (l: Line): string[] => l.key.split(" ");
/** The share of the words of two lines that stand in both; two rows of one name are alike whatever else they say. */
function alike(a: Line, b: Line): number {
  const [x, y] = [wordsIn(a), wordsIn(b)];
  const words = (2 * x.filter((w) => y.includes(w)).length) / (x.length + y.length);
  return a.head !== "" && a.head === b.head ? MOST + words * MOST : words;
}

/** A line that a draft has in the place of one of the text it was made from; `was`: null for one that it puts in, `now`: null for one that it takes out. */
type Change = { readonly was: Line | null; readonly now: Line } | { readonly was: Line; readonly now: null };

/** What stands between two lines that both have: line for line where they are as many, else those most alike. A line is
 *  taken out where all that the draft has there is another one changed, and that has not taken its words in. */
function changesOf(out: readonly Line[], put: readonly Line[]): Change[] {
  if (out.length === put.length) return put.map((now, k) => ({ was: out[k] ?? null, now }));
  const left = new Set(out);
  const changes = put.map((now) => {
    const was = [...left].filter((o) => alike(o, now) >= MOST).toSorted((a, b) => alike(b, now) - alike(a, now))[0] ?? null;
    if (was !== null) left.delete(was);
    return { was, now };
  });
  const words = new Set(put.flatMap(wordsIn));
  const gone = changes.some((c) => c.was === null) ? [] : [...left].filter((o) => wordsIn(o).filter((w) => words.has(w)).length < wordsIn(o).length * MOST);
  return [...changes, ...gone.map((was) => ({ was, now: null }))];
}

/** What a draft changed in the text it was made from, and put into it, between the lines that stand once in both. */
function changed(base: Read, draft: Read): Change[] {
  const at = new Map(draft.lines.map((l) => [l.key, l.n] as const));
  const both = increasing(base.lines.flatMap((l) => (base.times.get(l.key) === 1 && draft.times.get(l.key) === 1 ? [[l.n, at.get(l.key) ?? 0] as const] : [])));
  return [...both, [base.lines.length, draft.lines.length] as const].flatMap(([i, j], k) => {
    const [i0, j0] = both[k - 1] ?? [-1, -1];
    const [stood, stands] = [base.lines.slice(i0 + 1, i), draft.lines.slice(j0 + 1, j)];
    // A line that stands elsewhere too, as a total on two slides, is another one here where it stands less often now.
    const less = (l: Line, a: Times, b: Times): boolean => (a.get(l.key) ?? 0) < (b.get(l.key) ?? 0);
    return changesOf(
      stood.filter((l) => less(l, draft.times, base.times) && !stands.some((x) => x.key === l.key)),
      stands.filter((l) => less(l, base.times, draft.times) && !stood.some((x) => x.key === l.key)),
    );
  });
}

/** Lines by those that stand one after another. */
function passages(lines: readonly Line[]): Line[][] {
  const out: Line[][] = [];
  for (const l of lines.toSorted((a, b) => a.n - b.n)) {
    const last = out.at(-1);
    if (last?.at(-1)?.n === l.n - 1) last.push(l);
    else out.push([l]);
  }
  return out;
}
/** Whether a draft has a passage of the text it was made from as it was, with nothing put in between. */
function isWhole(passage: readonly Line[], base: Read, draft: Read): boolean {
  const at = passage.flatMap((l) => (draft.times.get(l.key) === 1 ? [draft.lines.findIndex((x) => x.key === l.key) - l.n] : []));
  return passage.every((l) => draft.times.get(l.key) === base.times.get(l.key)) && new Set(at).size <= 1;
}

/** The text that two of these say they started from, where they say the same. */
export function sharedStart(starts: readonly Draft[]): Draft | null {
  const read = starts.map(readOf);
  const k = read.findIndex((a, i) => a.lines.length >= ENOUGH && read.some((b, j) => j > i && apart(a.times, b.times) === 0));
  return starts[k] ?? null;
}

/** What the document `joined` lacks of the changes of the drafts it was joined from; none where it is no such document,
 *  or the text that they all started from is not among them. */
export function lostInMerge(joined: Draft, drafts: readonly Draft[]): LostChange[] {
  const now = readOf(joined);
  const started = startedFrom(now.times, drafts.map(readOf).filter((d) => d.lines.length >= ENOUGH));
  if (started === null) return [];
  const { first: base, others } = started;
  const reads = [base, ...others];
  /** Whether nobody but `d` changed the line, in any of the places where it stands. */
  const isLeft = (d: Read, l: Line): boolean => {
    const times = base.times.get(l.key);
    return reads.every((o) => o === d || (times === 1 ? o.times.has(l.key) : o.times.get(l.key) === times));
  };
  const changes = new Map(others.map((d) => [d, changed(base, d)] as const));
  /** The passages that `d` alone took out: who changed a line of one, or put one in, wants it to stay. */
  const out = (d: Read): Line[][] =>
    passages((changes.get(d) ?? []).flatMap((c) => (c.now === null ? [c.was] : []))).filter((ls) => ls.every((l) => !textOf(d).includes(` ${l.key} `)) && others.every((o) => o === d || isWhole(ls, base, o)));
  const inIt = (d: Read): { readonly draft: Read; readonly there: number; readonly all: number } => {
    const own = [...[...d.times.keys()].filter((k) => reads.every((o) => o === d || !o.times.has(k))).map((k) => now.times.has(k)), ...out(d).flat().map((l) => !now.times.has(l.key))];
    return { draft: d, there: own.filter((is) => is).length, all: own.length };
  };
  const added = [...now.times.keys()].filter((k) => !base.times.has(k));
  const from = joinedFrom(others.map((d) => { const has = inIt(d); return { ...has, only: has.there }; }), { own: added.length, theirs: added.filter((k) => others.some((o) => o.times.has(k))).length });
  const { there, all: olds } = inIt(base);
  if (from.length === 0 || (there >= JOINED && there >= olds * MOST)) return [];

  const text = textOf(now);
  const place = new Map(now.lines.map((l) => [l.key, l.n] as const));
  /** The line of the document that says what `l` does, where one alone does. */
  const here = (l: Line | undefined): Line | undefined => (l !== undefined && now.times.get(l.key) === 1 ? now.lines[place.get(l.key) ?? -1] : undefined);
  /** The part of the document that holds the most of what a draft's part says. */
  const partHere = (part: Part): Part | undefined => {
    const held = Map.groupBy(part.lines.flatMap((l) => { const at = place.get(keyOf(l.text)); return at === undefined || now.times.get(keyOf(l.text)) !== 1 ? [] : [now.lines[at]?.part]; }), (p) => p);
    return [...held].toSorted(([, a], [, b]) => b.length - a.length)[0]?.[0];
  };
  return from.flatMap((d) => {
    const isLost = (l: Line): boolean => !text.includes(` ${l.key} `) && reads.every((o) => o === d || !o.times.has(l.key));
    const all = changes.get(d) ?? [];
    const put = new Set(all.flatMap((c) => (c.was === null && c.now !== null ? [c.now.n] : [])));
    const taken = out(d).flatMap((ls): LostChange[] => {
      const stand = ls.flatMap((l) => here(l) ?? []);
      const [first] = stand;
      return first === undefined || stand.reduce((k, l) => k + wordsIn(l).length, 0) < WORDS ? [] : [{ by: d.name, on: first.part, was: first.said, now: null, after: "", more: stand.length - 1 }];
    });
    const lost = all.flatMap(({ was, now: is }): LostChange[] => {
      if (is === null || !isLost(is)) return [];
      if (was !== null) {
        // Of a line that stands in more places the one is meant that follows what it follows in the draft.
        const old = here(was) ?? (now.times.get(was.key) === base.times.get(was.key) ? here(d.lines[is.n - 1]) : undefined);
        return old === undefined || !isLeft(d, was) ? [] : [{ by: d.name, on: old.part, was: was.said, now: is.said, after: "", more: 0 }];
      }
      // Of texts put in one after another the first is told of. A line that no draft has may say in other words what they did.
      const before = d.lines[is.n - 1];
      const slide = is.noted ? partHere(is.part) : undefined;
      if (slide !== undefined && !slide.lines.some((l) => l.noted)) {
        return (before?.noted === true && before.part === is.part) || wordsIn(is).length < WORDS ? [] : [{ by: d.name, on: slide, was: null, now: is.said, after: null, more: 0 }];
      }
      const above = here(before);
      const next = above === undefined ? undefined : now.lines[above.n + 1];
      const isBare = above !== undefined && (next === undefined || reads.some((o) => o.times.has(next.key)));
      return !isBare || put.has(is.n - 1) || wordsIn(is).length < WORDS ? [] : [{ by: d.name, on: above.part, was: null, now: is.said, after: before?.said ?? "", more: 0 }];
    });
    return [...lost, ...taken];
  });
}
