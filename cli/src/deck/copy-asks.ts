// What a copied slide's file asks of the new slide: the lines and facts of the copy that the original's file does not
// hold as they are, laid onto the new slide's file as the save's first pass left it. A line the agent copied and left
// alone asks nothing, so there the new slide's own stands: the footer deck.md gave every slide in the same save, a ⚑
// line or a fit the folder words otherwise there, what the save took off every slide. (A three-way merge by anchor.)
import { wordsAt } from "@agentic-office/service/ao/deck";
import { flagWords } from "./line-says.ts";

/** A line that starts with an anchor, a row by its first, the head or the notes line; and the lines with none under it. */
interface Block {
  readonly key: string;
  readonly line: string;
  readonly under: readonly string[];
}

const ANCHOR = /\{([a-z0-9]+)\}/u;

function keyOf(line: string): string | null {
  if (line.startsWith("#")) return "#";
  if (/^notes(?: \{[a-z0-9]+\})?:/u.test(line)) return "notes";
  return /^\s*\|/u.test(line)
    ? (ANCHOR.exec(line)?.[1] ?? null)
    : (/^\s*\{([a-z0-9]+)\}/u.exec(line)?.[1] ?? null);
}

function blocksOf(text: string): Block[] {
  const out: { key: string; line: string; under: string[] }[] = [];
  for (const line of text.split("\n")) {
    const key = keyOf(line);
    const last = out.at(-1);
    if (key !== null || last === undefined) out.push({ key: key ?? "", line, under: [] });
    else last.under.push(line);
  }
  return out;
}

/** Each item of `a` with the place in `b` of the one it is, in order, by the longest run of the same; -1 for none. */
function places(a: readonly string[], b: readonly string[]): number[] {
  const long = Array.from({ length: a.length + 1 }, () => Array.from({ length: b.length + 1 }, () => 0));
  const at = (i: number, j: number): number => long[i]?.[j] ?? 0;
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      (long[i] as number[])[j] = a[i] === b[j] ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
  const out = a.map(() => -1);
  for (let i = 0, j = 0; i < a.length && j < b.length;)
    if (a[i] === b[j]) out[i++] = j++;
    else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  return out;
}

/** `now` with what `copy` changes in `was`: what it leaves out taken out, and what it adds put in where it adds it. */
function laid(was: readonly string[], copy: readonly string[], now: readonly string[], same = (s: string): string => s): string[] {
  const [w, c, n] = [was, copy, now].map((xs) => xs.map(same)) as [string[], string[], string[]];
  const [inCopy, inNow] = [places(w, c), places(w, n)];
  const gone = new Set(w.flatMap((_, i) => (inCopy[i] === -1 && inNow[i] !== -1 ? [inNow[i]] : [])));
  const put = new Map<number, string[]>();
  copy.forEach((x, j) => {
    if (inCopy.includes(j)) return;
    // Before the next of `was` that the copy leaves out, as it stands in its place; else after the last it keeps.
    const kept = inCopy.findLastIndex((k) => k !== -1 && k < j);
    const next = inNow[kept + 1] ?? -1;
    const at = inCopy[kept + 1] === -1 && next !== -1 ? next : Math.max(-1, ...inNow.slice(0, kept + 1)) + 1;
    put.set(at, [...(put.get(at) ?? []), x]);
  });
  return [...now, null].flatMap((x, i) => [...(put.get(i) ?? []), ...(x === null || gone.has(i) ? [] : [x])]);
}

/** A line's facts and its words, which follow the `: ` after its box; null for a line of no words. */
function split(line: string): { readonly facts: string[]; readonly words: string | null } {
  const at = line.startsWith("#") ? -1 : wordsAt(line);
  return at < 0
    ? { facts: line.split(" · "), words: null }
    : { facts: line.slice(0, at).split(" · "), words: line.slice(at) };
}

/** Whether a line holds words alone after its anchor, a paragraph's, or a row's cells: it has no facts to part. */
const wordsOnly = (line: string): boolean => /^\s/u.test(line) && !/^\s*\{[a-z0-9]+\} [^:]*? · x -?\d/u.test(line);

/** A paragraph's line without its anchor. */
const bare = (line: string): string => line.replace(/\{[a-z0-9]+\} ?/u, "");

const depthOf = (line: string): number => /^\s*/u.exec(line)?.[0].length ?? 0;

/** The new slide's blocks no line of the original stands for: a piece after all it is after, a line under its piece. */
function withOwn(out: readonly Block[], now: readonly Block[], stands: ReadonlySet<string>): Block[] {
  const all = [...out];
  now.forEach((b, i) => {
    if (stands.has(b.key) || all.some((y) => y.key === b.key)) return;
    const before = now.slice(0, i);
    const parent = before.findLast((x) => depthOf(x.line) < depthOf(b.line));
    // Under a piece the copy deletes, it goes with it.
    if (parent !== undefined && !all.some((y) => y.key === parent.key)) return;
    const above = parent === undefined ? before : before.slice(before.indexOf(parent));
    const last = all.findLastIndex((y) => above.some((x) => x.key === y.key));
    all.splice(last + 1, 0, b);
  });
  return all;
}

const blockIn = (blocks: readonly Block[], key: string): Block | undefined => blocks.find((b) => b.key === key);

/** Where the new slide has a block's words, and what the save's deck.md gives it. */
interface Stands {
  /** The words are on the piece's line there, and the copy has them, as they are, on a line of their own under it. */
  readonly shown: boolean;
  /** The line of their own the words have there; null where they are on the piece's. */
  readonly own: Block | null;
  readonly footer: string;
}

/** A block of the original's as the copy asks it on the new slide, whose own is `n`. */
function blockOnto(w: Block, c: Block, n: Block, at: Stands): Block[] {
  const under = laid(w.under, c.under, n.under, flagWords);
  if (wordsOnly(c.line)) return [{ ...c, under }];
  const [was, mine, is] = [split(w.line), split(c.line), split(n.line)];
  const facts = laid(was.facts, mine.facts, is.facts).join(" · ");
  // The words the save changes for the copy go to every place that holds them (deck.slides replace), so a line left
  // alone still says its own; a footer deck.md set is the one line whose words the save gives it.
  const given =
    was.words === mine.words && at.footer !== "" && is.words === `: ${at.footer}` && /^\S+ footer\b/u.test(n.line);
  const words = given || at.shown ? is.words : mine.words;
  if (at.own === null || is.words !== null || words === null) return [{ key: c.key, line: facts + (words ?? ""), under }];
  const anchor = /^\s*\{[a-z0-9]+\} /u.exec(at.own.line)?.[0] ?? "";
  return [
    { key: c.key, line: facts, under },
    { ...at.own, line: anchor + words.slice(2) },
  ];
}

/** The files a copied slide's is laid by: the original's and the new slide's, with the original's anchors onto its own. */
export interface Copied {
  readonly original: string;
  readonly now: string;
  /** "" for a line whose words the new slide shows on its piece's own. */
  readonly to: ReadonlyMap<string, string>;
  /** The footer's words in deck.md, as this save leaves them. */
  readonly footer: string;
}

/** `copy`'s changes to the original laid onto the new slide's file. */
export function copyAsks(copy: string, { original, now, to, footer }: Copied): string {
  const number = /^#\s*\{[a-z0-9]+\} slide (\d+)/u.exec(now)?.[1] ?? "";
  const mapped = (text: string): string =>
    text
      .replace(/\{([a-z0-9]+)\}/gu, (m, a: string) => (to.get(a) ? `{${to.get(a) ?? ""}}` : m))
      // The head line says the original's place; the copy has its own.
      .replace(/^(#\s*\{[a-z0-9]+\} slide )\d+/u, `$1${number}`);
  const [was, mine, is] = [blocksOf(mapped(original)), blocksOf(mapped(copy)), blocksOf(now)];
  /** Whether `p` is a line whose words the new slide shows, as the copy has them, on the line of the piece above it. */
  const shown = (p: Block | undefined, piece: Block | undefined): boolean =>
    p !== undefined && to.get(p.key) === "" && split(piece?.line ?? "").words?.slice(2) === bare(p.line).trim();
  const out = mine.flatMap((c, i): Block[] => {
    const [w, n] = [blockIn(was, c.key), blockIn(is, c.key)];
    if (w === undefined || blockIn(mine, c.key) !== c) return [c];
    if (to.get(c.key) === "")
      return shown(c, blockIn(is, mine[i - 1]?.key ?? "")) ? [] : [{ ...c, line: bare(c.line) }];
    // What the save took off every slide, a number say, the copy asks for only where it changes its line.
    if (n === undefined) return w.line === c.line && w.under.join("\n") === c.under.join("\n") ? [] : [c];
    const next = is[is.indexOf(n) + 1];
    const own = next !== undefined && depthOf(next.line) > depthOf(n.line) && blockIn(was, next.key) === undefined;
    return blockOnto(w, c, n, { shown: shown(mine[i + 1], n), own: own ? next : null, footer });
  });
  return withOwn(out, is, new Set(was.map((b) => b.key)))
    .flatMap((b) => [b.line, ...b.under])
    .join("\n");
}
