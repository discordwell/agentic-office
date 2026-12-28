// A deck opened again after another program changed its file: every slide, piece and paragraph then has a new anchor, so
// what ao open keeps by them (faults.ts) names none, and each fault the deck had at the first open would be called new.
// The kept anchors are written anew here, each as that of the line that stands for its own in the folder laid out now:
// the same line, else one that starts the same, on the same slide. What stands for none was changed or taken out there.
import type { Paths } from "@agentic-office/host/state";
import { reanchorOpened } from "./faults.ts";
import type { DeckBase } from "@agentic-office/deck/folder";
import { MASTER_MD } from "@agentic-office/deck/master-text";

const ANCHOR = /\{([a-z0-9]+)\}/gu;
const bare = (s: string): string => s.replace(ANCHOR, "{}");
const anchorsIn = (s: string): string[] => [...s.matchAll(ANCHOR)].map((m) => m[1] ?? "");

/** Each of `was` with the first left of `now` that has its name: by the first of `names`, those left by the next. */
function paired(
  was: readonly string[],
  now: readonly string[],
  names: readonly ((x: string) => string)[],
): (readonly [string, string])[] {
  const out: (readonly [string, string])[] = [];
  let left = [...was];
  const free = [...now];
  for (const name of names)
    left = left.filter((x) => {
      const y = free.find((z) => name(z) === name(x));
      if (y === undefined) return true;
      free.splice(free.indexOf(y), 1);
      out.push([x, y]);
      return false;
    });
  return out;
}

/** A slide file's title, its line and the words under it, with no anchor and no box. */
const titleOf = (text: string): string =>
  bare(/^\{[a-z0-9]+\} title\b.*(?:\n {2}\{.*)*/mu.exec(text)?.[0] ?? "").replace(/ · [^:\n]*/gu, "");

/** The start of a piece's line, before its box, its facts and its words. */
const startOf = (line: string): string => bare(line).split(/ · |: /u)[0] ?? "";

/** The lines of a file that are a piece's, a paragraph's, a row's or the notes', by the anchor each starts with. */
const ownLines = (text: string): string[] =>
  text.split("\n").filter((l) => /^\s*(?:(?:notes )?\{[a-z0-9]+\}|\| \{)/u.test(l));

/** Each anchor of a file as the one that stands for it in the same file laid out now. */
function linesPaired(was: string, now: string): (readonly [string, string])[] {
  return paired(ownLines(was), ownLines(now), [bare, startOf]).flatMap(([x, y]) => {
    const [a, b] = [anchorsIn(x), anchorsIn(y)];
    // A line that changed names other pieces than it did: its own anchor alone is the same line's.
    return a.slice(0, bare(x) === bare(y) ? a.length : 1).map((k, i) => [k, b[i] ?? k] as const);
  });
}

/**
 * What the first open kept, its anchors written as those of the deck laid out `now`, where that deck has none of those
 * of `was`, the folder before. Whether it did: the deck is then laid out once more, as its flags go by what was kept.
 */
export function keptAnew(p: Paths, was: DeckBase, now: DeckBase): boolean {
  const had = new Set(was.slides.map((s) => s.anchor));
  if (now.slides.some((s) => had.has(s.anchor))) return false;
  const text = (b: DeckBase): string[] => b.slides.map((s) => b.files[s.file] ?? "");
  const slides = paired(text(was), text(now), [bare, titleOf, () => ""]);
  const to = new Map(
    [...slides, [was.files[MASTER_MD] ?? "", now.files[MASTER_MD] ?? ""] as const].flatMap(([x, y]) => [
      [anchorsIn(x)[0] ?? "", anchorsIn(y)[0] ?? ""] as const,
      ...linesPaired(x, y),
    ]),
  );
  reanchorOpened(p, to);
  return true;
}
