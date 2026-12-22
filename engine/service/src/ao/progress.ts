// What ao says while a long command runs, before its answer: the command line prints it at once, and ao mcp sends it to
// a client that asks how a call goes (heard). A command that nobody hears says nothing.
import { AsyncLocalStorage } from "node:async_hooks";

/** A command says how far it is once it has run this long, */
const FIRST_MS = 10_000;
/** and again each time this long has passed. */
const EVERY_MS = 30_000;
/** How often a command whose work leaves the thread free is looked at. */
const LOOK_MS = 1_000;

interface Hearing {
  readonly say: (line: string) => void;
  readonly began: number;
  /** When it is next to say so. */
  next: number;
  /** What the command does now, given the whole seconds it has run. */
  doing: ((seconds: number) => string) | null;
}
const hearing = new AsyncLocalStorage<Hearing>();

function due(h: Hearing): void {
  const now = performance.now();
  if (h.doing === null || now < h.next) return;
  h.next = now + EVERY_MS;
  h.say(h.doing(Math.round((now - h.began) / 1000)));
}

/** Runs a command and tells `say` each line it says of itself before its answer. */
export async function heard<T>(say: (line: string) => void, run: () => Promise<T>): Promise<T> {
  const began = performance.now();
  const h: Hearing = { say, began, next: began + FIRST_MS, doing: null };
  const timer = setInterval(() => due(h), LOOK_MS);
  try {
    return await hearing.run(h, run);
  } finally {
    clearInterval(timer);
  }
}

/** Says `line` now; false where nobody hears it. */
export function progress(line: string): boolean {
  const h = hearing.getStore();
  h?.say(line);
  return h !== undefined;
}

/**
 * What the command does from now on, said where it has run long. The kernel's work holds the thread, so no timer runs
 * beside it: a loop over its calls says this before each.
 */
export function doing(line: (seconds: number) => string): void {
  const h = hearing.getStore();
  if (h === undefined) return;
  h.doing = line;
  due(h);
}

/** A save of a Word file with more changed lines than this, which is one stretch of work, says first that it is long. */
export const LONG_SAVE_LINES = 1500;

const ANCHORED = /^\{([0-9a-z]{6})\}/u;
const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** A line without its anchor and the look words in [ ], so that one typed again is known by its words. */
const bare = (line: string): string =>
  line
    .replace(ANCHORED, "")
    .replace(/(^\s*|\| )(?:\[[^\]]*\] ?)+(?!\()/gu, "$1")
    .trim();

/**
 * True when the folder's body files now hold under half of the anchored lines they were laid out with, by their anchors
 * or by their words: the source's files were emptied, not edited nor typed again.
 */
export function mostTaken(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): boolean {
  const lines = (files: ReadonlyMap<string, string>): string[] =>
    [...files].filter(([path]) => isBody(path)).flatMap(([, text]) => text.split("\n"));
  const anchorOf = (line: string): string => ANCHORED.exec(line)?.[1] ?? "";
  const had = lines(base).filter((l) => anchorOf(l) !== "");
  const left = lines(now);
  const [anchors, words] = [new Set(left.map(anchorOf)), new Set(left.map(bare))];
  const kept = had.filter((l) => anchors.has(anchorOf(l)) || (bare(l) !== "" && words.has(bare(l))));
  return had.length >= 8 && kept.length * 2 < had.length;
}

/** The lines that differ between the folder's files as laid out and as they are now, edited files only. */
export function changedLines(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): number {
  let n = 0;
  for (const [path, text] of now) {
    const was = base.get(path);
    if (was === undefined || was === text) continue;
    const before = new Set(was.split("\n"));
    const after = new Set(text.split("\n"));
    for (const l of after) if (!before.has(l)) n++;
    for (const l of before) if (!after.has(l)) n++;
  }
  return n;
}
