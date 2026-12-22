// The file a line of the folder names: a picture on a slide, a PDF whose pages come in. A name is taken from the
// document's own folder first, then from the one ao was run in and from the folder ao laid the document out in, as a
// full path, with `~/` or as a file:// address. What the person sees is what counts: letters that a Mac stores in two
// parts, the narrow blank of a screenshot's name, a curly apostrophe or another case find the file where one alone
// fits. Where there is none, the nearest names there are.
import { readdirSync, statSync, type Dirent } from "node:fs";
import { homedir } from "node:os";
import { basename, dirname, extname, join, parse, relative, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";
import type { Paths } from "@agentic-office/host/state";

/** The folders a name is taken from, the document's own first. */
export const foldersOf = (p: Paths): string[] => [dirname(p.file), ...ranIn(), p.folder, join(p.folder, "slides")];

/** The folder ao was run in; none where it is gone. */
function ranIn(): string[] {
  try {
    return [process.cwd()];
  } catch {
    return [];
  }
}

const isFile = (path: string): boolean => statSync(path, { throwIfNoEntry: false })?.isFile() ?? false;

function entries(dir: string): Dirent[] {
  try {
    return readdirSync(dir, { withFileTypes: true });
  } catch {
    // No such folder, or one that may not be read: nothing in it is found.
    return [];
  }
}

/** A name as a person reads it: one form of each letter, one blank, one apostrophe, one dash, no case. */
const seen = (name: string): string =>
  name.normalize("NFKC").toLowerCase().replace(/\s+/gu, " ").replace(/[‘’ʼ]/gu, "'").replace(/[‐-―]/gu, "-");

const decoded = (s: string): string => {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
};

/** The paths `typed` may stand for, as it is written first. */
function readings(typed: string): string[] {
  const bare = typed.trim().replace(/^(["'`])(.*)\1$/u, "$2").replace(/^<(.*)>$/u, "$1");
  if (/^file:\/\//iu.test(bare)) {
    try {
      return [fileURLToPath(bare)];
    } catch {
      return [];
    }
  }
  const home = bare.replace(/^~(?=[\\/])/u, homedir());
  return [...new Set([home, decoded(home), home.replaceAll("\\", sep)])].filter((s) => s !== "");
}

/** `path` with each part matched as a person reads it; null where a part has no name like it, or two. */
function alike(path: string): string | null {
  const { root } = parse(path);
  let at = root;
  for (const part of path.slice(root.length).split(sep)) {
    const next = join(at, part);
    if (statSync(next, { throwIfNoEntry: false }) !== undefined) {
      at = next;
      continue;
    }
    const hits = entries(at).filter((e) => seen(e.name) === seen(part));
    if (hits.length !== 1) return null;
    at = join(at, hits[0]?.name ?? "");
  }
  return isFile(at) ? at : null;
}

/** The file `typed` names, as its whole path; null where there is none. */
export function fileNamed(places: readonly string[], typed: string): string | null {
  const paths = readings(typed).flatMap((name) => places.map((dir) => resolve(dir, name)));
  return paths.find(isFile) ?? paths.map(alike).find((p) => p !== null) ?? null;
}

/** A file's path as a line names it: from the document's folder, or whole where it lies far from there. */
export function nameFrom(places: readonly string[], path: string): string {
  const from = relative(places[0] ?? "", path);
  return from.startsWith(join("..", "..")) ? path : from.replaceAll("\\", "/");
}

/** How far under the document's folder the nearest names are looked for, and among how many files at most. */
const DEPTH = 4;
const FILES = 5_000;

/** The files under `dir`, those nearest to it first; hidden folders and those ao lays out left aside. */
function under(dir: string, depth: number): string[] {
  const out: string[] = [];
  let level = [dir];
  for (let d = 0; d < depth && level.length > 0; d++) {
    const next: string[] = [];
    for (const at of level)
      for (const e of entries(at)) {
        if (out.length + next.length >= FILES) return out;
        if (e.name.startsWith(".")) continue;
        if (!e.isDirectory()) out.push(join(at, e.name));
        else if (!/\.(?:ao|pages)$|^node_modules$/u.test(e.name)) next.push(join(at, e.name));
      }
    level = next;
  }
  return out;
}

const pairs = (s: string): string[] => Array.from({ length: Math.max(1, s.length - 1) }, (_, i) => s.slice(i, i + 2));

/** How alike two names are, 0 to 1: the share of their pairs of letters that both have. */
function likeness(a: string, b: string): number {
  const [xs, ys] = [pairs(a), pairs(b)];
  const left = [...ys];
  const both = xs.filter((x) => {
    const at = left.indexOf(x);
    if (at >= 0) left.splice(at, 1);
    return at >= 0;
  }).length;
  return (2 * both) / (xs.length + ys.length);
}

/** A file's name less its ending, as a person reads it. */
const stem = (path: string): string => seen(basename(path, extname(path)));

const NEAR = 0.5;
const NAMED = 3;

/**
 * The names nearest `typed` of the files that `fits` takes, as a line would write them: at most three, the most alike
 * first, from the document's folder and those under it and from the folder `typed` points to.
 */
export function nearest(places: readonly string[], typed: string, fits: (name: string) => boolean): string[] {
  const name = readings(typed)[0] ?? "";
  const own = places[0] ?? "";
  const files = new Set([...under(own, DEPTH), ...under(dirname(resolve(own, name)), 1)]);
  return [...files]
    .filter((f) => fits(basename(f)))
    .map((f) => ({ f, like: likeness(stem(f), stem(name)) }))
    .filter((x) => x.like >= NEAR)
    .toSorted((a, b) => b.like - a.like)
    .slice(0, NAMED)
    .map((x) => nameFrom(places, x.f));
}
