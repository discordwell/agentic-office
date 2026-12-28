// How a long body is split: body.md when it fits, else one file per top-level section, short ones sharing a file
// while it fits, a long one cut at its next headings and then between units; a table is never cut.
import type { AnchorId } from "@agentic-office/types";
import { increasing } from "../../../core/compare/align.ts";
import type { Unit } from "./body.ts";

export interface BodyFile {
  readonly path: string;
  readonly units: readonly Unit[];
}
export interface Cap {
  /** Characters, the final newline included: FolderSwitches.fileChars. */
  readonly chars: number;
  readonly lines: number;
}

/** The most lines a body file holds, so one Read returns the whole file. */
export const FILE_LINES = 300;

const CHARS = new WeakMap<Unit, number>();
/** The characters of a unit's lines, the newlines included. */
function charsOf(u: Unit): number {
  const had = CHARS.get(u);
  if (had !== undefined) return had;
  let chars = u.lines.length;
  for (const l of u.lines) for (const _ of l) chars++;
  CHARS.set(u, chars);
  return chars;
}
const fits = (units: readonly Unit[], cap: Cap): boolean => {
  const within = (most: number, of: (u: Unit) => number): boolean => {
    let n = 0;
    return units.every((u) => (n += of(u)) <= most);
  };
  return within(cap.lines, (u) => u.lines.length) && (cap.chars === Number.POSITIVE_INFINITY || within(cap.chars, charsOf));
};

/** Units cut before each heading of `level`: what comes before the first is the first part. */
function cutAtHeadings(units: readonly Unit[], level: number): Unit[][] {
  const parts: Unit[][] = [[]];
  for (const u of units) {
    if (u.heading?.level === level && (parts.at(-1)?.length ?? 0) > 0) parts.push([]);
    parts.at(-1)?.push(u);
  }
  return parts.filter((p) => p.length > 0);
}

/** Parts joined in order while each file fits. A part that is too long alone stays alone. */
function pack(parts: readonly Unit[][], cap: Cap): Unit[][] {
  const out: Unit[][] = [];
  for (const p of parts) {
    const last = out.at(-1);
    if (last !== undefined && fits([...last, ...p], cap)) last.push(...p);
    else out.push([...p]);
  }
  return out;
}

/** A section's files: whole when it fits, else cut at its next headings, then between units. */
function sectionFiles(units: readonly Unit[], cap: Cap): Unit[][] {
  if (fits(units, cap)) return [[...units]];
  const own = units[0]?.heading?.level ?? 0;
  const next = Math.min(
    ...units.flatMap((u) => (u.heading !== null && u.heading.level > own ? [u.heading.level] : [])),
  );
  const parts = Number.isFinite(next) ? cutAtHeadings(units, next) : [];
  if (parts.length > 1)
    return pack(parts, cap).flatMap((p) => (fits(p, cap) ? [p] : sectionFiles(p, cap)));
  return pack(
    units.map((u) => [u]),
    cap,
  );
}

/** A heading's words as a file name's slug: lower-case ASCII letters and digits joined by hyphens, at most 32. */
export function slugOf(words: string): string {
  const plain = words
    .replace(/^\s*[\dIVXivx]+(?:[.)]\d*)*[.)]?\s+/u, "")
    .normalize("NFKD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/gu, "-")
    .replace(/^-+|-+$/gu, "");
  const cut = plain.slice(0, 32).replace(/-+$/u, "");
  return cut === "" ? "section" : cut;
}

/** A turn's body files: their paths in order, and the file each block of the last rendering was in. */
export interface Layout {
  readonly paths: readonly string[];
  readonly fileOf: Pick<ReadonlyMap<AnchorId, string>, "get">;
  /**
   * After a save, the files that hold a line it refused: the body is laid out anew, as an open of the saved file lays
   * it out, unless that gives one of these files other blocks than the turn's files give it.
   */
  readonly refusedIn?: ReadonlySet<string>;
}

/**
 * The body in the turn's files, since names are fixed for the turn and the fence lists the files the turn opened with:
 * a block stays in its file, a new one joins the block before it, and a file whose blocks are gone stays empty. So does
 * a table moved whole from one file to another join the block before it: the files' order without it is the turn's.
 */
function splitAs(units: readonly Unit[], layout: Layout): BodyFile[] {
  const index = new Map(layout.paths.map((p, i) => [p, i] as const));
  const files = layout.paths.map((path) => ({ path, units: [] as Unit[] }));
  const fileOf = units.map((u) => {
    for (const p of u.placed) {
      const i = index.get(layout.fileOf.get(p.anchor) ?? "");
      if (i !== undefined) return i;
    }
    return null;
  });
  const stays = inOrder(fileOf) ? fileOf : leftInOrder(fileOf);
  let at = 0;
  units.forEach((u, k) => {
    at = stays[k] ?? at;
    files[at]?.units.push(u);
  });
  return files;
}

/** Whether no unit stands after one of a later file. */
function inOrder(fileOf: readonly (number | null)[]): boolean {
  let last = 0;
  return fileOf.every((i) => i === null || (i >= last && ((last = i), true)));
}

/** The units' files, null for each that has to go to another for the files to stand in their order. */
function leftInOrder(fileOf: readonly (number | null)[]): (number | null)[] {
  const known = fileOf.flatMap((i, k): [number, number][] => (i === null ? [] : [[k, i * fileOf.length + k]]));
  const left = new Set(increasing(known).map(([k]) => k));
  return fileOf.map((i, k) => (left.has(k) ? i : null));
}

/**
 * The body's files: laid out anew with no layout, in the turn's files with one, and after a save anew unless that
 * moves a block into or out of a file holding a refused line. That file stays as the agent left it, so a block moved
 * would be in two files or in none: the body then keeps the turn's files until a save writes every line.
 */
export function splitOf(units: readonly Unit[], cap: Cap, layout?: Layout): BodyFile[] {
  if (layout === undefined) return splitBody(units, cap);
  const turn = splitAs(units, layout);
  if (layout.refusedIn === undefined) return turn;
  const fresh = splitBody(units, cap);
  const blocks = (files: readonly BodyFile[], path: string): readonly Unit[] | undefined =>
    files.find((f) => f.path === path)?.units;
  const kept = (path: string): boolean => {
    const now = blocks(fresh, path);
    const was = blocks(turn, path);
    return now !== undefined && was?.length === now.length && now.every((u, i) => u === was[i]);
  };
  return [...layout.refusedIn].filter((path) => layout.paths.includes(path)).every(kept)
    ? fresh
    : turn;
}

/**
 * A body file's name: its section's number and slug, and which of that section's files it is, the first unnumbered; an
 * agent's own file may put a letter after the number, `body/01a-terms.md`, to stand after that section's.
 */
const NAME = /^body\/(\d+)([a-z]?)-([^.]*)(?:\.(\d+))?\.md$/u;
const wide = (n: string): string => n.padStart(6, "0");
const sorted = (path: string): string =>
  path.replace(
    NAME,
    (_, nn: string, letter: string, slug: string, k: string | undefined) =>
      `body/${wide(nn)}${letter}-${slug}.${wide(k ?? "1")}.md`,
  );

/**
 * Two folder paths in the document's order, for a sort: the body's files as splitBody numbers them, which their names
 * as plain text do not give ("01-rota.2.md" sorts before "01-rota.md", "01-rota.10.md" before "01-rota.2.md"), and any
 * other path by its text.
 */
export function inFolderOrder(a: string, b: string): number {
  const [x, y] = [sorted(a), sorted(b)];
  return x < y ? -1 : x > y ? 1 : 0;
}

/** The body as files: body.md when it fits the cap, else body/NN-slug.md files in order. */
function splitBody(units: readonly Unit[], cap: Cap): BodyFile[] {
  if (fits(units, cap)) return [{ path: "body.md", units }];
  const top = Math.min(...units.flatMap((u) => (u.heading === null ? [] : [u.heading.level])));
  const sections = Number.isFinite(top) ? cutAtHeadings(units, top) : [[...units]];
  const start = sections[0]?.[0]?.heading?.level === top ? [] : (sections.shift() ?? []);
  const groups = pack(sections, cap);
  const files: BodyFile[] = [];
  const name = (nn: string, slug: string, parts: Unit[][]): void =>
    parts.forEach((p, k) =>
      files.push({ path: `body/${nn}-${slug}${k === 0 ? "" : `.${k + 1}`}.md`, units: p }),
    );
  if (start.length > 0) name("00", "start", sectionFiles(start, cap));
  const used = new Map<string, number>();
  groups.forEach((g, i) => {
    const base = slugOf(g[0]?.heading?.words ?? "");
    const seen = (used.get(base) ?? 0) + 1;
    used.set(base, seen);
    name(
      String(i + 1).padStart(2, "0"),
      seen === 1 ? base : `${base}-${seen}`,
      sectionFiles(g, cap),
    );
  });
  return files;
}
