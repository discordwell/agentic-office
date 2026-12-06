// How a long body is split: body.md when it fits, else one file per top-level section, short ones sharing a file
// while it fits, a long one cut at its next headings and then between units; a table is never cut.
import type { AnchorId } from "@agentic-office/types";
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

const sizeOf = (units: readonly Unit[]): { readonly chars: number; readonly lines: number } => {
  let chars = 0;
  let lines = 0;
  for (const u of units)
    for (const l of u.lines) {
      chars += Array.from(l).length + 1;
      lines += 1;
    }
  return { chars, lines };
};
const fits = (units: readonly Unit[], cap: Cap): boolean => {
  const s = sizeOf(units);
  return s.chars <= cap.chars && s.lines <= cap.lines;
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
  readonly fileOf: ReadonlyMap<AnchorId, string>;
}

/**
 * The body in the turn's files, since names are fixed for the turn and the fence lists the files the turn opened with:
 * a block stays in its file, a new one joins the block before it, and a file whose blocks are gone stays empty.
 */
export function splitAs(units: readonly Unit[], layout: Layout): BodyFile[] {
  const index = new Map(layout.paths.map((p, i) => [p, i] as const));
  const files = layout.paths.map((path) => ({ path, units: [] as Unit[] }));
  let at = 0;
  for (const u of units) {
    const known = u.placed.flatMap((p) => {
      const i = index.get(layout.fileOf.get(p.anchor) ?? "");
      return i === undefined ? [] : [i];
    });
    at = Math.max(at, known[0] ?? at);
    files[at]?.units.push(u);
  }
  return files;
}

/** The body as files: body.md when it fits the cap, else body/NN-slug.md files in order. */
export function splitBody(units: readonly Unit[], cap: Cap): BodyFile[] {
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
