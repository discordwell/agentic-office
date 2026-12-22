// The ends of a Word file's pages in its body.md (host/page-marks.ts): worked out by the layout an open waits a few
// seconds for, or the one a save makes for its receipt, kept with the version they are of, and written again wherever
// the folder is laid out anew. A page whose end is not known gets no mark, nor does a file whose words were drawn in
// other widths than their faces have, as its pages end elsewhere for whoever opens it.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { VersionIdSchema } from "@agentic-office/contracts";
import { versionAt } from "@agentic-office/host/door";
import { marked, type PageMark } from "@agentic-office/host/page-marks";
import { readJson, writeAtomic, writeJson, type Paths } from "@agentic-office/host/state";
import type { Limit } from "./limit.ts";
import { LIBRE } from "./page-drawer.ts";
import type { Laid } from "./page-note.ts";

/** What is known of the version's pages: who laid them out, and their ends. */
export interface PageEnds {
  readonly by: string;
  readonly marks: readonly PageMark[];
}
const EndsSchema = z.strictObject({
  version: VersionIdSchema,
  by: z.string(),
  marks: z.array(z.strictObject({ anchor: z.string(), words: z.string() })),
});
const pathOf = (p: Paths): string => join(p.state, "page-ends.json");

/** The ends known of the file as it is on disk; null where it was not laid out. */
export function endsKept(p: Paths): PageEnds | null {
  const kept = readJson(pathOf(p), EndsSchema);
  return kept?.version === versionAt(p.file) ? kept : null;
}

/** Whether the folder has shown where pages end before now. */
export const hadMarks = (p: Paths): boolean => (readJson(pathOf(p), EndsSchema)?.marks.length ?? 0) > 0;

/** At most this many of a line's words say where in it a page ends. */
const WORDS = 3;

/** Each known end of the pages, as its mark. */
export function endMarks({ pages, lines, placing }: Laid): PageMark[] {
  return placing.ends.flatMap((e, i): PageMark[] => {
    const line = e === null ? undefined : lines[e.last];
    if (e === null || line === undefined) return [];
    const ends = `page ${e.page} ends`;
    if (!e.within) return [{ anchor: line.anchor, words: `${ends} here` }];
    if (line.row !== undefined) return [{ anchor: line.anchor, words: `${ends} inside this row` }];
    const drawn = (pages[i]?.lines ?? []).filter((_, k) => placing.of[i]?.[k] === e.last);
    const last = drawn.join(" ").split(/\s+/u).filter((w) => w !== "").slice(-WORDS).join(" ");
    return [{ anchor: line.anchor, words: `${ends} after "${last.replace(/[⟨⟩"]/gu, "")}"` }];
  });
}

const bodyPaths = (folder: string): string[] => [
  ...(existsSync(join(folder, "body.md")) ? ["body.md"] : []),
  ...(existsSync(join(folder, "body"))
    ? readdirSync(join(folder, "body")).filter((f) => f.endsWith(".md")).map((f) => `body/${f}`)
    : []),
];

/** The body's files brought to the marks known of the file on disk, and to none where none are; those it changed. */
export function marksWritten(p: Paths): string[] {
  const marks = endsKept(p)?.marks ?? [];
  return bodyPaths(p.folder).filter((path) => {
    const at = join(p.folder, path);
    const was = readFileSync(at, "utf8");
    const now = marked(was, marks);
    if (now !== was) writeAtomic(at, now);
    return now !== was;
  });
}

/** The ends of the pages of the file as it is on disk, kept and written into its body; the files that changed. */
export function keepEnds(p: Paths, ends: PageEnds): string[] {
  writeJson(pathOf(p), { version: versionAt(p.file), ...ends });
  return marksWritten(p);
}

/** Whose pages the marks in the body are, said where the body is given with them; none where it has none. */
export function marksSaid(p: Paths): string[] {
  const ends = endsKept(p);
  const first = ends?.marks[0];
  if (ends === null || first === undefined) return [];
  const also = ends.by === LIBRE ? "; Word can end it a line or two elsewhere" : "";
  return [`⟨${first.words}⟩ is where a page ends as ${ends.by} lays the file out${also}.`];
}

/** An open waits this long for the pages. */
const OPEN_MS = 5_000;

/** The limit of the layout an open waits for. */
export function openLimit(limit: Limit): Limit {
  const end = performance.now() + OPEN_MS;
  return {
    seconds: limit.seconds,
    left: () => Math.max(0, Math.min(limit.left(), Math.floor(end - performance.now()))),
  };
}
