// What the saves of a piece of work left untrue in a file, in the parts they did not change (service/ao stale/): the
// file as the work found it is kept in its folder's state at the first save, and each save after compares with that, so
// a name changed in one save and forgotten in another place is still known two saves later. A receipt says each thing
// once; all that stands goes into the record of the file's faults.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { dateNow } from "@agentic-office/host/sidecar";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import {
  movedPlaces,
  unseenPlaces,
  untrueIn,
  untrueLines,
  wordPlaces,
  wrongSumsLine,
  type Place,
  type Untrue,
} from "@agentic-office/service/ao";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { inOneLine } from "./save-stopped.ts";
import { sessionId } from "./sessions.ts";
import type { StillFault } from "@agentic-office/service/ao/found";

type Files = ReadonlyMap<string, string>;

/** An open's line on the sums the file prints that do not work out, on a line of its own; none where all do. */
export function sumsSaid(places: readonly Place[]): string[] {
  const line = wrongSumsLine(places);
  return line === null ? [] : ["", line];
}
export const wordSums = (files: Files): string[] => sumsSaid(wordPlaces(files));

const RecordSchema = z.strictObject({
  /** The file as the last save of this work wrote it: one changed since by an undo or outside ao starts anew. */
  version: z.string(),
  session: z.nullable(z.string()),
  /** The file as the work found it, as its format keeps it. */
  found: z.string(),
  /** The keys of what a receipt said. */
  told: z.array(z.string()),
});
type Kept = z.infer<typeof RecordSchema>;

const recordIn = (p: Paths): string => join(p.state, "left-untrue.json");

/** The record where it goes on from `version` in this session; null where none does, or it does not read. */
function goingOn(p: Paths, version: string, session: string | null): Kept | null {
  try {
    const kept = readJson(recordIn(p), RecordSchema);
    return kept !== null && kept.version === version && kept.session === session ? kept : null;
  } catch {
    return null;
  }
}

/** The day of the clock ao dates by, as 2027-05-14. */
export const today = (): string => dateNow().slice(0, 10);

export interface LeftUntrue {
  /** The receipt's, on what no receipt said before. */
  readonly lines: readonly string[];
  /** Where what an earlier receipt said still stands. */
  readonly still: readonly string[];
  /** All that stands, for the record of the file's faults. */
  readonly faults: readonly StillFault[];
}

/** What changed since the file as the record keeps it; since this save's own where another ao kept it in a form of its own. */
function foundBy(kept: string | null, own: () => string, find: (found: string) => readonly Untrue[]): { readonly found: string; readonly all: readonly Untrue[] } {
  if (kept !== null)
    try {
      return { found: kept, all: find(kept) };
    } catch {
      // Not in a form this ao reads.
    }
  const found = own();
  return { found, all: find(found) };
}

/** What stands in a receipt where the reading of the changes stopped on an error: the file is written, and as good as it would be. */
const unread = (error: unknown): string => `ao could not read whether this save left other words of the file untrue: look at those that tell of what you changed. The error, a fault of ao's own: ${inOneLine(error)}`;

const faultOf = ({ key, at, seen, fix, rank, line, figures, apart, agree }: Untrue, named: boolean): StillFault => ({
  ...{ key: `untrue ${key}`, at, seen, fix: agree ?? fix, rank, named },
  ...(line === "" ? {} : { line }),
  ...(figures === undefined ? {} : { figures }),
  ...(apart === undefined ? {} : { apart }),
});

/** What one save left untrue, of which no save before it said anything. */
export function savedUntrue(all: readonly Untrue[]): LeftUntrue {
  const lines = untrueLines(all);
  return { lines, still: [], faults: all.map((u) => faultOf(u, lines.includes(u.line))) };
}

/** The file's version before a save, and the file then as its format keeps it. */
interface Before {
  readonly version: string;
  readonly found: () => string;
}

/** What the changes left untrue, read and not yet kept: the record it goes on from with it, or the reading's error. */
interface UntrueRead {
  readonly session: string | null;
  readonly kept: Kept | null;
  readonly read: ReturnType<typeof foundBy> | { readonly error: unknown };
}

function readUntrue(p: Paths, before: Before, env: NodeJS.ProcessEnv, find: (found: string) => readonly Untrue[]): UntrueRead {
  const session = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  const kept = goingOn(p, before.version, session);
  try {
    return { session, kept, read: foundBy(kept?.found ?? null, before.found, find) };
  } catch (error) {
    return { session, kept, read: { error } };
  }
}

/**
 * What the work so far left untrue. `before`: the file's version before this save, and the file then as its format
 * keeps it, and what the record goes on with after `find` where that is more; `find`: what the changes since the file so
 * kept left untrue.
 */
export function leftUntrue(
  p: Paths,
  before: Before & { readonly next?: (found: string) => string },
  env: NodeJS.ProcessEnv,
  find: (found: string) => readonly Untrue[],
): LeftUntrue {
  return keptUntrue(p, readUntrue(p, before, env, find), before.next);
}

/** What was read as a receipt says it, and the record written that the next save goes on from. */
function keptUntrue(p: Paths, { session, kept, read }: UntrueRead, after?: (found: string) => string): LeftUntrue {
  if ("error" in read) return { lines: [unread(read.error)], still: [], faults: [] };
  const { found, all } = read;
  const saidBefore = new Set(kept?.told ?? []);
  const lines = untrueLines(all.filter((u) => !saidBefore.has(u.key)));
  const told = new Set(
    all.filter((u) => saidBefore.has(u.key) || lines.includes(u.line)).map((u) => u.key),
  );
  const next = after?.(found) ?? found;
  writeJson(recordIn(p), { version: versionAt(p.file), session, found: next, told: [...told] });
  return { lines, still: all.filter((u) => saidBefore.has(u.key)).map((u) => u.at), faults: all.map((u) => faultOf(u, told.has(u.key))) };
}

const unseenIn = (bytes: Uint8Array): Place[] => {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  return opened.ok ? unseenPlaces(opened.doc) : [];
};

const WordSchema = z.object({
  files: z.record(z.string(), z.string()),
  /** The words no line of the folder shows. */
  unseen: z.array(z.string()),
});

/** A Word file as found: its folder's files and its bytes. */
const wordFound = (files: Files, bytes: Uint8Array): string =>
  JSON.stringify({ files: Object.fromEntries(files), unseen: unseenIn(bytes).map((x) => x.text) });

/**
 * What the changes since a Word file was found left untrue in it. `now`: the folder's files from the saved file;
 * `said`: the receipt so far, whose line on a property of the file is not said twice; `last`: the folder's files before
 * this save.
 */
function wordUntrue(p: Paths, now: Files, said: string, last: Files): (found: string) => Untrue[] {
  const after = wordPlaces(now).filter((x) => !(x.kind === "unseen" && said.includes(` "${x.text}", with "`)));
  // The properties styles.md shows are places of their own.
  const shown = now.get("styles.md") ?? "";
  return (found) => {
    const { files, unseen } = WordSchema.parse(JSON.parse(found));
    const left = () =>
      unseenIn(new Uint8Array(readFileSync(p.file))).filter(
        (x) => unseen.includes(x.text) && !shown.includes(`"${x.text}"`),
      );
    const before = wordPlaces(new Map(Object.entries(files)));
    const lately = movedPlaces(before, wordPlaces(last));
    return untrueIn({ before, after: movedPlaces(lately, movedPlaces(before, after)), last: lately }, left, today());
  };
}

const sameFiles = (a: Files, b: Files): boolean => {
  const other = [...b];
  return a.size === b.size && [...a].every(([path, text], i) => other[i]?.[0] === path && other[i][1] === text);
};

/** What a Word save leaves untrue, of the folder's files as the saved file has them. */
export interface WordUntrue {
  /** Reads it of these files before it is asked: the converter that lays the pages out is a program of its own. */
  ahead(now: Files): void;
  /** It, of these files, kept for the next save; read anew where they are not those read ahead. */
  of(now: Files): LeftUntrue;
}

/** `was`: the file before this save, its version, bytes and folder's files; `said`: the receipt so far. */
export function wordLeftUntrue(
  p: Paths,
  was: { readonly version: string; readonly bytes: Uint8Array; readonly files: Files },
  env: NodeJS.ProcessEnv,
  said: string,
): WordUntrue {
  const before = { version: was.version, found: () => wordFound(was.files, was.bytes) };
  const reading = (now: Files): UntrueRead => readUntrue(p, before, env, wordUntrue(p, now, said, was.files));
  let read: { readonly now: Files; readonly untrue: UntrueRead } | null = null;
  return {
    ahead(now) {
      try {
        read = { now, untrue: reading(now) };
      } catch {
        // It is told where it is asked.
      }
    },
    of: (now) => keptUntrue(p, read !== null && sameFiles(read.now, now) ? read.untrue : reading(now)),
  };
}
