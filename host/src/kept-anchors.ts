// A document's anchors kept outside its folder, by the version they name, a hash of the file's bytes: `ao close` removes
// the folder with the session's state, and the next `ao open` of the same bytes finds them, so a deck's slides' files
// and every anchor keep their names, those of what a save made or changed too. Beside them each file's path, as a hash,
// names the version last kept of it, so a file another program changed since has its anchors to go on from. Each
// format's session holds a kept map to the file before it uses it, and does without where none can be kept.
import { createHash } from "node:crypto";
import { readdirSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { AnchorMapSchema, VersionIdSchema } from "@agentic-office/contracts";
import type { AnchorMap, AnyAnchorEntry, VersionId } from "@agentic-office/types";
import type { Schema } from "@agentic-office/tools";
import { readJson, writeAtomic } from "./state.ts";

const mapsDir = (): string => join(tmpdir(), "ao-anchors");
const filesDir = (): string => join(tmpdir(), "ao-anchored");
/** Kept maps past this many lose their oldest. */
const MOST = 200;
/**
 * A map younger than this is never removed: another process's save may be between writing it and reading it back (a
 * copied slide's second pass), and a burst of saves would otherwise remove a running save's map.
 */
const FRESH_MS = 10 * 60_000;

const fileOf = (path: string): string =>
  join(filesDir(), `${createHash("sha256").update(path).digest("hex").slice(0, 32)}.json`);

/** What a kept file holds; undefined when there is none, or another program left one that does not read. */
function read<T>(path: string, schema: Schema<T>): T | undefined {
  try {
    return readJson(path, schema) ?? undefined;
  } catch {
    return undefined;
  }
}

/** The map kept for this version. */
export const keptAnchors = (version: VersionId): AnchorMap<AnyAnchorEntry> | undefined =>
  read(join(mapsDir(), `${version}.json`), AnchorMapSchema);

/** The map of the version last kept of the file at this path. */
export function lastKept(file: string): AnchorMap<AnyAnchorEntry> | undefined {
  const version = read(fileOf(file), VersionIdSchema);
  return version === undefined ? undefined : keptAnchors(version);
}

/** The oldest files of `dir` past MOST removed. */
function pruned(dir: string): void {
  const names = readdirSync(dir);
  if (names.length <= MOST) return;
  // Another process may remove a map between the listing and its stat: it is gone, and counts as such.
  const byAge = names
    .flatMap((n) => {
      const t = statSync(join(dir, n), { throwIfNoEntry: false })?.mtimeMs;
      return t === undefined ? [] : [{ n, t }];
    })
    .sort((a, b) => a.t - b.t);
  const old = byAge.slice(0, byAge.length - MOST).filter((x) => Date.now() - x.t > FRESH_MS);
  for (const { n } of old) rmSync(join(dir, n), { force: true });
}

export function keepAnchors(
  version: VersionId,
  map: AnchorMap<AnyAnchorEntry>,
  file?: string,
): void {
  // The temp folder may be another user's or full: the file's own ids and words then give the anchors again.
  try {
    writeAtomic(join(mapsDir(), `${version}.json`), JSON.stringify(map));
    pruned(mapsDir());
    if (file === undefined) return;
    writeAtomic(fileOf(file), JSON.stringify(version));
    pruned(filesDir());
  } catch {
    return;
  }
}
