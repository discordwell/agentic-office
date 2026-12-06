// A deck's anchors kept outside its folder, by the version they name, a hash of the file's bytes: `ao close` removes
// the folder with the session's state, and the next `ao open` of the same bytes finds them, so the slides' files and
// every anchor keep their names. The deck session binds a stored map to the deck before it uses it and mints anew
// when it does not fit; the Word session takes a stored map as it is, so only decks keep one.
import { readdirSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { AnchorMapSchema } from "@agentic-office/contracts";
import type { AnchorMap, AnyAnchorEntry, VersionId } from "@agentic-office/types";
import { readJson, writeAtomic } from "./state.ts";

const DIR = join(tmpdir(), "ao-anchors");
/** Kept maps past this many lose their oldest. */
const MOST = 200;
/**
 * A map younger than this is never removed: another process's save may be between writing it and reading it back (a
 * copied slide's second pass), and a burst of saves would otherwise remove a running save's map.
 */
const FRESH_MS = 10 * 60_000;

/** The map kept for this version; undefined when none is, or another program left one that does not read. */
export function keptAnchors(version: VersionId): AnchorMap<AnyAnchorEntry> | undefined {
  try {
    return readJson(join(DIR, `${version}.json`), AnchorMapSchema) ?? undefined;
  } catch {
    return undefined;
  }
}

export function keepAnchors(version: VersionId, map: AnchorMap<AnyAnchorEntry>): void {
  writeAtomic(join(DIR, `${version}.json`), JSON.stringify(map));
  const names = readdirSync(DIR);
  if (names.length <= MOST) return;
  // Another process may remove a map between the listing and its stat: it is gone, and counts as such.
  const byAge = names
    .flatMap((n) => {
      const t = statSync(join(DIR, n), { throwIfNoEntry: false })?.mtimeMs;
      return t === undefined ? [] : [{ n, t }];
    })
    .sort((a, b) => a.t - b.t);
  const old = byAge.slice(0, byAge.length - MOST).filter((x) => Date.now() - x.t > FRESH_MS);
  for (const { n } of old) rmSync(join(DIR, n), { force: true });
}
