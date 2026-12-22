// What the saves of a piece of work left untrue in a file, in the parts they did not change (service/ao stale/): the
// folder as the work found it is kept in its state at the first save, and each save after compares with that, so a name
// changed in one save and forgotten in another place is still known two saves later. A receipt says each thing once.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { dateNow } from "@agentic-office/host/sidecar";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import {
  unseenPlaces,
  untrueIn,
  untrueLines,
  wordPlaces,
  type Place,
  type Untrue,
} from "@agentic-office/service/ao";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { sessionId } from "./sessions.ts";
import type { StillFault } from "./still-faults.ts";

type Files = ReadonlyMap<string, string>;

const RecordSchema = z.strictObject({
  /** The file as the last save of this work wrote it: one changed since by an undo or outside ao starts anew. */
  version: z.string(),
  session: z.nullable(z.string()),
  /** The folder's files as the work found them, by path, and the words no line of them shows. */
  found: z.record(z.string(), z.string()),
  unseen: z.array(z.string()),
  /** The keys of what a receipt said. */
  told: z.array(z.string()),
});

const recordIn = (p: Paths): string => join(p.state, "left-untrue.json");

/** The record where it goes on from `version` in this session; null where none does, or it does not read. */
function goingOn(p: Paths, version: string, session: string | null): z.infer<typeof RecordSchema> | null {
  try {
    const kept = readJson(recordIn(p), RecordSchema);
    return kept !== null && kept.version === version && kept.session === session ? kept : null;
  } catch {
    return null;
  }
}

/** A file as a piece of work finds it: its folder's files, and the words no line of them shows. */
export interface Found {
  readonly files: Files;
  readonly unseen: readonly string[];
}

export interface LeftUntrue {
  /** The receipt's, on what no receipt said before. */
  readonly lines: readonly string[];
  /** All that stands, for the record of the file's faults. */
  readonly faults: readonly StillFault[];
}

/**
 * What the work so far left untrue. `before`: the file as it was before this
 * save, and its version then; `find`: what the changes since the file it is given left untrue.
 */
export function leftUntrue(
  p: Paths,
  before: { readonly version: string; readonly found: () => Found },
  env: NodeJS.ProcessEnv,
  find: (found: Found) => Untrue[],
): LeftUntrue {
  const session = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  const kept = goingOn(p, before.version, session);
  const found: Found =
    kept === null ? before.found() : { files: new Map(Object.entries(kept.found)), unseen: kept.unseen };
  const all = find(found);
  const saidBefore = new Set(kept?.told ?? []);
  const lines = untrueLines(all.filter((u) => !saidBefore.has(u.key)));
  const told = new Set(all.filter((u) => saidBefore.has(u.key) || lines.includes(u.line)).map((u) => u.key));
  writeJson(recordIn(p), {
    version: versionAt(p.file),
    session,
    found: Object.fromEntries(found.files),
    unseen: found.unseen,
    told: [...told],
  });
  const faults = all.map(({ line: _, ...u }) => ({ ...u, key: `untrue ${u.key}`, named: told.has(u.key) }));
  return { lines, faults };
}

const unseenIn = (bytes: Uint8Array): Place[] => {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  return opened.ok ? unseenPlaces(opened.doc) : [];
};

/** A Word file as found: its folder's files and its bytes. */
export const wordFound = (files: Files, bytes: Uint8Array): Found => ({
  files,
  unseen: unseenIn(bytes).map((x) => x.text),
});

/**
 * What the changes since a Word file was found left untrue in it. `now`: the folder's files from the saved file;
 * `said`: the receipt so far, whose line on a property of the file is not said twice.
 */
export function wordUntrue(p: Paths, now: Files, said: string): (found: Found) => Untrue[] {
  const after = wordPlaces(now).filter((x) => !(x.kind === "unseen" && said.includes(` "${x.text}", with "`)));
  // The properties styles.md shows are places of their own.
  const shown = now.get("styles.md") ?? "";
  return ({ files, unseen }) =>
    untrueIn(
      wordPlaces(files),
      after,
      () =>
        unseenIn(new Uint8Array(readFileSync(p.file))).filter(
          (x) => unseen.includes(x.text) && !shown.includes(`"${x.text}"`),
        ),
      dateNow().slice(0, 10),
    );
}
