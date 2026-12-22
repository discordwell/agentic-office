// The saves ao undo can take back, kept for a day once a close has removed the file's folder: the folder's undo
// record and each version it goes back to, in ao's folder (assets.ts aoData) in one only the person can read, under a
// name made from the file's path. An undo of a file with no folder reads them there; a folder laid out again since
// takes them up at its first undo or its next close, where it goes on from the last of them. Beside them stands what the
// folder's state knew of the faults its saves left, for the next open of the same session to go on from. A file of a
// host's store keeps none: its versions are the store's.
import { createHash } from "node:crypto";
import { copyFileSync, existsSync, mkdirSync, readdirSync, realpathSync, rmSync, statSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { keptBytes, versionAt, versionsCopied } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { keptAnchors } from "@agentic-office/host/kept-anchors";
import { readHost, readJson, readUndos, writeAtomic, writeJson, writeUndos, type Paths, type Undo } from "@agentic-office/host/state";
import { aoData, aoFolders } from "../build/assets.ts";
import { sessionId } from "./sessions.ts";
import type { Said } from "./verbs.ts";

const DAY_MS = 24 * 60 * 60_000;
/** Closed files past this many lose their oldest, unless it is younger than FRESH_MS (host/kept-anchors.ts). */
const MOST = 20;
const FRESH_MS = 10 * 60_000;

/** What a folder's state knows of faults: those the deck came with (deck/faults.ts), and those its saves left. */
const FAULTS = ["deck-opened.json", "still-faults.json"];
const LeftSchema = z.strictObject({ by: z.nullable(z.string()) });
const leftBy = (state: string): string => join(state, "left-by.json");
const session = (): string | null => sessionId(process.env["CLAUDE_CODE_SESSION_ID"]);

function faultsCopied(from: string, to: string): void {
  for (const name of FAULTS)
    if (existsSync(join(from, name))) copyFileSync(join(from, name), join(to, name));
}

const versionsOf = (undos: readonly Undo[]) => undos.map((u) => u.before);

/** What a close keeps of a file: its saves for ao undo, and the file as it was given (given-file.ts). */
type Kind = "undo" | "given";

/** Where a closed file's state of one kind is kept in one of ao's folders. */
const stateIn = (data: string, p: Paths, kind: Kind): string =>
  join(data, kind, createHash("sha256").update(realpathSync(p.file)).digest("hex").slice(0, 32));

/** The states of one kind the file's last close kept, not a day old, in each of ao's folders. */
export function closedStates(p: Paths, kind: Kind): string[] {
  if (!existsSync(p.file)) return [];
  return aoFolders(process.env)
    .map((data) => stateIn(data, p, kind))
    .filter((state) => {
      const at = statSync(state, { throwIfNoEntry: false });
      return at !== undefined && Date.now() - at.mtimeMs <= DAY_MS;
    });
}

/** A closing file's state of one kind written anew by `write` in ao's folder `data`; what is past its day there goes. */
export function stateKept(data: string, p: Paths, kind: Kind, write: (state: string) => void): void {
  const state = stateIn(data, p, kind);
  mkdirSync(join(data, kind), { recursive: true, mode: 0o700 });
  rmSync(state, { recursive: true, force: true });
  write(state);
  swept(join(data, kind));
}

const pathsAt = (p: Paths, state: string): Paths => ({ ...p, state, versions: join(state, "versions") });

/** The saves kept from the file's last close, not a day old; null when none are, or they do not read. */
function keptOf(p: Paths): { readonly at: Paths; readonly undos: Undo[] } | null {
  for (const state of closedStates(p, "undo")) {
    const at = pathsAt(p, state);
    try {
      const undos = readUndos(at);
      if (undos.length > 0) return { at, undos };
    } catch {
      // Those kept there do not read.
    }
  }
  return null;
}

/** Whether the file is as the last save of its closed folder left it. */
export const asClosed = (p: Paths): boolean => keptOf(p)?.undos.at(-1)?.after === versionAt(p.file);

/** The closed files' saves past their day removed, and the oldest past MOST. */
function swept(dir: string): void {
  const byAge = readdirSync(dir)
    .map((n) => ({ n, age: Date.now() - (statSync(join(dir, n), { throwIfNoEntry: false })?.mtimeMs ?? 0) }))
    .sort((a, b) => a.age - b.age);
  for (const [k, { n, age }] of byAge.entries())
    if (age > DAY_MS || (k >= MOST && age > FRESH_MS)) rmSync(join(dir, n), { recursive: true, force: true });
}

/** The saves ao undo can take back in the file's folder: its own, after those kept from the last close they go on from. */
export function undosOf(p: Paths): Undo[] {
  const own = readUndos(p);
  const kept = keptOf(p);
  if (kept === null || kept.undos.at(-1)?.after !== (own[0]?.before ?? versionAt(p.file))) return own;
  versionsCopied(kept.at, p, versionsOf(kept.undos));
  writeUndos(p, [...kept.undos, ...own]);
  rmSync(kept.at.state, { recursive: true, force: true });
  return readUndos(p);
}

/** A closing folder's saves kept for ao undo, before the folder goes; what the close says of them, if there are any. */
export function undosKept(p: Paths): string[] {
  if (readHost(p) === null || !existsSync(p.file)) return [];
  const undos = undosOf(p);
  if (undos.length === 0 || undos.at(-1)?.after !== versionAt(p.file)) return [];
  const gone = `ao undo cannot take back a save of ${p.name} from now on: what it puts back went with the folder.`;
  if (aoHost().store(p.file) !== null) return [gone];
  try {
    stateKept(aoData(process.env), p, "undo", (state) => {
      const at = pathsAt(p, state);
      versionsCopied(p, at, versionsOf(undos));
      writeUndos(at, undos);
      faultsCopied(p.state, state);
      writeJson(leftBy(state), { by: session() });
    });
  } catch {
    return [gone];
  }
  return [
    `For a day ao keeps ${p.name} as it was before ${undos.length === 1 ? "its last save" : `each of its last ${undos.length} saves`}. The person has no ao: tell them they can ask you to put it back, which ao undo does.`,
  ];
}

/**
 * Before a file with no folder is laid out: what its last folder knew of faults, where this session closed that one and
 * nothing changed the file since, so a fault its work left is not taken for one the file came with.
 */
export function faultsTakenUp(p: Paths): void {
  const kept = keptOf(p);
  if (kept === null) return;
  const version = versionAt(p.file);
  // Faults are kept by their pieces' anchors, which the file has again only while they are kept too.
  if (kept.undos.at(-1)?.after !== version || keptAnchors(version) === undefined) return;
  if (readJson(leftBy(kept.at.state), LeftSchema)?.by !== session()) return;
  mkdirSync(p.state, { recursive: true });
  faultsCopied(kept.at.state, p.state);
}

/** ao undo on a file with no folder: put back as it was before the last save its closed folder made. */
export function undoneClosed(p: Paths): Said {
  const kept = keptOf(p);
  const last = kept?.undos.at(-1);
  if (kept === null || last === undefined)
    return {
      exit: 0,
      text: `Nothing to undo: no save of ${p.name} is kept. ao keeps a closed file's saves for a day.`,
    };
  if (versionAt(p.file) !== last.after)
    return {
      exit: 1,
      text: `Not undone: ${p.name} changed on disk since its last save with ao, and is left as it is.`,
    };
  const was = keptBytes(kept.at, last.before);
  if (was === null) return { exit: 1, text: `Not undone: ${p.name} as it was before its last save is no longer kept.` };
  writeAtomic(p.file, was);
  const left = kept.undos.slice(0, -1);
  if (left.length > 0) writeUndos(kept.at, left);
  else rmSync(kept.at.state, { recursive: true, force: true });
  return {
    exit: 0,
    text: `Undone: ${p.name} is back as it was before its last save. Its folder stays closed: ao open "${p.name}" lays it out.`,
  };
}
