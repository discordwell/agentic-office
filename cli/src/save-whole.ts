// A save is whole or nothing. One that stops on an error puts the file's bytes back as they were before it, and the
// folder's files and state with them, so the folder still matches the file and the agent's edits wait for a save
// again. The door's kept versions stay: one more kept version is harmless, and the next turn's close drops it. What
// the command then says is save-stopped.ts's.
import {
  chmodSync,
  existsSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  type Stats,
} from "node:fs";
import { join, relative, sep } from "node:path";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { pathsOf, readHost, writeAtomic, type Paths } from "@agentic-office/host/state";
import { hasAnswer } from "./answered.ts";
import { SaveStopped } from "./save-stopped.ts";

interface Kept {
  readonly bytes: Buffer;
  readonly mode: number;
}

/** Every file of the folder by its path inside it, but the door's kept versions. */
function folderFiles(p: Paths): Map<string, string> {
  const out = new Map<string, string>();
  if (!existsSync(p.folder)) return out;
  const versions = `${relative(p.folder, p.versions)}${sep}`;
  for (const e of readdirSync(p.folder, { recursive: true, withFileTypes: true })) {
    if (!e.isFile()) continue;
    const path = join(e.parentPath, e.name);
    const rel = relative(p.folder, path);
    if (!rel.startsWith(versions)) out.set(rel, path);
  }
  return out;
}

const kept = (path: string, s: Stats = statSync(path)): Kept => ({
  bytes: readFileSync(path),
  mode: s.mode & 0o777,
});

/** The folder's files put back as `was` holds them: a file the save added goes, a changed one gets its bytes back. */
function putFolderBack(p: Paths, was: ReadonlyMap<string, Kept>): void {
  for (const [rel, path] of folderFiles(p)) if (!was.has(rel)) rmSync(path, { force: true });
  for (const [rel, k] of was) {
    const path = join(p.folder, rel);
    if (existsSync(path) && readFileSync(path).equals(k.bytes)) continue;
    writeAtomic(path, k.bytes);
    chmodSync(path, k.mode);
  }
}

/**
 * `save` whole or not at all: when it throws, the file and its folder are as they were before it, and the error is a
 * SaveStopped, which says so. One before the file was written that has a command's answer of its own, a store's
 * refusal or a right this user has not got, goes on as it was.
 */
export async function savedWhole<T>(file: string, save: () => Promise<T>): Promise<T> {
  const p = pathsOf(file);
  const was = existsSync(p.file) ? readFileSync(p.file) : null;
  const folder = new Map([...folderFiles(p)].map(([rel, path]) => [rel, kept(path)] as const));
  try {
    return await save();
  } catch (error) {
    const wrote = was !== null && existsSync(p.file) && !readFileSync(p.file).equals(was);
    const host = readHost(p);
    try {
      if (wrote && host !== null)
        await new DiskVersionDoor(p, host.file, null).putBack(new Uint8Array(was));
      else if (wrote) writeAtomic(p.file, was);
      putFolderBack(p, folder);
    } catch (stuck) {
      throw new SaveStopped(p.name, error, { left: stuck });
    }
    throw wrote || !hasAnswer(error) ? new SaveStopped(p.name, error, wrote ? "put back" : "not written") : error;
  }
}
