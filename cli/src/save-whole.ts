// A save is whole or nothing. One that stops on an error puts the file's bytes back as they were before it, and the
// folder's files and state with them, so the folder still matches the file and the agent's edits wait for a save
// again. The door's kept versions stay: one more kept version is harmless, and the next turn's close drops it.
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

/** A save that stopped on an error after it wrote the file, which is put back as it was. */
export class SaveStopped extends Error {
  constructor(name: string, cause: unknown) {
    const why = cause instanceof Error ? cause.message : String(cause);
    super(
      `The save of ${name} stopped on an error after it wrote the file, so ${name} and its folder are put back as they were before the save: your edits are still in the folder, unsaved. The error: ${why}`,
      { cause },
    );
    if (cause instanceof Error && cause.stack !== undefined)
      this.stack = `${this.message}\n${cause.stack}`;
  }
}

/**
 * `save` whole or not at all: when it throws, the file and its folder are as they were before it. An error after the
 * file was written is a SaveStopped; any other goes on as it was, a store's refusal among them.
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
    if (wrote && host !== null)
      await new DiskVersionDoor(p, host.file, null).putBack(new Uint8Array(was));
    else if (wrote) writeAtomic(p.file, was);
    putFolderBack(p, folder);
    throw wrote ? new SaveStopped(p.name, error) : error;
  }
}
