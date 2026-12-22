// The files of a folder that ao lays out itself, a PDF's and a workbook's: each written under a temporary name
// and renamed, a read-only one with mode 0444, and every file the layout no longer holds removed. What the agent
// changed is what differs from the layout's own text.
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { filesUnder } from "@agentic-office/host/store";
import { isScratch } from "./working.ts";

export interface LaidFile {
  readonly text: string;
  /** Whether the agent may change it. */
  readonly editable: boolean;
}

let temps = 0;
function put(folder: string, path: string, text: string, editable: boolean): void {
  const to = join(folder, path);
  mkdirSync(dirname(to), { recursive: true });
  const temp = join(dirname(to), `.ao-${process.pid}-${++temps}`);
  writeFileSync(temp, text, { mode: editable ? 0o644 : 0o444 });
  try {
    renameSync(temp, to);
  } catch (error) {
    rmSync(temp, { force: true });
    throw error;
  }
}

/**
 * Every file of the layout, but one `keep` holds, which gets that text; a file `keep` holds that the layout lacks (one
 * the agent added) stays, and so does its scratch under work/; any other file not laid out is removed.
 */
export function writeFiles(
  folder: string,
  files: ReadonlyMap<string, LaidFile>,
  keep: ReadonlyMap<string, string> = new Map(),
): void {
  for (const path of filesUnder(folder))
    if (!files.has(path) && !keep.has(path) && !isScratch(path)) rmSync(join(folder, path));
  for (const [path, f] of files) put(folder, path, keep.get(path) ?? f.text, f.editable);
  for (const [path, text] of keep) if (!files.has(path)) put(folder, path, text, true);
}

/** A read-only file of the layout written again with the layout's text, where the agent changed or removed it. */
export const putBack = (folder: string, path: string, text: string): void =>
  put(folder, path, text, false);

/** A file the agent wrote, with `text` in place of its own. */
export const putText = (folder: string, path: string, text: string): void =>
  put(folder, path, text, true);

/** A file's text in the folder, or null when it is not there. */
export const textIn = (folder: string, path: string): string | null =>
  existsSync(join(folder, path)) ? readFileSync(join(folder, path), "utf8") : null;

/** The editable files whose text is not the layout's, and the files the layout did not write. */
export function changedFiles(
  folder: string,
  base: Readonly<Record<string, string>>,
  editable: (path: string) => boolean,
): string[] {
  const edited = Object.keys(base).filter(
    (path) => editable(path) && textIn(folder, path) !== base[path],
  );
  const added = filesUnder(folder).filter((path) => !(path in base));
  return [...edited, ...added];
}
