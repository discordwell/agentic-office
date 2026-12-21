// How to work with any format's folder, which every open prints under its first line and every save that finds
// scratch inside the folder repeats: a request's edits and its save go in one message, and scripts and scratch files go
// in one folder named by its full path, beside the folder and not in it, since ao close removes the folder. A close
// moves a work/ folder it finds inside there first, so no close removes a scratch file, and says that folder is left.
import { cpSync, existsSync, mkdirSync, readdirSync, renameSync, rmSync, statSync, type Dirent } from "node:fs";
import { dirname, join } from "node:path";
import { aoHost } from "@agentic-office/host/host";
import { pathsOf, type Paths } from "@agentic-office/host/state";

/** Where scripts and scratch files go: the host's folder for them, else work/ beside the file. */
const scratchOf = (p: Paths): string => aoHost().scratch?.(p.file) ?? join(dirname(p.file), "work");

export const workingLine = (p: Paths): string =>
  `Make a request's edits and its ao save in one message: the calls of one message run in order, so the edits land before the save. Scripts and scratch files go in ${scratchOf(p)}/ only, not in this folder, which ao close removes.`;

/** A path of the folder under work/: the agent's scratch, which a save neither reads nor removes. */
export const isScratch = (path: string): boolean => path.split("/")[0] === "work";

/** A save's answer, with a line naming where scripts and scratch go while the folder holds a work/ folder. */
export function withScratchNote<S extends { readonly text: string }>(file: string, s: S): S {
  const p = pathsOf(file);
  if (!existsSync(join(p.folder, "work"))) return s;
  const note = `${p.folder}/work/ is no part of the document: scripts and scratch files go in ${scratchOf(p)}/, beside the folder, and ao close moves them there before it removes the folder.`;
  return { ...s, text: `${s.text}\n${note}` };
}

/** How many files a folder beside the document holds, at any depth; one ao may not read counts as holding none. */
export function filesIn(dir: string): number {
  let held: Dirent[];
  try {
    held = readdirSync(dir, { withFileTypes: true });
  } catch {
    return 0;
  }
  return held.reduce((n, e) => n + (e.isDirectory() ? filesIn(join(dir, e.name)) : 1), 0);
}

/**
 * The line a close adds while the folder where scripts and scratch files go holds files: it is left there, and the
 * agent that wrote them removes them before it finishes, since they sit beside the files a person sends. A close never
 * removes it itself, as a folder of that name may be a person's own. null: none, or empty.
 */
export function scratchLeft(p: Paths): string | null {
  const dir = scratchOf(p);
  if (!existsSync(dir) || !statSync(dir).isDirectory()) return null;
  const n = filesIn(dir);
  if (n === 0) return null;
  return `Left: ${dir}/ holds ${n} ${n === 1 ? "file" : "files"}. Scripts and scratch files you wrote for this work are no part of what was asked for, and sit beside the files to send: remove them before you finish, rm -r "${dir}" where nothing in it was there before or is part of the result. A close leaves the folder itself, as one of that name may be a person's own.`;
}

/** One file or folder moved, across file systems too. */
function moved(from: string, to: string): void {
  try {
    renameSync(from, to);
  } catch {
    cpSync(from, to, { recursive: true });
    rmSync(from, { recursive: true, force: true });
  }
}

/**
 * The folder's work/ moved to where scripts and scratch files go, before a close removes the folder: what was done,
 * or why the close stops (`ok` false), as a file there of the same name would be replaced. null: the folder has none.
 */
export function scratchOut(p: Paths): { readonly ok: boolean; readonly said: string } | null {
  const from = join(p.folder, "work");
  if (!existsSync(from)) return null;
  const to = scratchOf(p);
  const dir = statSync(from).isDirectory();
  const pairs = dir
    ? readdirSync(from).map((n) => [join(from, n), join(to, n)] as const)
    : [[from, to] as const];
  if (pairs.length === 0) return null;
  const taken = pairs.filter(([, there]) => existsSync(there)).map(([, there]) => there);
  if (taken.length > 0)
    return {
      ok: false,
      said: `Not closed: ${from}/ holds scratch files, which a close moves to ${to}/, where ${taken.join(", ")} already ${taken.length === 1 ? "is" : "are"}: move or rename them, then close again.`,
    };
  if (dir) mkdirSync(to, { recursive: true });
  for (const [here, there] of pairs) moved(here, there);
  return { ok: true, said: `Moved ${from}/ to ${to}/, where scripts and scratch files go.` };
}
