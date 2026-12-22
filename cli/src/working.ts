// How to work with any format's folder, which every open prints under its first line and every save that finds
// scratch inside the folder repeats: a request's edits and its save go in one message, and scripts and scratch files go
// in one folder named by its full path, beside the folder and not in it, since ao close removes the folder. A close
// moves a work/ folder it finds inside there first, and takes the one beside the file away once nothing but pages ao drew
// is in it, so no close removes a file the agent wrote.
import {
  cpSync,
  existsSync,
  lstatSync,
  mkdirSync,
  readdirSync,
  renameSync,
  rmdirSync,
  rmSync,
  statSync,
  unlinkSync,
  type Dirent,
} from "node:fs";
import { dirname, join } from "node:path";
import { plural } from "@agentic-office/contracts/view";
import { aoHost } from "@agentic-office/host/host";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { stampOf } from "./scratch-drawn.ts";
import { shellInside } from "./shell-folder.ts";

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

/** Every file under `dir`, by path; throws where a folder there cannot be read. */
const allUnder = (dir: string): string[] =>
  readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? allUnder(join(dir, e.name)) : [join(dir, e.name)],
  );

/** `dir` and the empty folders in it removed; throws where one still holds a file. */
function removedEmpty(dir: string): void {
  for (const e of readdirSync(dir, { withFileTypes: true }))
    if (e.isDirectory()) removedEmpty(join(dir, e.name));
  rmdirSync(dir);
}

/** What a close did with the folder for scratch files: the line it adds, if any, and the folder where it is gone. */
export interface ScratchEnd {
  readonly said: string | null;
  readonly gone: readonly string[];
}

/**
 * work/ beside the file taken away with a close where it is empty or holds only `drawn`, the images looks drew there
 * as they stood then; an empty one goes unsaid. One that holds any other file is left and named: the agent that wrote
 * them removes them before it finishes, since they sit beside the files a person sends, and a folder of that name may
 * be a person's own. A host's own folder for scratch files stays, and so does work/ while `others` of its files are
 * open, whose scripts go there too.
 */
export function scratchEnd(p: Paths, drawn: ReadonlyMap<string, string>, others: boolean): ScratchEnd {
  const dir = scratchOf(p);
  const own = lstatSync(dir, { throwIfNoEntry: false })?.isDirectory() === true;
  if (aoHost().scratch !== undefined || others || !own) return left(dir);
  try {
    const files = allUnder(dir);
    if (files.some((f) => drawn.get(f) !== stampOf(f))) return left(dir);
    if (shellInside(dir))
      return files.length > 0
        ? left(dir)
        : {
            said: `Left: ${dir}/, empty, since your shell is in it: run cd "${dirname(dir)}" && rmdir "${dir}" to remove it too.`,
            gone: [],
          };
    for (const f of files) unlinkSync(f);
    removedEmpty(dir);
    const pages = plural(files.length, "page image");
    return {
      said: files.length === 0 ? null : `Removed ${dir}/ too: it held only ${pages} that ao look drew.`,
      gone: [dir],
    };
  } catch {
    return left(dir);
  }
}

/** The folder for scratch files left as it is, named while it holds files. */
function left(dir: string): ScratchEnd {
  const n = existsSync(dir) && statSync(dir).isDirectory() ? filesIn(dir) : 0;
  return {
    said:
      n === 0
        ? null
        : `Left: ${dir}/ holds ${plural(n, "file")}. Scripts and scratch files you wrote for this work are no part of what was asked for, and sit beside the files to send: remove them before you finish, rm -r "${dir}" where nothing in it was there before or is part of the result. A close removes none of them, as a folder of that name may be a person's own.`,
    gone: [],
  };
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
