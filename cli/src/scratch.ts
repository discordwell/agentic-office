// The folder for an agent's scripts and scratch files: one a document in the system's temporary folder, so none of it
// lies among a person's files, the same at every open of the document. An open makes it and names it. The close takes
// away what ao knows as scratch there, then the folder, and names once each file it does not know, which stays. A
// work/ folder an agent made inside the document's folder is emptied into it first, and one it made beside the
// document is as ao named it before: gone where nothing but pages ao drew is in it, else named.
import { createHash } from "node:crypto";
import {
  cpSync,
  existsSync,
  lstatSync,
  mkdirSync,
  readdirSync,
  realpathSync,
  renameSync,
  rmdirSync,
  rmSync,
  statSync,
  unlinkSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import { andList } from "@agentic-office/contracts/pdf-view";
import { plural } from "@agentic-office/contracts/view";
import { aoHost } from "@agentic-office/host/host";
import { pathsOf, readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { z } from "zod";
import { aosOwn, besidesOwn, holdsOwn } from "./own-folder.ts";
import { drawnOut, stampOf } from "./scratch-drawn.ts";
import { knownAsScratch, listed } from "./scratch-files.ts";
import { removedAll, shellInside } from "./shell-folder.ts";

/**
 * What a document's open found: the scratch folder it named, null for work/ beside the document, the files in it then,
 * and whether that work/ was there. The form of the folder's name is held to, as a close removes files in it.
 */
const Opened = z.strictObject({
  place: z.nullable(z.string().regex(/\/ao-work-[0-9a-f]{8}$/u)),
  there: z.array(z.string()),
  beside: z.boolean(),
});
const openedAt = (p: Paths): string => join(p.state, "scratch.json");

const besideOf = (p: Paths): string => join(dirname(p.file), "work");

/** Whether something that is not this user's own folder stands at `dir`: the temporary folder may be every user's. */
function foreign(dir: string): boolean {
  try {
    const s = lstatSync(dir, { throwIfNoEntry: false });
    return s !== undefined && !(s.isDirectory() && s.uid === (process.getuid?.() ?? s.uid));
  } catch {
    // A temporary folder ao may not look into: none can be made there either.
    return false;
  }
}

/** The scratch folder of the document `name` in the folder `real`, given by its real path. */
function placeOf(real: string, name: string): string {
  for (let n = 0; ; n++) {
    const id = createHash("sha256").update(`${join(real, name)}${n === 0 ? "" : `\n${n}`}`).digest("hex");
    const dir = join(tmpdir(), `ao-work-${id.slice(0, 8)}`);
    if (!foreign(dir)) return dir;
  }
}

/** Where the document's scratch files go: the folder its open named, or the one it would name. */
export function scratchOf(p: Paths): string {
  const opened = readJson(openedAt(p), Opened);
  if (opened?.place === null) return besideOf(p);
  if (opened !== null && !foreign(opened.place)) return opened.place;
  return placeOf(realpathSync(dirname(p.file)), basename(p.file));
}

/** The folder for the document's scratch files, made where it is not there: work/ beside it where none can be. */
export function scratchMade(p: Paths): string {
  const hosts = aoHost().scratch?.(p.file);
  if (hosts !== undefined) return hosts;
  const beside = besideOf(p);
  let place = scratchOf(p);
  try {
    if (place !== beside) mkdirSync(place, { recursive: true, mode: 0o700 });
  } catch {
    // A temporary folder that is full, or that ao may not write to.
    place = beside;
  }
  if (!existsSync(openedAt(p)))
    writeJson(openedAt(p), {
      place: place === beside ? null : place,
      there: listed(place),
      beside: existsSync(beside),
    });
  return place;
}

/** One file moved, across file systems too. */
function moved(from: string, to: string): void {
  mkdirSync(dirname(to), { recursive: true });
  try {
    renameSync(from, to);
  } catch {
    cpSync(from, to);
    rmSync(from, { force: true });
  }
}

interface Sorted {
  readonly known: readonly string[];
  readonly other: readonly string[];
}

/** The files of `dir`, by their paths there: those ao knows as scratch, and the others. */
function sorted(p: Paths, dir: string, files = listed(dir)): Sorted {
  const known = knownAsScratch(p, dir, files);
  return { known: files.filter(known), other: files.filter((f) => !known(f)) };
}

/** `dir` and the folders above it, up to `top`, removed as far as they are empty. */
function removedUp(dir: string, top: string): void {
  try {
    for (let d = dir; d !== top; d = dirname(d)) rmdirSync(d);
  } catch {
    // Something else is in it.
  }
}

/** The scratch ao knows taken out of `dir`, and the folder where nothing else is in it: whether it is gone. */
function emptied(dir: string, { known, other }: Sorted): boolean {
  if (other.length === 0 && !holdsOwn(dir, aosOwn())) {
    removedAll([dir]);
    return !existsSync(dir);
  }
  const shell = shellInside(dir);
  for (const f of known) {
    rmSync(join(dir, f), { force: true });
    if (!shell) removedUp(dirname(join(dir, f)), dir);
  }
  return false;
}

/** The scratch folders of the documents beside this one that were closed while another was open, emptied so too. */
function othersEmptied(p: Paths): void {
  const real = realpathSync(dirname(p.file));
  for (const e of readdirSync(real, { withFileTypes: true })) {
    if (!e.isFile() || e.name === p.name) continue;
    const place = placeOf(real, e.name);
    if (existsSync(place)) emptied(place, sorted(pathsOf(join(real, e.name)), place));
  }
}

/** Up to three of the files and folders at the top of a folder, by name, and how many more there are. */
function named(files: readonly string[]): string {
  const tops = [...new Set(files.map((f) => (f.includes("/") ? `${f.split("/")[0] ?? ""}/` : f)))];
  const shown = tops.length > 4 ? [...tops.slice(0, 3), `${tops.length - 3} more`] : tops;
  return andList(shown);
}

/** What a close did with scratch files: the line it adds, if any, and the folders gone. */
interface End {
  readonly said: string | null;
  readonly gone: readonly string[];
}
const NOTHING: End = { said: null, gone: [] };

/** What a close did with all scratch files; `stops`: why it cannot close. */
export type ScratchEnd =
  | { readonly stops: string }
  | { readonly stops: null; readonly said: readonly string[]; readonly gone: readonly string[] };

/**
 * The files of work/ inside the document's folder moved to `place`, but for those ao knows as scratch where that is a
 * folder of its own (`knows`); or why the close stops, as a file there would be replaced.
 */
function movedOut(p: Paths, place: string, knows: boolean): string | null {
  const inside = join(p.folder, "work");
  // A file of that name is the agent's own too.
  const lone = statSync(inside, { throwIfNoEntry: false })?.isFile() === true;
  const from = lone ? p.folder : inside;
  const files = lone ? ["work"] : listed(inside);
  const out = knows ? sorted(p, from, files).other : files;
  const taken = out.map((f) => join(place, f)).filter((f) => existsSync(f));
  if (taken.length > 0)
    return `Not closed: ${inside}/ holds files that a close moves to ${place}/, where ${taken.join(", ")} already ${taken.length === 1 ? "is" : "are"}: move or rename them, then close again.`;
  for (const f of out) moved(join(from, f), join(place, f));
  return null;
}

/**
 * The document's own scratch folder emptied of what ao knows as scratch and removed, or named with the files it does
 * not know, but for those there before the open, which an earlier close named. While `others`, documents beside it,
 * are open, whose work may still run its scripts, they stay until the last of them closes.
 */
function placeEnd(p: Paths, place: string, others: boolean): End {
  const held = sorted(p, place);
  const used = held.known.length > 0;
  const gone = !(others && used) && emptied(place, held);
  if (!others) othersEmptied(p);
  const there = new Set(readJson(openedAt(p), Opened)?.there ?? []);
  const unknown = held.other.filter((f) => !there.has(f));
  return {
    said:
      unknown.length === 0
        ? null
        : `Left: ${named(unknown)} in ${place}/, which ao does not know as scratch. Nothing there needs removing: only move a file that was asked for to where it is wanted.`,
    // An empty one held no shell's work, so no shell is told that it is gone.
    gone: gone && used ? [place] : [],
  };
}

/**
 * The document's scratch files ended, before its close removes the folder whose state tells which ao knows. `others`:
 * documents beside it are open. A host's own folder for scratch files stays, with all in it.
 */
export function scratchEnd(p: Paths, others: boolean): ScratchEnd {
  const hosts = aoHost().scratch?.(p.file);
  const place = hosts ?? scratchOf(p);
  const beside = besideOf(p);
  const knows = hosts === undefined && place !== beside;
  const stops = movedOut(p, place, knows);
  if (stops !== null) return { stops };
  // A work/ that stood beside the document before the open is a person's own.
  const persons = knows && readJson(openedAt(p), Opened)?.beside === true;
  const ends = [
    knows ? placeEnd(p, place, others) : NOTHING,
    hosts === undefined ? (persons ? NOTHING : besideEnd(p, beside, others)) : left(hosts),
  ];
  return {
    stops: null,
    said: ends.flatMap((e) => e.said ?? []),
    gone: ends.flatMap((e) => e.gone),
  };
}

/**
 * work/ beside the document taken away with a close where it is empty or holds only the images looks drew there, as
 * they stood then; an empty one goes unsaid. One that holds any other file is left and named: the agent that wrote
 * them removes them before it finishes, since they sit beside the files a person sends, and a folder of that name may
 * be a person's own. So does one while `others` of its files are open, whose scripts may go there too.
 */
function besideEnd(p: Paths, dir: string, others: boolean): End {
  const own = lstatSync(dir, { throwIfNoEntry: false })?.isDirectory() === true;
  if (others || !own || holdsOwn(dir, aosOwn())) return left(dir);
  const drawn = drawnOut(p);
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
    return {
      said:
        files.length === 0
          ? null
          : `Removed ${dir}/ too: it held only ${plural(files.length, "page image")} that ao look drew.`,
      gone: [dir],
    };
  } catch {
    return left(dir);
  }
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

/** A folder for scratch files left as it is, named while it holds files, and what removes them but for what is ao's own. */
function left(dir: string): End {
  const n = listed(dir).length;
  const goes = n === 0 ? [] : besidesOwn(dir, aosOwn()).map((path) => `"${path}"`);
  return {
    said:
      n === 0
        ? null
        : `Left: ${dir}/ holds ${plural(n, "file")}. Scripts and scratch files you wrote for this work are no part of what was asked for, and sit beside the files to send: remove them before you finish, rm -r ${goes.join(" ")} where nothing in it was there before or is part of the result. A close removes none of them, as a folder of that name may be a person's own.`,
    gone: [],
  };
}
