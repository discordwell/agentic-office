// The record of a workbook's going save (going.ts), beside the workbook.
//
// What names a going save is a record beside the document, so every process finds it: a shell and a server often have
// temporary folders of their own. The record is in the person's own directory and outlives a restart, so nothing in
// it is trusted further than it proves. It is put in place whole, by one rename, and holds:
// - `live`, a FIFO whose read end the save's process alone holds, handed to it as it starts. Opening a FIFO to write
//   succeeds only while a reader holds it, and the kernel closes the reader when its process ends in any way. So a
//   going save is proven by that alone, never by a process number, which another process may hold by then.
// - `waiting`, a FIFO whose read end each command holds while it waits on the save.
//   Where the document's file system makes no FIFO (FAT, some network folders) the two are in a folder of the
//   temporary directory, which run.json names, so any process of this machine finds them.
// - run.json: the save's own name, by which a command knows the record it waits on; the document's version before the
//   save, which says whether the save wrote the file whatever became of the folder; and the save's process once it
//   runs, named in a message only while `live` is held.
// - answer.json, the save's answer, and worker.log, what its process printed.
// A record with no reader on `live` and no answer that parses is a stale one, whatever its files hold: the save
// ended, and the next command says so, from the file, and clears it.
//
// The first command to read an ended save's result frees the record's place, so a later save never meets it. Another
// command may wait on it still, and may stand stopped for hours: the record is then set aside, under the save's name,
// where each command that waits on it finds it and reads the same result, and the last of them removes it.
import { execFileSync } from "node:child_process";
import { randomBytes } from "node:crypto";
import {
  closeSync,
  constants,
  existsSync,
  fstatSync,
  mkdirSync,
  mkdtempSync,
  openSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmdirSync,
  rmSync,
  statSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { basename, dirname, join, resolve } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { writeAtomic } from "@agentic-office/host/state";
import type { Said } from "./verbs.ts";

const AnswerSchema = z.strictObject({
  exit: z.union([z.literal(0), z.literal(1), z.literal(2)]),
  text: z.string(),
});
const RunSchema = z.strictObject({
  id: z.string().regex(/^[0-9a-f]+$/u),
  version: z.string(),
  pid: z.number().int().optional(),
  fifos: z.string().optional(),
});
/** What a record's run.json holds. */
export interface Run {
  readonly id: string;
  readonly version: string;
  readonly pid?: number | undefined;
  /** The folder of the temporary directory the record's FIFOs are in, where its own can hold none. */
  readonly fifos?: string | undefined;
}
const LIVE = "live";
const WAITING = "waiting";
const RUN = "run.json";
const ANSWER = "answer.json";
/** Where the program that makes a FIFO is, on Linux and on macOS; a command's PATH may be empty. */
const MKFIFO = ["/usr/bin/mkfifo", "/bin/mkfifo"];

/**
 * A file's going save: its record, in a folder beside the document, apart from the document's own folder, which a
 * save with --close removes. A document named through a linked folder has the same place.
 */
export const dirOf = (file: string): string => {
  const abs = resolve(file);
  return join(dirname(abs), `.${basename(abs)}.ao-save`);
};

/** What the names of the records set aside from the place `dir` begin with. */
const asides = (dir: string): string => `${dir}.ended-`;

/** Whether a rename found a record in its place already, one another command put there first. */
const taken = (error: unknown): boolean =>
  error instanceof Error &&
  "code" in error &&
  (error.code === "ENOTEMPTY" || error.code === "EEXIST");

/** What a file of the record holds; null where it is not there or is not what ao writes, as one a crash cut short. */
function recorded<T>(path: string, schema: z.ZodType<T>): T | null {
  try {
    const parsed = z.safeParse(schema, JSON.parse(readFileSync(path, "utf8")));
    return parsed.success ? parsed.data : null;
  } catch {
    return null;
  }
}

/** The path of the record's FIFO `name`. */
const fifoOf = (at: string, name: string): string =>
  join(recorded(join(at, RUN), RunSchema)?.fifos ?? at, name);

/** Whether a process holds the read end of the record's FIFO `name` now. A file of another kind proves nothing. */
function held(at: string, name: string): boolean {
  const path = fifoOf(at, name);
  try {
    if (!statSync(path).isFIFO()) return false;
    closeSync(openSync(path, constants.O_WRONLY | constants.O_NONBLOCK));
    return true;
  } catch {
    return false;
  }
}

/** The read end of the record's FIFO `name`, held until closed; null where the record has none. */
function holding(at: string, name: string): number | null {
  const path = fifoOf(at, name);
  try {
    return statSync(path).isFIFO() ? openSync(path, constants.O_RDONLY | constants.O_NONBLOCK) : null;
  } catch {
    return null;
  }
}

/** The record's two FIFOs made in `at`; false where this system or this file system makes none. */
function madeIn(at: string): boolean {
  for (const program of MKFIFO) {
    try {
      execFileSync(program, [join(at, LIVE), join(at, WAITING)], { stdio: "ignore" });
      return true;
    } catch {
      // The next place, or none.
    }
  }
  return false;
}

/** A folder of the temporary directory with the two FIFOs of a record whose own place makes none. */
function fifosApart(): string {
  const at = mkdtempSync(join(tmpdir(), "ao-save-"));
  if (madeIn(at)) return at;
  rmSync(at, { recursive: true, force: true });
  throw new Error("no FIFO");
}

/** The record at `at` removed, its FIFOs with it. A folder it names elsewhere loses its two FIFOs and nothing else. */
function remove(at: string): void {
  const apart = recorded(join(at, RUN), RunSchema)?.fifos;
  rmSync(at, { recursive: true, force: true });
  if (apart !== undefined) removeFifos(apart);
}

function removeFifos(apart: string): void {
  try {
    for (const path of [join(apart, LIVE), join(apart, WAITING)])
      if (statSync(path).isFIFO()) rmSync(path);
    rmdirSync(apart);
  } catch {
    // They are gone, as after a restart, or not what ao made.
  }
}

/**
 * A record as one command waits on it: its place, what its run.json held (null where that does not parse), and the
 * read end of its `waiting`, which this command holds until it leaves.
 */
export interface Waited {
  readonly dir: string;
  readonly run: Run | null;
  readonly waiting: number | null;
}

/** A new record, waited on by the command that makes it: the read end of `live`, for the save's process, and its log. */
export interface Begun extends Waited {
  readonly run: Run;
  readonly live: number;
  readonly log: number;
}

/**
 * A record for a save of `file` that starts now, made beside its place and put there whole by a rename, so no
 * command ever reads half of one. "taken": a record is there already. null: none can be made here (no such
 * directory, no such file, or no FIFO anywhere), so the save runs with no record.
 */
export function begun(file: string, dir: string): Begun | "taken" | null {
  const temp = `${dir}.${process.pid}-${randomBytes(4).toString("hex")}`;
  const open: number[] = [];
  const opened = (fd: number): number => {
    open.push(fd);
    return fd;
  };
  let apart: string | undefined;
  try {
    const version = versionAt(resolve(file));
    mkdirSync(temp);
    if (!madeIn(temp)) apart = fifosApart();
    const run: Run = { id: randomBytes(6).toString("hex"), version, fifos: apart };
    writeFileSync(join(temp, RUN), `${JSON.stringify(run)}\n`);
    const live = opened(openSync(fifoOf(temp, LIVE), constants.O_RDONLY | constants.O_NONBLOCK));
    const waiting = opened(openSync(fifoOf(temp, WAITING), constants.O_RDONLY | constants.O_NONBLOCK));
    const log = opened(openSync(join(temp, "worker.log"), "w"));
    renameSync(temp, dir);
    return { dir, run, waiting, live, log };
  } catch (error) {
    for (const fd of open) closeSync(fd);
    rmSync(temp, { recursive: true, force: true });
    if (apart !== undefined) removeFifos(apart);
    return taken(error) ? "taken" : null;
  }
}

/** Whether the record at `at` is the one `w` waits on: by its save's name, or both with none that parses. */
const isIt = (at: string, w: Waited): boolean =>
  existsSync(at) && (recorded(join(at, RUN), RunSchema)?.id ?? null) === (w.run?.id ?? null);

/** Where a record goes once its save's result was read while another command waits on it; its own where it has a name. */
const asideOf = (w: Waited): string => `${asides(w.dir)}${w.run?.id ?? randomBytes(6).toString("hex")}`;

/**
 * What `read` finds in the record `w` waits on, in its place or set aside; null where it was taken away. A record only
 * ever goes from its place to its aside, so one that is still it after the read was it during the read, though
 * another save's record takes the place at any moment.
 */
function inRecord<T>(w: Waited, read: (at: string) => T): T | null {
  for (const at of w.run === null ? [w.dir] : [w.dir, asideOf(w)]) {
    const found = read(at);
    if (isIt(at, w)) return found;
  }
  return null;
}

/** Whether the read end `w` holds is that of the record at `at`; true too of a stale record that has no FIFO. */
function holdsAt(w: Waited, at: string): boolean {
  if (w.waiting === null) return true;
  try {
    const [mine, its] = [fstatSync(w.waiting), statSync(fifoOf(at, WAITING))];
    return mine.ino === its.ino && mine.dev === its.dev;
  } catch {
    return false;
  }
}

/**
 * The record at `dir`, waited on from now; null where there is none. A command can stand stopped between any two of
 * these steps while the record is set aside and another save's takes its place, so it counts as waiting only on the
 * record it read, and looks again where that one went before it held it.
 */
export function waitedOn(dir: string): Waited | null {
  while (existsSync(dir)) {
    const run = recorded(join(dir, RUN), RunSchema);
    const w: Waited = { dir, run, waiting: holding(dir, WAITING) };
    if (inRecord(w, (at) => holdsAt(w, at)) === true) return w;
    leave(w);
  }
  return null;
}

/** The save's answer, once it gave one. */
export const answerIn = (w: Waited): Said | null =>
  inRecord(w, (at) => recorded(join(at, ANSWER), AnswerSchema));

/** Whether the save's process runs. */
export const goesOn = (w: Waited): boolean => inRecord(w, (at) => held(at, LIVE)) ?? false;

/** Its save's process, once it runs. */
export const pidIn = (w: Waited): number | undefined =>
  inRecord(w, (at) => recorded(join(at, RUN), RunSchema)?.pid) ?? undefined;

/** What an ended save that gave no answer left: whether an answer cut short, and its log; null: the record is gone. */
export const leftIn = (w: Waited): { readonly cut: boolean; readonly log: string } | null =>
  inRecord(w, (at) => ({ cut: existsSync(join(at, ANSWER)), log: logAt(at) }));

function logAt(at: string): string {
  try {
    return readFileSync(join(at, "worker.log"), "utf8");
  } catch {
    return "";
  }
}

/** This command waits on the record no more, and leaves it as it is: its save goes on. */
export function leave(w: Waited): void {
  if (w.waiting !== null) closeSync(w.waiting);
}

/** The record at `at` removed, unless a command waits on it still. One that stays holds no save: sweep takes it. */
function removeUnheld(at: string): void {
  try {
    if (!held(at, WAITING)) remove(at);
  } catch {
    // Another command removes it at this moment, or it cannot be removed here.
  }
}

/**
 * This command has the ended save's `result`: the record's place is free from here on, whoever still waits on it.
 * Those that do read this result from the record set aside; where none does, it is removed.
 */
export function finish(w: Waited, result: Said): void {
  leave(w);
  const aside = asideOf(w);
  if (isIt(w.dir, w)) {
    try {
      renameSync(w.dir, aside);
    } catch {
      // Another command set it aside first, or it cannot be renamed here: then it is removed, or the reason said.
      if (isIt(w.dir, w)) remove(w.dir);
    }
  }
  // What became of a save that gave no answer is read from the file, which a later save writes.
  if (recorded(join(aside, ANSWER), AnswerSchema) === null && held(aside, WAITING)) noteAnswer(aside, result);
  removeUnheld(aside);
}

/** The save was stopped with this command: its record goes, unless another command waits on it, which says it ended. */
export function drop(w: Waited): void {
  leave(w);
  for (const at of [w.dir, asideOf(w)]) if (isIt(at, w)) removeUnheld(at);
}

/** Removes the records set aside from `dir` whose last command was ended before it could. */
export function sweep(dir: string): void {
  const start = basename(asides(dir));
  try {
    for (const name of readdirSync(dirname(dir)))
      if (name.startsWith(start)) removeUnheld(join(dirname(dir), name));
  } catch {
    // No such directory, or one ao may not write: nothing to clear for this command.
  }
}

/** Written by the save's process alone, which holds `live`, so its record is in its place: its number, as it starts. */
export function noteProcess(dir: string): void {
  const run = recorded(join(dir, RUN), RunSchema);
  if (run !== null) writeAtomic(join(dir, RUN), `${JSON.stringify({ ...run, pid: process.pid })}\n`);
}

/** The save's answer, written by its process for the commands that wait on it. */
export const noteAnswer = (dir: string, { exit, text }: Said): void =>
  writeAtomic(join(dir, ANSWER), `${JSON.stringify({ exit, text })}\n`);
