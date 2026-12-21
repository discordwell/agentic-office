// The record of a workbook's going save (going.ts), beside the workbook.
//
// What names a going save is a record beside the document, so every process finds it: a shell and a server often have
// temporary folders of their own. The record is in the person's own directory and outlives a restart, so nothing in
// it is trusted further than it proves. It is put in place whole, by one rename, and holds:
// - `live`, a FIFO whose read end the save's process alone holds, handed to it as it starts. Opening a FIFO to write
//   succeeds only while a reader holds it, and the kernel closes the reader when its process ends in any way. So a
//   going save is proven by that alone, never by a process number, which another process may hold by then.
// - `waiting`, a FIFO whose read end each command holds while it waits on the save. The record is removed once the
//   save has ended and no other command waits on it, so every waiter reads the one result.
// - run.json: the save's own name, by which a command knows a record whose result it holds already; the document's
//   version before the save, which says whether the save wrote the file whatever became of the folder; and the
//   save's process once it has one, named in a message only while `live` is held.
// - answer.json, the save's answer, and worker.log, what its process printed.
// A record with no reader on `live` and no answer that parses is a stale one, whatever its files hold: the save
// ended, and the next command says so, from the file, and removes it.
import { execFileSync } from "node:child_process";
import { randomBytes } from "node:crypto";
import {
  closeSync,
  constants,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from "node:fs";
import { basename, dirname, join, resolve } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import type { Said } from "./verbs.ts";

const AnswerSchema = z.strictObject({
  exit: z.union([z.literal(0), z.literal(1), z.literal(2)]),
  text: z.string(),
});
const RunSchema = z.strictObject({
  id: z.string(),
  version: z.string(),
  pid: z.number().int().optional(),
});
/** What a record's run.json holds. */
export interface Run {
  readonly id: string;
  readonly version: string;
  readonly pid?: number | undefined;
}
export const LIVE: string = "live";
export const WAITING: string = "waiting";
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

export const runIn = (dir: string): Run | null => recorded(join(dir, "run.json"), RunSchema);
export const answerIn = (dir: string): Said | null => recorded(join(dir, "answer.json"), AnswerSchema);

/** Whether a process holds the read end of the record's FIFO `name` now. A file of another kind proves nothing. */
export function held(dir: string, name: string): boolean {
  const path = join(dir, name);
  try {
    if (!statSync(path).isFIFO()) return false;
    closeSync(openSync(path, constants.O_WRONLY | constants.O_NONBLOCK));
    return true;
  } catch {
    return false;
  }
}

/** The read end of the record's FIFO `name`, held until closed; null where the record has none. */
export function holding(dir: string, name: string): number | null {
  const path = join(dir, name);
  try {
    return statSync(path).isFIFO() ? openSync(path, constants.O_RDONLY | constants.O_NONBLOCK) : null;
  } catch {
    return null;
  }
}

/** The record's two FIFOs made in `dir`; false where this system or this file system makes none. */
function fifos(dir: string): boolean {
  for (const program of MKFIFO) {
    try {
      execFileSync(program, [join(dir, LIVE), join(dir, WAITING)], { stdio: "ignore" });
      return true;
    } catch {
      // The next place, or none.
    }
  }
  return false;
}

/** A new record: the read end of its `live`, to hand to the save's process, its log, and what its run.json holds. */
export interface Begun {
  readonly live: number;
  readonly log: number;
  readonly run: Run;
}

/**
 * A record for a save of `file` that starts now, made beside its place and put there whole by a rename, so no
 * command ever reads half of one. "taken": a record is there already. null: none can be made here (no such
 * directory, no such file, or no FIFO), so the save runs with no record.
 */
export function begun(file: string, dir: string): Begun | "taken" | null {
  const temp = `${dir}.${process.pid}-${randomBytes(4).toString("hex")}`;
  const open: number[] = [];
  try {
    mkdirSync(temp);
    if (!fifos(temp)) throw new Error("no FIFO");
    const run: Run = { id: randomBytes(6).toString("hex"), version: versionAt(resolve(file)) };
    const live = openSync(join(temp, LIVE), constants.O_RDONLY | constants.O_NONBLOCK);
    open.push(live);
    writeFileSync(join(temp, "run.json"), `${JSON.stringify(run)}\n`);
    const log = openSync(join(temp, "worker.log"), "w");
    open.push(log);
    renameSync(temp, dir);
    return { live, log, run };
  } catch (error) {
    for (const fd of open) closeSync(fd);
    rmSync(temp, { recursive: true, force: true });
    return taken(error) ? "taken" : null;
  }
}

/** What the worker wrote as it ran, or nothing where it left no log. */
export function logOf(dir: string): string {
  try {
    return readFileSync(join(dir, "worker.log"), "utf8");
  } catch {
    return "";
  }
}
