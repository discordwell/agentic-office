// A workbook save from the command line or ao mcp, in a process of its own. A save can run for many minutes, and the
// kernel's work holds the process's one thread, so neither the limit's timer nor a signal handler would run. So the
// command starts the save as a worker and waits for it until the call's limit. A save that ends by
// then answers with its receipt; one that does not goes on, the answer names its process, and the next ao call on the
// file waits for it, again until its own limit, and gives its receipt first. The worker's own limit is CAP_S, so its
// later batches and its evaluations finish. It writes the file by rename and has no signal handler, so a kill ends it
// at once and leaves the file whole; a kill of the command that waits on it ends it too.
//
// What names a going save, and gives its result to every command that waits on it, is its record (save-record.ts).
import { spawn } from "node:child_process";
import { closeSync, existsSync, rmSync } from "node:fs";
import { join } from "node:path";
import { isSea } from "node:sea";
import { namedBy, runAo } from "./cli.ts";
import { endedMark } from "./ended.ts";
import { versionAt } from "@agentic-office/host/door";
import { LIMIT_VAR, type Limit } from "./limit.ts";
import { pathsOf, writeAtomic } from "@agentic-office/host/state";
import {
  answerIn,
  begun,
  dirOf,
  held,
  holding,
  LIVE,
  logOf,
  runIn,
  WAITING,
  type Begun,
  type Run,
} from "./save-record.ts";
import type { Said } from "./verbs.ts";
import { noteOwnWrite, readBase } from "./xlsx/folder.ts";

/** Set in a worker's environment to the folder its answer goes to. */
export const WORKER_VAR = "AO_SAVE_WORKER";
/** The worker's limit; a watchdog ends it GRACE_S after, should one stretch of its work outlast it. */
const CAP_S = 600;
const GRACE_S = 60;
/** The command answers this long before its limit, the time its answer takes. */
const MARGIN_MS = 300;
const POLL_MS = 100;
const SIGNALS = ["SIGTERM", "SIGINT", "SIGHUP"] as const;
/** A workbook's verbs that wait for a save an earlier call left going, and give its receipt first. */
export const WAITS_FOR_SAVE: ReadonlySet<string> = new Set([
  "open",
  "save",
  "undo",
  "look",
  "close",
]);

/** This program as a command: the single executable, or Node with its script. */
export const self = (): string[] =>
  isSea() ? [process.execPath] : [process.execPath, ...process.execArgv, process.argv[1] ?? ""];

const said = (exit: Said["exit"], text: string): Said => ({ exit, text });

/** Whether the file on disk is no longer the one the folder was laid out from. Writes no state. */
function written(file: string): boolean {
  const p = pathsOf(file);
  const base = readBase(p);
  return base !== null && existsSync(p.file) && versionAt(p.file) !== base.version;
}

/** Whether the save `run` records wrote the file: the file is no longer the version it had before that save. */
const wroteSince = (file: string, run: Run): boolean => {
  const p = pathsOf(file);
  return existsSync(p.file) && versionAt(p.file) !== run.version;
};

/** What a worker's log holds when the engine's memory ran out, as Node writes it. */
const OUT_OF_MEMORY = /heap out of memory|Allocation failed/u;

/**
 * What became of a save whose worker ended with no answer, from whether it wrote the file and what it left in its log:
 * it ran out of memory, or it was ended from outside, before or after it wrote the file.
 */
export function endedText(name: string, wrote: boolean, log: string): string {
  if (wrote)
    return `The save of ${name} was ended after it wrote the file and before it laid the folder out: ao open lays the folder out from the file.`;
  if (OUT_OF_MEMORY.test(log))
    return `The save of ${name} ran out of memory before it wrote anything: the file is as it was, and the folder's lines stay as you wrote them. A change to very many cells at once takes more memory than this save had: make it in parts, a save each, or with a line that takes whole rows or columns, as \`delete rows 500 to 90000\` does for rows that hold no value.`;
  return `The save of ${name} was ended before it wrote anything: the file is as it was, and the folder's lines stay as you wrote them.`;
}

/**
 * What became of a save whose process is gone and whose record holds no answer: the record's own version says whether
 * it wrote the file. Where the record does not say (it was cut short), the mark of the save's call does, and where
 * there is none, the folder: a file it was not laid out from was written since. The call's mark is cleared here, so
 * what became of the save is said once.
 */
async function lost(file: string, dir: string, run: Run | null): Promise<Said> {
  const p = pathsOf(file);
  const mark = await endedMark(file);
  const whole = run !== null && !existsSync(join(dir, "answer.json"));
  const wrote = run !== null ? wroteSince(file, run) : (mark?.wrote ?? written(file));
  const laidOut = !written(file);
  if (wrote && !laidOut) noteOwnWrite(p, versionAt(p.file));
  if (whole && !(wrote && laidOut)) return said(1, endedText(p.name, wrote, logOf(dir)));
  const start = whole
    ? `The save of ${p.name} was ended after it wrote the file and laid the folder out, before it gave its receipt`
    : `The save of ${p.name} that was going when ao was last stopped left no result`;
  const holds = wrote
    ? laidOut
      ? "the file holds what it wrote, and so does the folder."
      : "the file holds what it wrote, and ao open lays the folder out from the file."
    : run === null && mark === null
      ? "the file is as the folder was laid out from it."
      : "the file is as it was, and the folder's lines stay as you wrote them.";
  return said(1, `${start}: ${holds}`);
}

/** What a command says whose record was taken away as it waited: another command was given the save's result. */
function givenElsewhere(file: string, run: Run): Said {
  const p = pathsOf(file);
  const wrote = wroteSince(file, run);
  return said(
    wrote ? 0 : 1,
    `The save of ${p.name} ended while this call waited for it, and another call was given its result: ${wrote ? "the file holds what that save wrote" : "the file is as it was before that save, and the other call holds what the save said"}.`,
  );
}

/** What a wait on a record came to: the save's result, or that it still goes on at the limit; and the save's name. */
type Outcome = (
  | { readonly going: false; readonly said: Said }
  | { readonly going: true; readonly run: Run | null }
) & { readonly id: string | null };

/**
 * The record's save, waited for until the limit: its answer, or what became of it once its process is gone, or that it
 * still goes on. null: the record was gone before this command read it. This command counts among the record's
 * waiters while it waits, and removes the record once the save has ended and no other command waits.
 */
async function outcome(file: string, dir: string, limit: Limit): Promise<Outcome | null> {
  const waiting = holding(dir, WAITING);
  const leave = (): void => {
    if (waiting !== null) closeSync(waiting);
  };
  const run = runIn(dir);
  const answer = (): Said | null => answerIn(dir);
  for (;;) {
    const a = answer();
    if (a === null && held(dir, LIVE)) {
      if (limit.left() <= MARGIN_MS) {
        leave();
        return { going: true, run: runIn(dir) ?? run, id: run?.id ?? null };
      }
      await new Promise((r) => setTimeout(r, Math.min(POLL_MS, limit.left() - MARGIN_MS)));
      continue;
    }
    // A process that answered and then ended, between the two looks, left its answer.
    const result =
      a ?? answer() ?? (existsSync(dir) ? await lost(file, dir, run) : run === null ? null : givenElsewhere(file, run));
    leave();
    if (!held(dir, WAITING)) rmSync(dir, { recursive: true, force: true });
    return result === null ? null : { going: false, said: result, id: run?.id ?? null };
  }
}

/** That the save goes on past this call's limit; its process is named only as the record proves it the save's. */
function stillSaving(file: string, run: Run | null, limit: Limit): Said {
  const p = pathsOf(file);
  const now = (run === null ? written(file) : wroteSince(file, run))
    ? `it wrote ${p.name} and lays the folder out again`
    : `${p.name} is not written yet`;
  const pid = run?.pid;
  const where = pid === undefined ? "a process of its own" : `process ${pid}`;
  const stop = pid === undefined ? "" : `; kill ${pid} stops it and leaves the file whole`;
  return said(
    1,
    `Still saving: ao answers within ${limit.seconds} s, and this save takes longer, so it goes on in ${where}; ${now}. Leave the folder's files as they are until it ends. ao save "${file}" waits for it, up to ${limit.seconds} s again, and prints its receipt${stop}.`,
  );
}

/** What a command was told of a save: its result or that it still goes on, and the save's name in its record. */
export interface Told {
  readonly said: Said;
  readonly going: boolean;
  readonly id: string | null;
}

const told = (file: string, o: Outcome, limit: Limit): Told =>
  o.going
    ? { said: stillSaving(file, o.run, limit), going: true, id: o.id }
    : { said: o.said, going: false, id: o.id };

/** A save an earlier call left going: its answer, waited for until the limit, or that it still goes on; null: none. */
export async function earlier(file: string, limit: Limit): Promise<Told | null> {
  const dir = dirOf(file);
  if (!existsSync(dir)) return null;
  const o = await outcome(file, dir, limit);
  return o === null ? null : told(file, o, limit);
}

/** How long a command waits for the others to read a result it holds already, before it starts its own save. */
const READ_MS = 1000;
const READ_POLL_MS = 20;

/**
 * A record begun once the one of the save named `id` is gone: this call holds that save's result already, and the
 * record stays only until the other commands that waited on it have read it. Where none waits it is removed here.
 */
async function begunAfter(file: string, dir: string, id: string): Promise<Begun | "taken" | null> {
  for (let waited = 0; waited < READ_MS; waited += READ_POLL_MS) {
    if (runIn(dir)?.id !== id) break;
    if (!held(dir, WAITING)) {
      rmSync(dir, { recursive: true, force: true });
      break;
    }
    await new Promise((r) => setTimeout(r, READ_POLL_MS));
  }
  return begun(file, dir);
}

/**
 * The save in a worker of its own, started by `command` with the save's `args`, waited for until the limit. `after`:
 * the save whose result this call was given just now, as earlier() names it.
 */
export async function goingSave(
  args: readonly string[],
  file: string,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  command: readonly string[] = self(),
  after: string | null = null,
): Promise<Said> {
  const dir = dirOf(file);
  let made = begun(file, dir);
  if (made === "taken" && after !== null) made = await begunAfter(file, dir, after);
  if (made === "taken") {
    // Another command's save of the file: its result is this call's, unless it was a stale record, cleared just now.
    const before = await earlier(file, limit);
    if (before !== null) return before.said;
    made = begun(file, dir);
    if (made === "taken")
      return said(1, `Another save of ${file} started just now: ao save "${file}" waits for it.`);
  }
  // Where no record can be made, the save runs here and says what is missing; nothing is left that could hold a
  // later command.
  if (made === null) return runAo(args, env, limit);
  const [program = "", ...first] = command;
  const child = spawn(program, [...first, ...args], {
    detached: true,
    stdio: ["ignore", made.log, made.log, made.live],
    env: { ...env, [WORKER_VAR]: dir, [LIMIT_VAR]: String(Math.max(CAP_S, limit.seconds)) },
  });
  closeSync(made.log);
  // The save's process holds `live` from here on, and nothing else does.
  closeSync(made.live);
  const pid = child.pid;
  if (pid === undefined) {
    rmSync(dir, { recursive: true, force: true });
    return said(2, `ao: the save of ${file} could not start its process`);
  }
  const run: Run = { ...made.run, pid };
  writeAtomic(join(dir, "run.json"), `${JSON.stringify(run)}\n`);
  const stop = (): void => {
    try {
      process.kill(-pid, "SIGKILL");
    } catch {
      // The worker is gone already.
    }
    rmSync(dir, { recursive: true, force: true });
    process.exit(2);
  };
  for (const s of SIGNALS) process.on(s, stop);
  const o = await outcome(file, dir, limit);
  for (const s of SIGNALS) process.off(s, stop);
  child.unref();
  return o === null ? givenElsewhere(file, run) : told(file, o, limit).said;
}

/**
 * A command on the command line. A workbook's open, save, undo, look and close first wait for a save an earlier call
 * left going, and give its receipt first; a workbook's save runs in a worker. The workbook is the one the command
 * names as runAo reads it, a switch before its path or its folder given for it.
 */
export async function aoCommand(
  args: readonly string[],
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Said> {
  const { verb = "", file } = namedBy(args);
  if (file === undefined || !WAITS_FOR_SAVE.has(verb) || !/\.xls[xm]$/iu.test(file))
    return runAo(args, env, limit);
  const before = await earlier(file, limit);
  if (before?.going === true) return before.said;
  const now =
    verb === "save"
      ? await goingSave(args, file, env, limit, self(), before?.id ?? null)
      : await runAo(args, env, limit);
  if (before === null) return now;
  return said(Math.max(before.said.exit, now.exit) as Said["exit"], wentOn(before.said, now.text));
}

/** A call's answer after the receipt of the save an earlier call left going, which ended in this call. */
export const wentOn = (before: Said, now: string): string =>
  `The save that went on after its call ended:\n${before.text}\n\n${now}`;

/** Ends this process GRACE_S past its limit, unless it ended first: a watchdog whose input this process holds open. */
function watchdog(seconds: number): void {
  // An asynchronous list reads /dev/null, so the input goes to it as descriptor 3.
  const script = `exec 3<&0; /bin/sleep ${seconds} & s=$!; { /bin/cat <&3 > /dev/null; kill $s 2> /dev/null; } & c=$!; wait $s && kill -KILL ${process.pid}; kill $c 2> /dev/null`;
  spawn("/bin/sh", ["-c", script], { stdio: ["pipe", "ignore", "ignore"] }).unref();
}

/** The worker: the save, its answer written for the command that waits on it. */
export async function saveWorker(
  args: readonly string[],
  env: NodeJS.ProcessEnv,
  dir: string,
  limit: Limit,
): Promise<Said> {
  watchdog(limit.seconds + GRACE_S);
  let a: Said;
  try {
    a = await runAo(args, env, limit);
  } catch (error) {
    a = said(2, `ao: ${error instanceof Error ? (error.stack ?? error.message) : String(error)}`);
  }
  writeAtomic(join(dir, "answer.json"), `${JSON.stringify({ exit: a.exit, text: a.text })}\n`);
  return a;
}
