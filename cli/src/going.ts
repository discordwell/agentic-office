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
import { closeSync, existsSync } from "node:fs";
import { isSea } from "node:sea";
import { doing, progress } from "@agentic-office/service/ao";
import { checkApart } from "./check/apart.ts";
import { CHECK_VAR } from "./check/parts.ts";
import { checkIn, namedBy, opensIn, runAo } from "./cli.ts";
import { endedMark } from "./ended.ts";
import { versionAt } from "@agentic-office/host/door";
import { LIMIT_VAR, limitOf, type Limit } from "./limit.ts";
import { withAccess } from "./no-access.ts";
import { above, together } from "./open-print.ts";
import { pathsOf } from "@agentic-office/host/state";
import {
  answerIn,
  begun,
  dirOf,
  drop,
  finish,
  goesOn,
  leave,
  leftIn,
  noteAnswer,
  noteProcess,
  pidIn,
  sweep,
  waitedOn,
  type Run,
  type Waited,
} from "./save-record.ts";
import { faultSaid } from "./save-stopped.ts";
import type { Said } from "./verbs.ts";
import { noteOwnWrite, readBase, unsavedOf } from "./xlsx/folder.ts";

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

/** Whether the folder holds no edit: a save of it answers so at once, or closes it. */
function nothingToSave(file: string): boolean {
  const p = pathsOf(file);
  const base = readBase(p);
  return base !== null && unsavedOf(p, base).length === 0;
}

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

/** An ended save's result: its answer, or what became of it; `stale`: its record was cut short and does not say which save. */
export interface Ended {
  readonly said: Said;
  readonly stale: boolean;
}

/**
 * What became of a save whose process is gone and whose record holds no answer: the record's own version says whether
 * it wrote the file. Where the record does not say (it was cut short), the mark of the save's call does, and where
 * there is none, the folder: a file it was not laid out from was written since. The call's mark is cleared here, so
 * what became of the save is said once. null: the record was gone before this command read it.
 */
async function lost(file: string, w: Waited): Promise<Ended | null> {
  const left = leftIn(w);
  const run = w.run;
  if (left === null)
    return run === null ? null : { said: givenElsewhere(file, run), stale: false };
  const p = pathsOf(file);
  const mark = await endedMark(file);
  const whole = run !== null && !left.cut;
  const wrote = run !== null ? wroteSince(file, run) : (mark?.wrote ?? written(file));
  const laidOut = !written(file);
  if (wrote && !laidOut) noteOwnWrite(p, versionAt(p.file));
  if (whole && !(wrote && laidOut))
    return { said: said(1, endedText(p.name, wrote, left.log)), stale: false };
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
  return { said: said(1, `${start}: ${holds}`), stale: !whole };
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

/** What a wait on a save came to: its result, or that it still goes on at the limit, in the process named. */
type Outcome =
  | ({ readonly going: false } & Ended)
  | { readonly going: true; readonly pid: number | undefined };

/**
 * The record's save, waited for until the limit: its answer, or what became of it once its process is gone, or that it
 * still goes on. null: the record was gone before this command read it.
 */
async function outcome(file: string, w: Waited, limit: Limit): Promise<Outcome | null> {
  doing((s) => {
    const { name } = pathsOf(file);
    const wrote = w.run === null ? written(file) : wroteSince(file, w.run);
    return `${s} s: ${name} is being saved, ${wrote ? "it is written, and its folder is laid out again" : "nothing is in the file yet"}.`;
  });
  while (answerIn(w) === null && goesOn(w)) {
    if (limit.left() <= MARGIN_MS) {
      const pid = pidIn(w) ?? w.run?.pid;
      leave(w);
      return { going: true, pid };
    }
    await new Promise((r) => setTimeout(r, Math.min(POLL_MS, limit.left() - MARGIN_MS)));
  }
  // A process that answered and then ended, between the two looks, left its answer.
  const answer = answerIn(w);
  const ended = answer === null ? await lost(file, w) : { said: answer, stale: false };
  if (ended === null) {
    leave(w);
    sweep(w.dir);
    return null;
  }
  finish(w, ended.said);
  return { going: false, ...ended };
}

/** That the save goes on past this call's limit; its process is named only as the record proves it the save's. */
function stillSaving(file: string, run: Run | null, pid: number | undefined, limit: Limit): Said {
  const p = pathsOf(file);
  const now = (run === null ? written(file) : wroteSince(file, run))
    ? `it wrote ${p.name} and lays the folder out again`
    : `it has written nothing to ${p.name} yet`;
  const where = pid === undefined ? "a process of its own" : `process ${pid}`;
  const stop = pid === undefined ? "" : `; kill ${pid} stops it and leaves the file whole`;
  return said(
    1,
    `Still saving: ao answers within ${limit.seconds} s, and this save takes longer, so it goes on in ${where}; ${now}. Leave the folder's files as they are until it ends. ao save "${file}" waits for it, up to ${limit.seconds} s again, and prints its receipt${stop}.`,
  );
}

/** What a command was told of a save: its result, or that it still goes on. */
export interface Told extends Ended {
  readonly going: boolean;
}

const told = (file: string, w: Waited, o: Outcome, limit: Limit): Told =>
  o.going
    ? { said: stillSaving(file, w.run, o.pid, limit), stale: false, going: true }
    : o;

/**
 * A save an earlier call left going: its answer, waited for until the limit, or that it still goes on; null: none. Its
 * result is given once: the next save of the file finds the place of its record free.
 */
export async function earlier(file: string, limit: Limit): Promise<Told | null> {
  const dir = dirOf(file);
  sweep(dir);
  const w = waitedOn(dir);
  const o = w === null ? null : await outcome(file, w, limit);
  return w === null || o === null ? null : told(file, w, o, limit);
}

/**
 * The save in a worker of its own, started by `command` with the save's `args`, waited for until the limit. One with
 * nothing to save runs here: after the wait for an earlier save little of the limit is left, and a worker's start alone
 * can outlast that, so the call would answer that the file the earlier save wrote is still being saved.
 */
export async function goingSave(
  args: readonly string[],
  file: string,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  command: readonly string[] = self(),
): Promise<Said> {
  if (nothingToSave(file)) return runAo(args, env, limit);
  const dir = dirOf(file);
  let made = begun(file, dir);
  if (made === "taken") {
    // A save another command started since this call looked for one, so of the same lines: its result is this call's.
    const before = await earlier(file, limit);
    if (before !== null) return before.said;
    made = begun(file, dir);
    if (made === "taken")
      return said(1, `Another save of ${file} started just now: ao save "${file}" waits for it.`);
  }
  const cap = { [LIMIT_VAR]: String(Math.max(CAP_S, limit.seconds)) };
  // Where no record can be made, the save runs here, to its end though the call's limit passes, and says what is
  // missing; nothing is left that could hold a later command.
  if (made === null) return runAo(args, env, limitOf(cap));
  const [program = "", ...first] = command;
  const child = spawn(program, [...first, ...args], {
    detached: true,
    stdio: ["ignore", made.log, made.log, made.live],
    env: { ...env, [WORKER_VAR]: dir, ...cap },
  });
  closeSync(made.log);
  // The save's process holds `live` from here on, and nothing else does.
  closeSync(made.live);
  const pid = child.pid;
  if (pid === undefined) {
    drop(made);
    return said(2, `ao: the save of ${file} could not start its process`);
  }
  const w: Waited = { dir, run: { ...made.run, pid }, waiting: made.waiting };
  const stop = (): void => {
    // A command that stood stopped may meet the signal once its save has ended: the number may be another's by then.
    if (goesOn(w))
      try {
        process.kill(-pid, "SIGKILL");
      } catch {
        // The worker is gone already.
      }
    drop(w);
    process.exit(2);
  };
  for (const s of SIGNALS) process.on(s, stop);
  const o = await outcome(file, w, limit);
  for (const s of SIGNALS) process.off(s, stop);
  child.unref();
  return o === null ? givenElsewhere(file, made.run) : told(file, w, o, limit).said;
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
  const check = checkIn(args);
  if (check !== null) {
    if (env[CHECK_VAR] === undefined) return checkApart(args, check, env, limit, self());
    watchdog(limit.seconds + GRACE_S);
  }
  const opens = opensIn(args);
  if (opens !== null) {
    const each: Said[] = [];
    for (const one of opens) each.push(await aoCommand(one, env, limit));
    return together(each);
  }
  const { verb = "", file } = namedBy(args);
  if (file === undefined || !WAITS_FOR_SAVE.has(verb) || !/\.xls[xm]$/iu.test(file))
    return runAo(args, env, limit);
  return withAccess(verb, file, () => afterEarlier(verb, file, args, env, limit));
}

/** A command on a workbook, after the save an earlier call left going, whose receipt it gives first. */
async function afterEarlier(
  verb: string,
  file: string,
  args: readonly string[],
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Said> {
  const before = await earlier(file, limit);
  if (before?.going === true) return before.said;
  // The receipt is given once, so it is said before the command's own work, in which a shell may end the command. An
  // open prints it with what it opens, whose length it counts in.
  const toldFirst = before !== null && verb !== "open" && progress(wentOnLines(before.said).join("\n"));
  const now =
    verb === "save"
      ? await goingSave(args, file, env, limit)
      : await runAo(args, env, limit);
  if (before === null) return now;
  // A record cut short tells of a save long gone: a save answers for it, and any other verb for its own work alone.
  const exit = before.stale && verb !== "save" ? now.exit : Math.max(before.said.exit, now.exit);
  return above(toldFirst ? [] : wentOnLines(before.said), now, exit as Said["exit"]);
}

/** A call's answer after the receipt of the save an earlier call left going, which ended in this call. */
export const wentOn = (before: Said, now: string): string =>
  [...wentOnLines(before), now].join("\n");
const wentOnLines = (before: Said): string[] => [
  "The save that went on after its call ended:",
  before.text,
  "",
];

/** Ends this process `seconds` from now, unless it ended first: a watchdog whose input this process holds open. */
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
  noteProcess(dir);
  watchdog(limit.seconds + GRACE_S);
  let a: Said;
  try {
    a = await runAo(args, env, limit);
  } catch (error) {
    a = said(2, `ao: ${faultSaid(namedBy(args).verb, error)}`);
  }
  noteAnswer(dir, a);
  return a;
}
