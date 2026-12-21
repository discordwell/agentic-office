// A workbook save from the command line or ao mcp, in a process of its own. A save can run for many minutes, and the
// kernel's work holds the process's one thread, so neither the limit's timer nor a signal handler would run. So the
// command starts the save as a worker and waits for it until the call's limit. A save that ends by
// then answers with its receipt; one that does not goes on, the answer names its process, and the next ao call on the
// file waits for it, again until its own limit, and gives its receipt first. The worker's own limit is CAP_S, so its
// later batches and its evaluations finish. It writes the file by rename and has no signal handler, so a kill ends it
// at once and leaves the file whole; a kill of the command that waits on it ends it too. What names a going save is
// kept beside the document, under the document's path with its links resolved, so every process finds it: a shell
// and a server often have temporary folders of their own, and one document can be named through a linked folder.
import { spawn } from "node:child_process";
import {
  closeSync,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  realpathSync,
  rmSync,
} from "node:fs";
import { basename, dirname, join, resolve } from "node:path";
import { isSea } from "node:sea";
import { z } from "zod";
import { namedBy, runAo } from "./cli.ts";
import { versionAt } from "@agentic-office/host/door";
import { LIMIT_VAR, type Limit } from "./limit.ts";
import { pathsOf, readJson, writeAtomic } from "@agentic-office/host/state";
import type { Said } from "./verbs.ts";
import { readBase } from "./xlsx/folder.ts";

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

const AnswerSchema = z.strictObject({
  exit: z.union([z.literal(0), z.literal(1), z.literal(2)]),
  text: z.string(),
});
const RunSchema = z.strictObject({ pid: z.number().int() });

/**
 * A file's going save: its process and its answer, in a folder beside the document, apart from the document's own
 * folder, which a save with --close removes. The document's directory is taken with its links resolved, so the one
 * document has the one place by whatever path a command names it.
 */
function dirOf(file: string): string {
  const abs = resolve(file);
  let dir = dirname(abs);
  try {
    dir = realpathSync(dir);
  } catch {
    // No such directory: the save says so.
  }
  return join(dir, `.${basename(abs)}.ao-save`);
}

/** Whether a folder is there already, as mkdir says of one another command made first. */
const there = (error: unknown): boolean =>
  error instanceof Error && "code" in error && error.code === "EEXIST";

/** This program as a command: the single executable, or Node with its script. */
export const self = (): string[] =>
  isSea() ? [process.execPath] : [process.execPath, ...process.execArgv, process.argv[1] ?? ""];

export function alive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch {
    return false;
  }
}

const said = (exit: Said["exit"], text: string): Said => ({ exit, text });

/** Whether the file on disk is no longer the one the folder was laid out from: the save wrote it. Writes no state. */
function written(file: string): boolean {
  const p = pathsOf(file);
  const base = readBase(p);
  return base !== null && existsSync(p.file) && versionAt(p.file) !== base.version;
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

function ended(file: string, log: string): Said {
  return said(1, endedText(pathsOf(file).name, written(file), log));
}

/** What the worker wrote as it ran, or nothing where it left no log. */
function logOf(dir: string): string {
  try {
    return readFileSync(join(dir, "worker.log"), "utf8");
  } catch {
    return "";
  }
}

/** The worker's answer once it gave one, or null at the limit; its folder is removed once it answered or ended. */
async function answerOf(
  file: string,
  dir: string,
  pid: number,
  limit: Limit,
): Promise<Said | null> {
  for (;;) {
    const a = readJson(join(dir, "answer.json"), AnswerSchema);
    const gone = a === null && !alive(pid);
    if (a !== null || gone) {
      const log = a === null ? logOf(dir) : "";
      rmSync(dir, { recursive: true, force: true });
      return a ?? ended(file, log);
    }
    if (limit.left() <= MARGIN_MS) return null;
    await new Promise((r) => setTimeout(r, Math.min(POLL_MS, limit.left() - MARGIN_MS)));
  }
}

function stillSaving(file: string, pid: number, limit: Limit): Said {
  const p = pathsOf(file);
  const now = written(file)
    ? `it wrote ${p.name} and lays the folder out again`
    : `${p.name} is not written yet`;
  return said(
    1,
    `Still saving: ao answers within ${limit.seconds} s, and this save takes longer, so it goes on in process ${pid}; ${now}. Leave the folder's files as they are until it ends. ao save "${file}" waits for it, up to ${limit.seconds} s again, and prints its receipt; kill ${pid} stops it and leaves the file whole.`,
  );
}

/** A save an earlier call left going: its answer, waited for until the limit, or that it still goes on; null: none. */
export async function earlier(
  file: string,
  limit: Limit,
): Promise<{ readonly said: Said; readonly going: boolean } | null> {
  const dir = dirOf(file);
  if (!existsSync(dir)) return null;
  const run = readJson(join(dir, "run.json"), RunSchema);
  if (run === null) {
    // A command ended before it named its worker: nothing waits on what it left.
    rmSync(dir, { recursive: true, force: true });
    return null;
  }
  const done = await answerOf(file, dir, run.pid, limit);
  return done === null
    ? { said: stillSaving(file, run.pid, limit), going: true }
    : { said: done, going: false };
}

/** The save in a worker of its own, started by `command` with the save's `args`, waited for until the limit. */
export async function goingSave(
  args: readonly string[],
  file: string,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  command: readonly string[] = self(),
): Promise<Said> {
  const dir = dirOf(file);
  try {
    mkdirSync(dir);
  } catch (error) {
    // Another command on the file started a save just now.
    if (there(error)) return (await earlier(file, limit))?.said ?? said(2, `ao: ${dir} is in use`);
    // A directory that takes no folder holds no document's folder either: the save says what is missing.
    return runAo(args, env, limit);
  }
  const log = openSync(join(dir, "worker.log"), "w");
  const [program = "", ...first] = command;
  const child = spawn(program, [...first, ...args], {
    detached: true,
    stdio: ["ignore", log, log],
    env: { ...env, [WORKER_VAR]: dir, [LIMIT_VAR]: String(Math.max(CAP_S, limit.seconds)) },
  });
  closeSync(log);
  const pid = child.pid;
  if (pid === undefined) {
    rmSync(dir, { recursive: true, force: true });
    return said(2, `ao: the save of ${file} could not start its process`);
  }
  writeAtomic(join(dir, "run.json"), `${JSON.stringify({ pid })}\n`);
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
  const a = await answerOf(file, dir, pid, limit);
  for (const s of SIGNALS) process.off(s, stop);
  child.unref();
  return a ?? stillSaving(file, pid, limit);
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
    verb === "save" ? await goingSave(args, file, env, limit) : await runAo(args, env, limit);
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
