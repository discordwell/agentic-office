// ao check from the command line or ao mcp, in a process of its own: the engine's work holds a process's one thread, so
// no timer of that process could end it. The check writes each part as it ends; at the call's limit it is stopped,
// and the answer says what it found and which parts it did not come to.
import { spawn, type ChildProcess } from "node:child_process";
import { writeSync } from "node:fs";
import { COPIES_VAR } from "@agentic-office/host/copy-folder";
import type { Ahead } from "../ahead.ts";
import { LIMIT_VAR, type Limit } from "../limit.ts";
import type { Said } from "../verbs.ts";
import { answerOf, checked, checkedByItself } from "./check.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import { ownCopies } from "./own-copies.ts";
import { apartFor, CHECK_VAR, PARTS, type Done } from "./parts.ts";
import { watched } from "./typed-in-look.ts";

/** Where a check's own process writes its parts. */
const PARTS_FD = 3;
/** The command answers this long before its limit, the time its answer takes. */
const MARGIN_MS = 500;
const SIGNALS = ["SIGTERM", "SIGINT", "SIGHUP"] as const;

/** Writes a part that ended for the command that waits on it; nothing in a process no command waits on. */
export const partTold = (env: NodeJS.ProcessEnv): ((done: Done) => void) =>
  env[CHECK_VAR] === undefined ? () => undefined : (done) => void writeSync(PARTS_FD, `${JSON.stringify(done)}\n`);

/** What a check's process wrote until it ended, or was stopped: its answer, null where it gave none, and its parts. */
interface Ran {
  readonly said: Said | null;
  readonly done: readonly Done[];
}

/** This program as a command, once it runs as one: null in a process that only calls ao's functions. */
let program: readonly string[] | null = null;
/** The process of it that waits for the first check, where there is one. */
let waiting: Ahead | null = null;
export const runsAs = (command: readonly string[] | null, ahead: Ahead | null = null): void => {
  program = command;
  waiting = ahead;
};

/** A check's process: the one that waits for it, or a new one that runs `command`. */
function started(command: readonly string[], args: readonly string[], env: NodeJS.ProcessEnv, own: Readonly<Record<string, string | undefined>>, limit: Limit): ChildProcess {
  const lasts = (ms: number): string => String(Math.max(1, Math.ceil(ms / 1000)));
  const ahead = waiting;
  waiting = null;
  const told = ahead?.runs({
    args,
    cwd: process.cwd(),
    env: { ...Object.fromEntries(Object.entries(own).map(([name, value]) => [name, value ?? null])), [LIMIT_VAR]: lasts(limit.left() + ahead.age()) },
  });
  if (told != null) return told;
  const [name = "", ...first] = command;
  return spawn(name, [...first, ...args], { stdio: ["ignore", "pipe", "inherit", "pipe"], env: { ...env, ...own, [LIMIT_VAR]: lasts(limit.left()) } });
}

/** Runs `command` with a check's `args` until `limit`, or until it came to its first `most` parts. */
async function ranApart(args: readonly string[], env: NodeJS.ProcessEnv, limit: Limit, command: readonly string[], most: number): Promise<Ran> {
  const copies = ownCopies();
  const child = started(command, args, env, { [CHECK_VAR]: apartFor(most), [COPIES_VAR]: copies.dir }, limit);
  copies.usedBy(child.pid);
  const [text, parts] = [child.stdout, child.stdio[PARTS_FD]].map((stream) => {
    const got: Buffer[] = [];
    stream?.on("data", (b: Buffer) => got.push(b));
    return (): string => Buffer.concat(got).toString("utf8");
  });
  const done = (): Done[] => (parts?.() ?? "").split("\n").slice(0, -1).map((l) => JSON.parse(l) as Done);
  child.stdio[PARTS_FD]?.on("data", () => {
    if (done().length >= most) child.kill("SIGKILL");
  });
  // A command that is stopped takes its check with it.
  const stop = (): void => {
    child.kill("SIGKILL");
    process.exit(2);
  };
  for (const s of SIGNALS) process.on(s, stop);
  const exit = await new Promise<number | null>((resolve) => {
    const timer = setTimeout(() => child.kill("SIGKILL"), Math.max(0, limit.left() - MARGIN_MS));
    child.on("error", () => resolve(null));
    child.on("close", (code) => {
      clearTimeout(timer);
      resolve(code);
    });
  });
  await copies.removed();
  for (const s of SIGNALS) process.off(s, stop);
  const answered = (exit === 0 || exit === 1 || exit === 2) && text?.() !== "";
  return { said: answered ? { exit, text: (text?.() ?? "").trimEnd() } : null, done: done() };
}

const nameIn = (path: string): string => path.split(/[\\/]/u).at(-1) ?? path;

/** A check's answer, run by `command` with its `args`, which name `file` and the file it was, until `limit`. */
export async function checkApart(args: readonly string[], { file, against }: { readonly file: string; readonly against: string | null }, env: NodeJS.ProcessEnv, limit: Limit, command: readonly string[]): Promise<Said> {
  const run = (): Promise<Ran> => ranApart(args, env, limit, command, Infinity);
  // Storing the values writes to the workbook itself.
  const { said, done } = await (args.includes("--values") ? run() : watched(file, env, run));
  if (said !== null) return said;
  const why = limit.left() > MARGIN_MS ? "the check broke off" : null;
  const kind = kindOf(file);
  return kind === null ? { exit: 2, text: `ao check: the check of ${file} was ended before it came to anything` } : answerOf(nameIn(file), against === null ? null : { said: nameIn(against), own: false }, kind, done, [], limit.seconds, why);
}

/** The parts of a check that came to an end, and the numbers of those that its process was ended before, or died before. */
export interface Parts {
  readonly done: readonly Done[];
  readonly missed: readonly number[];
}

/** The first `most` parts of the check of `file` against `old`, null for what ao check finds by itself, those it comes to by `limit`.
 *  `isHere`: in this process, which no limit ends within a part. */
export async function firstParts(file: string, old: string | null, most: number, env: NodeJS.ProcessEnv, limit: Limit, isHere = false): Promise<Parts> {
  const kind = kindOf(file);
  if (kind === null) return { done: [], missed: [] };
  const first = [...PARTS[kind].keys()].slice(0, most);
  /** A part that came to no end in a check that did needs a program that is not there, or does not answer: that is no news. */
  const partsOf = (done: readonly Done[], wasEnded: boolean): Parts => ({
    done,
    missed: first.filter((k) => (wasEnded ? !done.some((d) => d.part === k && d.found !== null) : done.some((d) => d.part === k && d.failed === true))),
  });
  if (program !== null && !isHere) {
    const { said, done } = await ranApart(["check", file, ...(old === null ? [] : ["--against", old])], env, limit, program, most);
    return partsOf(done.slice(0, most), said === null);
  }
  const done: Done[] = [];
  for await (const part of old === null ? checkedByItself(file, kind, env, limit) : checked(kind, bytesOf(old), bytesOf(file), env, limit, { was: nameIn(old), now: nameIn(file), file })) if (done.push(part) >= most) break;
  return partsOf(done, limit.left() === 0);
}
