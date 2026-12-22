// ao check from the command line or ao mcp, in a process of its own: the engine's work holds a process's one thread, so
// no timer of that process could end it. The check writes each part as it ends; at the call's limit it is stopped,
// and the answer says what it found and which parts it did not come to.
import { spawn } from "node:child_process";
import { writeSync } from "node:fs";
import { LIMIT_VAR, type Limit } from "../limit.ts";
import type { Said } from "../verbs.ts";
import { answerOf, kindOf } from "./check.ts";
import type { Done } from "./parts.ts";

/** Set in the environment of a check's own process, which writes its parts to PARTS_FD. */
export const CHECK_VAR = "AO_CHECK_APART";
const PARTS_FD = 3;
/** The command answers this long before its limit, the time its answer takes. */
const MARGIN_MS = 500;
const SIGNALS = ["SIGTERM", "SIGINT", "SIGHUP"] as const;

/** Writes a part that ended for the command that waits on it; nothing in a process no command waits on. */
export const partTold = (env: NodeJS.ProcessEnv): ((done: Done) => void) =>
  env[CHECK_VAR] === undefined ? () => undefined : (done) => void writeSync(PARTS_FD, `${JSON.stringify(done)}\n`);

/** Runs `command` with a check's `args`, which name `file` and the file it was, until `limit`. */
export async function checkApart(args: readonly string[], { file, against }: { readonly file: string; readonly against: string | null }, env: NodeJS.ProcessEnv, limit: Limit, command: readonly string[]): Promise<Said> {
  const kind = kindOf(file);
  const [program = "", ...first] = command;
  const child = spawn(program, [...first, ...args], {
    stdio: ["ignore", "pipe", "inherit", "pipe"],
    env: { ...env, [CHECK_VAR]: "1", [LIMIT_VAR]: String(Math.max(1, Math.ceil(limit.left() / 1000))) },
  });
  const [text, parts] = [child.stdout, child.stdio[PARTS_FD]].map((stream) => {
    const got: Buffer[] = [];
    stream?.on("data", (b: Buffer) => got.push(b));
    return (): string => Buffer.concat(got).toString("utf8");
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
  for (const s of SIGNALS) process.off(s, stop);
  if ((exit === 0 || exit === 1 || exit === 2) && text?.() !== "") return { exit, text: (text?.() ?? "").trimEnd() };
  const done = (parts?.() ?? "").split("\n").slice(0, -1).map((l) => JSON.parse(l) as Done);
  return kind === null ? { exit: 2, text: `ao check: the check of ${file} was ended before it came to anything` } : answerOf(file.split(/[\\/]/u).at(-1) ?? file, against, kind, done, [], limit.seconds);
}
