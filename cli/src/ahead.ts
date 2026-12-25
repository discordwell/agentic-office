// ao check runs the check in a process of its own (check/apart.ts), and to load the program takes more than half a
// second. So that process is started with the command and loads beside it, and is told on its standard input what to run.
import { spawn, type ChildProcess } from "node:child_process";
import { isSea } from "node:sea";
import { CHECK_VAR } from "./check/parts.ts";

/** Set in the environment of a process that is to be told its command. */
const TOLD_VAR = "AO_TOLD";

/** This program as a command: the single executable, or Node with its script. */
export const self = (): string[] => (isSea() ? [process.execPath] : [process.execPath, ...process.execArgv, process.argv[1] ?? ""]);

interface Order {
  readonly args: readonly string[];
  /** The folder the command stands in: the one it was given in may be gone. */
  readonly cwd: string;
  /** What its environment has beside this process's; null: without that. */
  readonly env: Readonly<Record<string, string | null>>;
}

/** A process that loads ao, or has, and waits for its command. */
export interface Ahead {
  /** Milliseconds since it was started, which its own limit counts from. */
  readonly age: () => number;
  /** Tells it the command; null where it is there no more. */
  readonly runs: (order: Order) => ChildProcess | null;
}

/** Set by plugin/hooks/stop.sh where a turn changed a document so large that its check runs in a process of its own. */
const LARGE_VAR = "AO_LARGE";

/** One for the check that `given` asks for, or that the end of a turn comes to; null for any other command, and for a check in its own process. */
export function ahead(given: readonly string[], env: NodeJS.ProcessEnv): Ahead | null {
  const checks = (given[0] === "check" && given.length > 1) || (given[0] === "pending" && env[LARGE_VAR] !== undefined);
  if (!checks || env[CHECK_VAR] !== undefined) return null;
  const [program = "", ...first] = self();
  const started = performance.now();
  const child = spawn(program, first, { stdio: ["pipe", "pipe", "inherit", "pipe"], env: { ...env, [TOLD_VAR]: "1" } });
  child.on("error", () => undefined);
  child.stdin?.on("error", () => undefined);
  process.once("exit", () => child.kill("SIGKILL"));
  return {
    age: () => performance.now() - started,
    runs: (order) => {
      if (child.pid === undefined || child.exitCode !== null || child.signalCode !== null) return null;
      // A line: the end of its input would reach it only once this process turns to its other work again.
      child.stdin?.end(`${JSON.stringify(order)}\n`);
      return child;
    },
  };
}

export const isTold = (env: NodeJS.ProcessEnv): boolean => env[TOLD_VAR] !== undefined;

/** The command this process is told, with its folder and its environment set for it; null where the one that started it ended without a word. */
export async function commandTold(): Promise<readonly string[] | null> {
  const got: Buffer[] = [];
  for await (const chunk of process.stdin) {
    got.push(chunk as Buffer);
    if ((chunk as Buffer).at(-1) === 0x0a) break;
  }
  if (got.length === 0) return null;
  const { args, cwd, env } = JSON.parse(Buffer.concat(got).toString("utf8")) as Order;
  process.chdir(cwd);
  for (const [name, value] of Object.entries({ ...env, [TOLD_VAR]: null }))
    if (value === null) delete process.env[name];
    else process.env[name] = value;
  return args;
}
