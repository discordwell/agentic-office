// `ao save` as the command line runs it, for tests of a save that may not end: a save in a process of its own,
// answered by the limit even where it does not end, which then says it goes on in its process. A save still going
// is waited for once, as `ao save` again waits for it, so a loaded machine's slow save gives its receipt; one still
// going after that is stopped, its answer kept, so a save that never ends fails its test.
import { spawn } from "node:child_process";
import { join } from "node:path";

const MAIN = join(import.meta.dirname, "..", "main.ts");

/** ao as a command, as a server's save starts it in a process of its own. */
export const AO_COMMAND: readonly string[] = [process.execPath, MAIN];

/** A command's output without the lines it prints as it goes on a loaded machine, "12 s: … is being saved": its answer alone. */
export const answerIn = (printed: string): string => printed.replace(/^\d+ s: .* is being saved.*\n/gmu, "");

/** No renderer, and an answer within 30 s. */
export const COMMAND_ENV = { PATH: "", AO_LIMIT_S: "30" };

/** The wait for a save still going: `ao save` again, answered within 20 s. */
const WAIT_ENV = { ...COMMAND_ENV, AO_LIMIT_S: "20" };

/**
 * The most a test of one save by command takes: its answer, the wait, and each process's start on a loaded machine. A
 * test of two saves takes twice this.
 */
export const SAVE_MS = 75_000;

/** Saves still going in a process of their own, stopped when the test process ends if a test's time ran out first. */
const going = new Set<number>();
process.once("exit", () => stopGoing());

function stopGoing(): void {
  for (const pid of going) {
    try {
      process.kill(pid);
    } catch {
      // It ended on its own.
    }
  }
  going.clear();
}

async function command(
  file: string,
  env: Record<string, string>,
): Promise<{ exit: number | null; text: string }> {
  const child = spawn(process.execPath, [MAIN, "save", file], { env, stdio: "pipe" });
  let text = "";
  child.stdout.on("data", (d: Buffer) => (text += d.toString()));
  child.stderr.on("data", (d: Buffer) => (text += d.toString()));
  const exit = await new Promise<number | null>((done) => child.on("exit", done));
  return { exit, text: answerIn(text) };
}

const goingIn = (text: string): number | null => {
  const pid = /goes on in process (\d+)/u.exec(text)?.[1];
  return pid === undefined ? null : Number(pid);
};

/** The save's exit code and all it printed; a save still going after the wait is stopped, and its answer kept. */
export async function savedByCommand(file: string): Promise<{ exit: number | null; text: string }> {
  let out = await command(file, COMMAND_ENV);
  const first = goingIn(out.text);
  if (first !== null) {
    going.add(first);
    out = await command(file, WAIT_ENV);
  }
  const still = goingIn(out.text);
  if (still !== null) going.add(still);
  stopGoing();
  return out;
}
