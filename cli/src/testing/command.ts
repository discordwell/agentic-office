// `ao save` as the command line runs it, for tests of a save that may not end: a save in a process of its own,
// answered by the limit even where it does not end, which then says it goes on in its process; that process is stopped.
import { spawn } from "node:child_process";
import { join } from "node:path";

const MAIN = join(import.meta.dirname, "..", "main.ts");

/** No renderer, and an answer within 30 s. */
export const COMMAND_ENV = { PATH: "", AO_LIMIT_S: "30" };

/** The save's exit code and all it printed; a save still going at the limit is stopped, and its answer kept. */
export async function savedByCommand(file: string): Promise<{ exit: number | null; text: string }> {
  const child = spawn(process.execPath, [MAIN, "save", file], { env: COMMAND_ENV, stdio: "pipe" });
  let text = "";
  child.stdout.on("data", (d: Buffer) => (text += d.toString()));
  child.stderr.on("data", (d: Buffer) => (text += d.toString()));
  const exit = await new Promise<number | null>((done) => child.on("exit", done));
  const going = /goes on in process (\d+)/u.exec(text)?.[1];
  if (going !== undefined) process.kill(Number(going));
  return { exit, text };
}
