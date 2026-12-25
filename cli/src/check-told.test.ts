// ao check runs the check in a process that loads ao beside it and is then told what to look at: its answer and exit
// code are the check's, and it goes with a command that is stopped before it told it anything.
import { spawn, spawnSync } from "node:child_process";
import { join } from "node:path";
import { expect, it } from "vitest";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const MAIN = join(import.meta.dirname, "main.ts");
const files = (): string[] => {
  const [old, now] = [wordFile("Rules as they were.docx", para("The gate is locked at dusk, and the key hangs in the porch.")), wordFile("Rules.docx", para("The gate is locked at dusk, and the key hangs in the TBC."))];
  return [now, "--against", old];
};
const isThere = (pid: number): boolean => {
  try {
    return process.kill(pid, 0);
  } catch {
    return false;
  }
};
const until = async (is: () => boolean): Promise<void> => {
  for (let n = 0; n < 600 && !is(); n++) await new Promise((r) => setTimeout(r, 50));
};

it("answers what the check finds, with its exit code", () => {
  const { status, stdout } = spawnSync(process.execPath, [MAIN, "check", ...files()], { encoding: "utf8", env: { ...process.env, SOFFICE: "none" } });
  expect(stdout).toContain("Rules.docx against Rules as they were.docx, the worst first:");
  expect(stdout).toContain('"TBC"');
  expect(status).toBe(1);
}, 60_000);

it("leaves no process where the command is stopped before it told it what to check", async () => {
  const command = spawn(process.execPath, [MAIN, "check", ...files()], { stdio: "ignore" });
  const begun = (): number | undefined =>
    [...spawnSync("ps", ["-A", "-o", "pid=,ppid=,args="], { encoding: "utf8" }).stdout.matchAll(/^ *(\d+) +(\d+) .*main\.ts/gmu)].flatMap(([, pid, parent]) => (Number(parent) === command.pid ? [Number(pid)] : []))[0];
  let own: number | undefined;
  await until(() => (own = begun()) !== undefined);
  command.kill("SIGKILL");
  expect(own).toBeDefined();
  await until(() => !isThere(own ?? 0));
  expect(isThere(own ?? 0)).toBe(false);
}, 60_000);
