// The folders that shells stand in. A shell whose folder is gone fails its next command, so a close keeps the folder that
// a shell stands in, empty, and says how to be rid of it; a command given from inside a file's folder, or from one that
// is gone, works on the file that its name means there.
import { spawn, spawnSync, type ChildProcess } from "node:child_process";
import { existsSync, mkdirSync, readdirSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { aoServer } from "./mcp.ts";
import { foldersTold } from "./shell-folder.ts";
import { builtAo } from "./testing/built.ts";
import { removeCopies } from "./testing/files.ts";
import { ao, bytesAt, folderOf, KINDS, LET, put, typed } from "./testing/kinds.ts";
import { removeScratch } from "./testing/scratch.ts";

const shells: ChildProcess[] = [];
afterEach(() => {
  for (const s of shells.splice(0)) s.kill();
  removeScratch();
  removeCopies();
});

const AO = `"${process.execPath}" "${builtAo()}"`;
/** One bash that starts in `cwd` and runs these lines, as a shell that a program keeps does. */
function bash(cwd: string, ...lines: string[]): { status: number | null; out: string; last: string } {
  const run = spawnSync("/bin/bash", ["-c", lines.join("\n")], { cwd, encoding: "utf8" });
  const out = `${run.stdout}${run.stderr}`.trimEnd();
  return { status: run.status, out, last: out.split("\n").at(-1) ?? "" };
}
/** A process that stands in `dir` until the test ends. */
async function standsIn(dir: string): Promise<void> {
  const shell = spawn("/bin/sh", ["-c", "echo in; exec sleep 60"], { cwd: dir, stdio: ["ignore", "pipe", "ignore"] });
  shells.push(shell);
  await new Promise((there) => shell.stdout?.once("data", there));
}
/** Only Linux shows ao the folder of a shell that does not run it. */
const SHOWS = existsSync("/proc/self/cwd");

test("a close from a shell inside the file's folder, by its bare name, keeps that folder, empty, so that the shell goes on, and says what removes it", async () => {
  const path = put("a Word file");
  await ao("open", path);
  typed(path, LET, "Dunmarrow Sailing 12");
  const name = basename(path);
  const deep = join(folderOf(path), "work/drafts");
  mkdirSync(deep, { recursive: true });
  expect(bash(deep, `${AO} save "${name}"`)).toMatchObject({ status: 0, out: expect.stringContaining("Saved Slips.docx: 1 change") });
  expect(bash(folderOf(path), `${AO} save "Rates.docx"`)).toMatchObject({ status: 2, out: expect.stringContaining(`ao: no file ${join(folderOf(path), "Rates.docx")}`) });
  const shell = bash(folderOf(path), `${AO} close "${name}" && pwd -P`);
  expect([shell.status, basename(shell.last), readdirSync(folderOf(path), { recursive: true, withFileTypes: true }).filter((e) => e.isFile())]).toEqual([0, basename(folderOf(path)), []]);
  expect(shell.out).toContain(`run cd "${dirname(path)}" && ao close "${name}" to remove it too.`);
  // The empty folder counts as closed: it is opened into and closed again.
  expect([(await ao("open", path)).exit, (await ao("close", path)).exit, existsSync(folderOf(path))]).toEqual([0, 0, false]);
});

test("a close from outside keeps the folder that a shell stands in, says nothing of folders where none ever stood, and gives the cd to one that came out just before", async () => {
  const path = put("a Word file");
  const [name, dir] = [basename(path), dirname(path)];
  await ao("open", path);
  if (SHOWS) {
    const inside = bash(folderOf(path), `(cd .. && ${AO} close "${name}") && pwd -P`);
    expect([inside.status, basename(inside.last), inside.out.includes(`run cd "${dir}" && ao close "${name}"`)]).toEqual([0, basename(folderOf(path)), true]);
    await ao("open", path);
  }
  const out = bash(folderOf(path), `cd "${dir}" && ${AO} close "${name}"`);
  expect([out.status, existsSync(folderOf(path)), out.last.endsWith(`begin the next one with cd "${dir}".`)]).toEqual([0, false, true]);
  await ao("open", path);
  expect(bash(dir, `${AO} close "${name}"`).out).toBe(`Closed: ${folderOf(path)}/ is removed.`);
});

test.runIf(SHOWS)("a close over MCP, and a save that closes, keep the folder that a client's shell stands in", async () => {
  const server = aoServer({ PATH: "" });
  for (const tool of ["close", "save"] as const) {
    const path = put("a deck");
    await ao("open", path);
    await standsIn(folderOf(path));
    if (tool === "save") typed(path, LET, "Dunmarrow Sailing 12");
    const { text, isError } = await server.service.call(tool, tool === "save" ? { path, close: true } : { path });
    expect([isError, readdirSync(folderOf(path)), text.includes("but for the folder your shell is in, which stays, empty")], text).toEqual([false, [], true]);
    expect(Buffer.compare(bytesAt(path), KINDS["a deck"].bytes) === 0).toBe(tool === "close");
  }
  await server.close();
});

test("a command from a folder that is gone works on a file it names by its bare name or its path from there, and else says the cd to write", async () => {
  const path = put("a Word file");
  const dir = dirname(path);
  await ao("open", path);
  for (const named of [basename(path), join("..", basename(path))]) {
    const run = bash(folderOf(path), `rm -r "${folderOf(path)}"`, `${AO} open "${named}"`);
    expect([run.status, existsSync(join(folderOf(path), "body.md")), run.last.includes(`run cd "${dir}" before its next command`)], run.out).toEqual([0, true, true]);
  }
  const none = bash(folderOf(path), `rm -r "${folderOf(path)}"`, `${AO} open "Rates.docx"`);
  expect([none.status, none.out.split("\n").length, none.last.includes(`run cd "${dir}", then give the command again`)]).toEqual([2, 1, true]);
});

const TOOLS = ["ps", "lsof"].every((t) => ["/usr/sbin", "/usr/bin", "/bin"].some((d) => existsSync(join(d, t))));

test.runIf(TOOLS)("where the system has no /proc, ps and lsof tell the folders that shells stand in, blanks and accents in their names as they are", async () => {
  const dir = join(dirname(put("a Word file")), "Forêt plan · été.docx.ao");
  mkdirSync(dir);
  await standsIn(dir);
  expect([foldersTold(true).includes(dir), foldersTold(false).includes(dir)]).toEqual([true, false]);
});
