// The working folders of the shells around ao where the system has no /proc, as macOS has none: ps and lsof tell them,
// so a close there keeps the folder a shell stands in as one on Linux does. Both tools are there on Linux too.
import { spawn, type ChildProcess } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, realpathSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { foldersTold } from "./shell-folder.ts";

const made: string[] = [];
const shells: ChildProcess[] = [];
afterEach(() => {
  for (const s of shells.splice(0)) s.kill();
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
});

const TOOLS = ["ps", "lsof"].every((t) => ["/usr/sbin", "/usr/bin", "/bin"].some((d) => existsSync(join(d, t))));
const folder = (name: string): string => {
  const top = realpathSync(mkdtempSync(join(tmpdir(), "ao-test-")));
  made.push(top);
  mkdirSync(join(top, name));
  return join(top, name);
};

it.runIf(TOOLS)("names the folder of a shell beside ao, blanks and accents in its name as they are", async () => {
  const dir = folder("Forêt plan · été.docx.ao");
  const shell = spawn("/bin/sh", ["-c", "echo in; exec sleep 60"], { cwd: dir, stdio: ["ignore", "pipe", "ignore"] });
  shells.push(shell);
  await new Promise((there) => shell.stdout?.once("data", there));
  expect(foldersTold(true)).toContain(dir);
  // It does not run ao.
  expect(foldersTold(false)).not.toContain(dir);
});

it.runIf(TOOLS)("names the folder of a shell that runs ao, where the command itself left it", async () => {
  const dir = folder("Hedge plan.docx.ao");
  const module = join(import.meta.dirname, "shell-folder.ts");
  const js = `import(${JSON.stringify(module)}).then((m) => console.log(JSON.stringify(m.foldersTold(false))))`;
  const shell = spawn("/bin/sh", ["-c", `(cd / && "${process.execPath}" -e '${js}'); exit 0`], { cwd: dir });
  let out = "";
  shell.stdout.on("data", (d: Buffer) => (out += d.toString()));
  await new Promise((done) => shell.on("close", done));
  expect(JSON.parse(out)).toContain(dir);
});
