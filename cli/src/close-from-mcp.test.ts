// ao mcp's close, and its save with close, on a folder a shell of the client's stands in. The shell does not run ao
// mcp, so it is looked for among all the processes: its folder stays, empty, and the answer says so, as the command's
// does. Where none stands there, the answer says where the next command starts, since most clients start each in a new
// shell in the folder the last one ended in.
import { spawn, type ChildProcess } from "node:child_process";
import { existsSync, readdirSync } from "node:fs";
import { dirname } from "node:path";
import { afterEach, expect, it } from "vitest";
import { aoServer, type AoServer } from "./mcp.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

const servers: AoServer[] = [];
const shells: ChildProcess[] = [];
afterEach(async () => {
  for (const s of shells.splice(0)) s.kill();
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

const file = (): string => wordFile("Quay house.docx", "<w:p><w:r><w:t>It opens at eight.</w:t></w:r></w:p>");
function call(tool: string, args: Record<string, unknown>) {
  const s = aoServer({ PATH: "" });
  servers.push(s);
  return s.service.call(tool, args);
}
/** A process that stands in `dir`, as a client's shell does, until the test ends. */
async function shellIn(dir: string): Promise<void> {
  const shell = spawn("/bin/sh", ["-c", "echo in; exec sleep 60"], { cwd: dir, stdio: ["ignore", "pipe", "ignore"] });
  shells.push(shell);
  await new Promise((there) => shell.stdout?.once("data", there));
}
const SHOWS = existsSync("/proc/self/cwd");

it.runIf(SHOWS).each([["close"], ["save"]])(
  "%s keeps the folder a shell stands in, empty, and says so",
  async (tool) => {
    const doc = file();
    await call("open", { path: doc });
    await shellIn(`${doc}.ao`);
    if (tool === "save") editBody(doc, (ls) => ls.map((l) => l.replace("eight", "nine")));
    const { text, isError } = await call(tool, { path: doc, ...(tool === "save" ? { close: true } : {}) });
    expect(isError, text).toBe(false);
    expect(readdirSync(`${doc}.ao`)).toEqual([]);
    expect(text).toContain("but for the folder your shell is in, which stays, empty");
    expect(text).toContain(`run cd "${dirname(doc)}" && ao close "Quay house.docx" to remove it too.`);
    expect(mainXml(doc)).toContain(tool === "save" ? "nine" : "eight");
  },
);

it("says where to start the next command, where no shell stands in the folder it removes", async () => {
  const doc = file();
  await call("open", { path: doc });
  const { text } = await call("close", { path: doc });
  expect(existsSync(`${doc}.ao`)).toBe(false);
  expect(text.split("\n").at(-1)).toBe(
    `If the last command of your shell ended inside ${doc}.ao, begin its next one with cd "${dirname(doc)}": a command that starts in a folder that is gone fails.`,
  );
});
