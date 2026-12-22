// A shell that stands in a document's folder when the folder goes: a close given from a subshell beside the folder
// keeps the shell's folder as one given inside it does, a close whose shell came out of the folder just before ends
// with the cd to write, and a command given from a folder that is gone already does its work where the paths it names
// can be found, or says the cd to write.
import { spawnSync } from "node:child_process";
import { existsSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";
import { builtAo } from "./testing/built.ts";

afterEach(removeCopies);

const AO = `"${process.execPath}" "${builtAo()}"`;

/** A Word file with its folder open. */
async function opened(name: string): Promise<{ file: string; folder: string }> {
  const file = wordFile(name, "<w:p><w:r><w:t>The hayrick is thatched in April.</w:t></w:r></w:p>");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return { file, folder: `${file}.ao` };
}

/** One bash that starts in `cwd` and runs these lines, as a shell an agent keeps does. */
function shell(cwd: string, ...lines: string[]): { status: number | null; out: string; last: string } {
  const run = spawnSync("/bin/bash", ["-c", lines.join("\n")], { cwd, encoding: "utf8" });
  const out = `${run.stdout}${run.stderr}`;
  return { status: run.status, out, last: out.trimEnd().split("\n").at(-1) ?? "" };
}

describe("a close whose shell is in the folder it closes", () => {
  // Only Linux shows ao the folder of the shell above it.
  it.runIf(existsSync("/proc/self/cwd"))("keeps the shell's folder where a subshell outside it gives the close", async () => {
    const { file, folder } = await opened("Hayrick notes.docx");
    const run = shell(folder, `(cd .. && ${AO} close "${basename(file)}") && pwd -P`);
    expect({ status: run.status, there: existsSync(folder), last: run.last }).toEqual({
      status: 0,
      there: true,
      last: expect.stringContaining(basename(folder)) as unknown,
    });
    expect(run.out).toContain(`run cd "${dirname(file)}" && ao close "${basename(file)}"`);
  });

  it("ends with the cd to write where the shell came out of the folder just before", async () => {
    const { file, folder } = await opened("Lambing notes.docx");
    const run = shell(folder, `cd "${dirname(file)}" && ${AO} close "${basename(file)}"`);
    expect({ status: run.status, there: existsSync(folder) }).toEqual({ status: 0, there: false });
    expect(run.last).toContain(folder);
    expect(run.last).toContain(`begin the next one with cd "${dirname(file)}".`);
  });

  it("says no cd where the shell was never in the folder", async () => {
    const { file, folder } = await opened("Gosling notes.docx");
    const run = shell(dirname(file), `${AO} close "${basename(file)}"`);
    expect(run.out.trimEnd()).toBe(`Closed: ${folder}/ is removed.`);
  });
});

describe("a command given from a folder that is gone", () => {
  it.each([
    ["its bare name", (file: string) => basename(file)],
    ["its path from there", (file: string) => join("..", basename(file))],
    ["its whole path", (file: string) => file],
  ])("does its work on a document named by %s, and ends with the cd to write", async (_, named) => {
    const { file, folder } = await opened("Otter count.docx");
    const run = shell(folder, `rm -r "${folder}"`, `${AO} open "${named(file)}"`);
    expect({ status: run.status, laid: existsSync(join(folder, "body.md")) }).toEqual({
      status: 0,
      laid: true,
    });
    expect(run.last).toContain(`run cd "${dirname(file)}" before its next command`);
  });

  it("says the cd to write where the name it gives is not found", async () => {
    const { file, folder } = await opened("Otter list.docx");
    const run = shell(folder, `rm -r "${folder}"`, `${AO} open "Otter map.docx"`);
    expect(run.status).toBe(2);
    expect(run.out.trimEnd().split("\n")).toHaveLength(1);
    expect(run.last).toContain(`run cd "${dirname(file)}", then give the command again`);
  });
});
