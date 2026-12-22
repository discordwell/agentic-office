// ao close run from a shell whose folder is inside the folder it closes: the close removes every file and keeps the
// shell's folder, empty, so a shell that records its folder after each command (cmd && pwd -P) finds it, and the
// command exits 0. ao takes that empty folder as closed: it opens the file into it and closes it again.
import { spawnSync } from "node:child_process";
import { existsSync, readdirSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";
import { builtAo } from "./testing/built.ts";

afterEach(removeCopies);

const MAIN = builtAo();

/** The files under `dir`, folders apart. */
const filesIn = (dir: string): string[] =>
  readdirSync(dir, { recursive: true, withFileTypes: true })
    .filter((e) => !e.isDirectory())
    .map((e) => e.name);

it("ao close from a shell inside the folder exits 0 for a shell that records its folder, and leaves the file closed", async () => {
  const file = wordFile(
    "Pond notes.docx",
    "<w:p><w:r><w:t>The pond is cleared in May.</w:t></w:r></w:p>",
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const folder = `${file}.ao`;
  // bash, whose pwd -P fails in a removed folder, as a shell that records its folder runs it; dash's does not.
  const shell = spawnSync(
    "/bin/bash",
    ["-c", `"${process.execPath}" "${MAIN}" close "${file}" && pwd -P`],
    {
      cwd: folder,
      encoding: "utf8",
    },
  );
  const left = existsSync(folder) ? filesIn(folder) : null;
  const opened = await runAo(["open", file], {});
  const closed = await runAo(["close", file], {});
  expect({
    shell: shell.status,
    left,
    opened: opened.exit,
    closed: closed.exit,
    gone: existsSync(folder),
  }).toEqual({ shell: 0, left: [], opened: 0, closed: 0, gone: false });
});

it("says why the shell's folder stays, and the command run outside it that removes it", async () => {
  const file = wordFile("Moat notes.docx", "<w:p><w:r><w:t>The moat is dredged in June.</w:t></w:r></w:p>");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const folder = `${file}.ao`;
  const shell = spawnSync("/bin/bash", ["-c", `"${process.execPath}" "${MAIN}" close "${file}"`], {
    cwd: folder,
    encoding: "utf8",
  });
  const told = /run cd "([^"]*)" && ao close "([^"]*)" to remove it too\./u.exec(shell.stdout);
  expect(shell.stdout).toContain("since a shell whose folder is gone fails its next command");
  expect(told?.slice(1)).toEqual([dirname(file), basename(file)]);
  const again = await runAo(["close", join(told?.[1] ?? "", told?.[2] ?? "")], {});
  expect({ again: again.exit, gone: !existsSync(folder) }).toEqual({ again: 0, gone: true });
});
