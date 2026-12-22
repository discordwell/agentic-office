// A close says when the folder ao names for scripts and scratch files, work/ beside the document, holds files: it is
// left there, with how many, and what removes it. The close leaves it, as a folder of that name may be a person's own.
import { existsSync, mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A memo opened, with work/ beside it holding `files`, by path under work/. */
async function openedWith(files: readonly string[]): Promise<{ file: string; work: string }> {
  const file = wordFile("Lichen memo.docx", "<w:p><w:r><w:t>Lichen grows slowly.</w:t></w:r></w:p>");
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const work = join(dirname(file), "work");
  mkdirSync(work, { recursive: true });
  for (const f of files) {
    mkdirSync(dirname(join(work, f)), { recursive: true });
    writeFileSync(join(work, f), "x\n");
  }
  return { file, work };
}

describe("a close beside a work/ folder", () => {
  it("says it is left there, with its file count and what removes it, and leaves it", async () => {
    const { file, work } = await openedWith(["fix.py", "out/rows.csv"]);
    const closed = await runAo(["close", file], NO_RENDERER);
    expect(closed.exit).toBe(0);
    const line = closed.text.split("\n").find((l) => l.includes(`${work}/`)) ?? "";
    expect(line).toMatch(/\bleft\b/iu);
    expect(line).toContain("2 files");
    expect(line).toContain(`rm -r "${work}"`);
    expect(existsSync(join(work, "fix.py"))).toBe(true);
    expect(existsSync(join(work, "out", "rows.csv"))).toBe(true);
  });

  it("tells the one who wrote the scripts to remove them before finishing", async () => {
    const { file, work } = await openedWith(["fix.py"]);
    const closed = await runAo(["close", file], NO_RENDERER);
    const line = closed.text.split("\n").find((l) => l.includes(`${work}/`)) ?? "";
    expect(line).toContain("1 file.");
    expect(line).toContain("you wrote for this work");
    expect(line).toContain("remove them before you finish");
    expect(line).not.toContain("once nothing in it is needed");
  });

  it("says nothing of an empty one", async () => {
    const { file, work } = await openedWith([]);
    const closed = await runAo(["close", file], NO_RENDERER);
    expect(closed.exit).toBe(0);
    // Its files' line, which the others hold: where no shell runs ao, a line on the shell's folder may name it as gone.
    expect(closed.text).not.toContain(`${work}/`);
  });
});
