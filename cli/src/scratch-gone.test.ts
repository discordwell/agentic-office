// The folder ao names for scripts and scratch files, work/ beside the document, goes with a close where it is empty or
// holds only pages that ao look drew into it. One with a file of anyone else's stays, named, and so does one beside
// another open document, whose scripts go there too.
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const opened = async (): Promise<{ file: string; work: string }> => {
  const file = wordFile("Lichen memo.docx", para("Lichen grows slowly."));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return { file, work: join(dirname(file), "work") };
};
const closed = async (file: string): Promise<string> => {
  const said = await runAo(["close", file], NO_RENDERER);
  expect(said.exit, said.text).toBe(0);
  return said.text;
};

describe("a close beside a work/ folder", () => {
  it("takes an empty one away, the empty folders in it too", async () => {
    const { file, work } = await opened();
    mkdirSync(join(work, "out"), { recursive: true });
    await closed(file);
    expect(existsSync(work)).toBe(false);
  });

  it("takes away one that holds only pages a look drew there, and says so", async () => {
    const { file, work } = await opened();
    const env = drawing([["Lichen grows slowly."], ["It feeds on light."]]);
    expect((await runAo(["look", file, "--out", join(work, "after")], env)).exit).toBe(0);
    const text = await closed(file);
    expect(text).toContain(`Removed ${work}/ too: it held only 2 page images that ao look drew.`);
    expect(existsSync(work)).toBe(false);
  });

  it("leaves and names one where a drawn page was written over, or that holds a script beside the pages", async () => {
    for (const name of ["page-01.png", "fix.py"]) {
      const { file, work } = await opened();
      expect((await runAo(["look", file, "--out", work], drawing([["Lichen grows slowly."]]))).exit).toBe(0);
      writeFileSync(join(work, name), "mine\n");
      expect(await closed(file)).toContain(`Left: ${work}/ holds ${name === "fix.py" ? "2 files" : "1 file"}.`);
      expect(readFileSync(join(work, name), "utf8")).toBe("mine\n");
    }
  });

  it("leaves an empty one while another document beside it is open, and takes it with that one's close", async () => {
    const { file, work } = await opened();
    const other = join(dirname(file), "Sedge memo.docx");
    expect((await runAo(["new", other], NO_RENDERER)).exit).toBe(0);
    mkdirSync(work);
    await closed(file);
    expect(existsSync(work)).toBe(true);
    await closed(other);
    expect(existsSync(work)).toBe(false);
  });
});
