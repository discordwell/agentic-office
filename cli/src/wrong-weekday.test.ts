// A save of a Word file, a workbook and a deck says in its receipt what of its own words is wrong or set otherwise than
// the file sets it: a day of the week that is not its date's, once.
import { readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

test("a day that is not its date's is said by the save that writes it, in each kind of file, and by no later one", async () => {
  const opens = "The fair opens on Friday 5 May 2027.";
  for (const [name, path, words] of [["fair.docx", "body.md", `${opens}\n`], ["fair.xlsx", "sheets/Sheet1.md", `A1: ${opens}\n`], ["fair.pptx", "slides/01a.md", `# slide · layout "Title Only"\ntitle: ${opens}\n`]] as const) {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], { PATH: "" })).exit).toBe(0);
    writeFileSync(join(`${file}.ao`, path), words);
    const first = await runAo(["save", file], { PATH: "" });
    expect([name, first.exit, /"Friday 5 May 2027" \([^)]+\), but 5 May 2027 is a Wednesday/u.test(first.text)]).toEqual([name, 0, true]);
    const at = join(`${file}.ao`, path.startsWith("slides") ? `slides/${readdirSync(join(`${file}.ao`, "slides")).sort().at(-1) ?? ""}` : path);
    writeFileSync(at, readFileSync(at, "utf8").replace("The fair", "The goose fair"));
    const next = await runAo(["save", file], { PATH: "" });
    expect([name, next.exit, next.text.includes("is a Wednesday")]).toEqual([name, 0, false]);
  }
});
