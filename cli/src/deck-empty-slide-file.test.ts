// A slide's file emptied but not deleted, as a script that opens it for writing and then fails leaves it: the slide
// stays, the save refuses the file whole with what to write, and the folder shows the slide's lines again.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("keeps a slide whose file is emptied, and says to delete the file to delete the slide", async () => {
  const file = written("Ottercombe.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  for (const [name, title, words] of [
    ["01a.md", "Dunlin tally", "Lugworm beds at the barrow"],
    ["01b.md", "Dunlin pay", "Two shrimp a dive"],
  ])
    writeFileSync(
      join(`${file}.ao`, "slides", name ?? ""),
      [`# slide · layout "${layout}"`, `title: ${title}`, "content:", `  ${words}`, ""].join("\n"),
    );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  writeFileSync(path, "");
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/slide \{[a-z0-9]+\} deleted/u);
  expect(s.text).toMatch(/: not written: .*to delete the slide, delete its file; else write its lines/u);
  const back = await reread(file, 2);
  expect(back).toMatch(/^ {2}\{[a-z0-9]+\} Dunlin tally$/mu);
  expect(back).toMatch(/^ {2}\{[a-z0-9]+\} (?:• )?Lugworm beds at the barrow$/mu);
  expect(readFileSync(path, "utf8")).toMatch(/Dunlin tally/u);
});
