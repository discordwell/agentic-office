// A timeline step's date goes on its `heading:` line, as the deck guide says, and the drawing puts that line first
// whatever the order the step's lines are written in, so a step whose date is written last still draws it first.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("draws a timeline step's heading, its date, first though it is written after the step's other lines", async () => {
  const file = written("Netting.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Mending plan",
      "pieces · timeline",
      "  - label: Caulking",
      "    text: Hulls first",
      "    heading: 2031-05-03",
      "  - label: Tarring",
      "    text: Decks after",
      "    heading: 2031-06-09",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  // Each line without its bold marks; the paragraphs of the box that holds a date, in the order drawn.
  const lines = readFileSync(slidePath(file, 2), "utf8").replace(/\*/gu, "").split("\n");
  const drawn = (date: string): string[] => {
    const k = lines.findIndex((l) => l.trim().endsWith(` ${date}`));
    const head = k < 0 ? -1 : lines.slice(0, k).findLastIndex((l) => / text box · /u.test(l));
    if (head < 0) return [];
    const end = lines.findIndex((l, i) => i > head && !/^ {4}\{/u.test(l));
    return lines.slice(head + 1, end).map((l) => l.trim().replace(/^\{[a-z0-9]+\} /u, ""));
  };
  expect([drawn("2031-05-03"), drawn("2031-06-09")]).toEqual([
    ["2031-05-03", "Caulking", "Hulls first"],
    ["2031-06-09", "Tarring", "Decks after"],
  ]);
});
