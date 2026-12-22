// A series typed under a chart with no quotes round its name, or without the word: the refusal gives the line that adds
// it, where it named a text box.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function rows(layout: string, ...lines: readonly string[]): Promise<string> {
  const file = written("Rows.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${[`# slide · layout "${layout}"`, "title: Leek rows", ...lines].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** `lines` put after the line of slide 2 that holds `words`, and a save. */
async function after(file: string, words: string, ...lines: readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
  const text = readFileSync(slidePath(file, 2), "utf8").split("\n");
  writeFileSync(slidePath(file, 2), text.flatMap((l) => (l.includes(words) ? [l, ...lines] : [l])).join("\n"));
  return ao("save", file);
}

it("names the line that adds a series typed without its quotes or its word", async () => {
  const file = await rows("Title Only", "chart column · x 0.60 y 1.85 w 6.00 h 3.50", "  categories: Hedge · Wall", '  series "Leeks": 41 · 36');
  for (const typed of ["series Peas: 3 · 4", "Peas: 3 · 4"]) {
    const s = await after(file, 'series "Leeks"', `  ${typed}`);
    expect(s.exit).toBe(1);
    expect(s.text).toContain(`"${typed}" is no line of a chart: a series is written \`series "Peas": 3 · 4\``);
    writeFileSync(slidePath(file, 2), readFileSync(slidePath(file, 2), "utf8").split("\n").filter((l) => l.trim() !== typed).join("\n"));
  }
  expect((await after(file, 'series "Leeks"', '  series "Peas": 3 · 4')).exit).toBe(0);
});
