// A text box's line whose word is changed to a shape's: a save makes no box another kind, so it says the line of a new
// one to write in its place, which gives that shape with the box's words, size and place in one more save.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

it.each([
  ["a word on its line", ": Jars washed", ["Jars washed"]],
  ["paragraphs under it", "\n  Jars washed\n  Jars filled", ["Jars washed", "Jars filled"]],
])("says the line of a new shape for a text box with %s", async (_, words, held) => {
  const { file } = await newDeck(
    `# slide · layout "Title Only"\ntitle: Three jobs\ntext box · x 1.00 y 2.00 w 5.00 h 1.00 · text 20 pt${words}`,
  );
  const path = slidePath(file, 2);
  const text = (): string => readFileSync(path, "utf8");
  writeFileSync(path, text().replace(/^(\{[a-z0-9]+\}) text box · /mu, "$1 rounded rectangle · "));
  const save = await ao("save", file);
  expect(save.exit).toBe(1);
  const line = /write a new one's line in its place, with no anchor, `([^`]+)`/u.exec(save.text)?.[1] ?? "";
  expect(line, save.text).toMatch(/^rounded rectangle · x 1\.00 y 2\.00 w 5\.00 h 1\.00 · .*text 20 pt/u);
  const lines = text().split("\n");
  const at = lines.findIndex((l) => l.includes(" rounded rectangle · "));
  lines[at] = line;
  for (let k = at + 1; lines[k]?.startsWith("  {") === true; k++) lines[k] = (lines[k] ?? "").replace(/\{[a-z0-9]+\} /u, "");
  writeFileSync(path, lines.join("\n"));
  const last = await ao("save", file);
  expect(last.exit, last.text).toBe(0);
  expect(text()).not.toContain("text box");
  const now = text().slice(text().indexOf("} rounded rectangle · x 1.00 y 2.00 w 5.00 h 1.00"));
  expect(now).toMatch(/^[^\n]*text 20 pt/u);
  for (const w of held) expect(now).toContain(w);
});
