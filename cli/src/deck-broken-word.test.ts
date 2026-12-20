// A heading whose one word is wider than its card breaks inside that word: the save's flag names the word and what
// gives it room, never a piece of the word as a lone last line, and a real lone last line keeps its own flag.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("names a word a narrow card breaks inside itself, with what gives it room", async () => {
  const file = written("moor walk.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const card = (heading: string, icon: string, text: string): string =>
    `  - heading: ${heading}\n    icon: ${icon}\n    text: ${text}\n`;
  writeFileSync(
    join(`${file}.ao`, "slides/02a.md"),
    `# slide · layout "${layout}"\ntitle: five tips for a moor walk\ncontent: pieces · row\n${[
      card("pack two maps", "map", "paper first"),
      card("check the tides", "waves", "low water only"),
      card("carry spare socks", "footprints", "wet feet tire"),
      card("ring the chimneysweepers first", "phone", "they know the paths"),
      card("leave a note", "sticky-note", "say when back"),
    ].join("")}`,
  );
  const saved = (await ao("save", file)).text;
  expect(saved).toMatch(
    /⚑ "ring the chimneysweepers first" breaks "chimneysweepers" inside the word, which is wider than its box: give it a larger w, a smaller `text N pt`, or a shorter word/u,
  );
  expect(saved).not.toMatch(/"ring the chimneysweepers first" leaves /u);
  expect(saved).toMatch(/⚑ "they know the paths" leaves "the paths" alone on its last line/u);
});
