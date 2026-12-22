// A heading whose one word is wider than its card breaks inside that word, where the cards' arrows keep them in a row and
// no size they take holds it: the save's flag names the word and what gives it room, never a piece of the word as a lone
// last line; a new card's short last line is no fault.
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
    `# slide · layout "${layout}"\ntitle: five tips for a moor walk\ncontent: pieces · row · join arrow\n${[
      card("pack two maps", "map", "paper first"),
      card("check the tides", "waves", "low water only"),
      card("carry spare socks", "footprints", "wet feet tire"),
      card("ring the lamplightersandchimneysweepers first", "phone", "they know the paths"),
      card("leave a note", "sticky-note", "say when back"),
    ].join("")}`,
  );
  const saved = (await ao("save", file)).text;
  expect(saved).toMatch(
    /⚑ "ring the lamplightersandchimneysweepers first" breaks "lamplightersandchimneysweepers" inside the word, which is wider than its box: give it a larger w, a smaller `text N pt`, or a shorter word/u,
  );
  expect(saved).not.toMatch(/"ring the lamplightersandchimneysweepers first" leaves /u);
  expect(saved).not.toMatch(/alone on its last line/u);
});

/** A new deck with a second slide of these lines under its title; the save's text. */
async function saved(name: string, lines: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02a.md"),
    [`# slide · layout "${layout}"`, "title: what the lamp room holds", ...lines, ""].join("\n"),
  );
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return s.text;
}

it("flags no word where the words hold their own line break and both lines fit", async () => {
  const text = await saved("lamp room.pptx", [
    "content:",
    "- five wicks↵iron hood",
    "- a brass key",
    "text box · x 9.00 y 5.00 w 2.00 h 0.80 · text 14 pt: five wicks↵iron hood",
  ]);
  expect(text).toMatch(/a text box added: "five wicks↵iron hood"/u);
  expect(text).not.toMatch(/inside the word/u);
});

it("names the word a narrow box breaks inside itself on a line after a written line break", async () => {
  const text = await saved("lamp guild.pptx", [
    "content:",
    "- a brass key",
    "text box · x 9.00 y 4.00 w 2.00 h 1.60 · text 14 pt: iron hood↵the lamplightersandchimneysweepers meet",
  ]);
  expect(text).toMatch(/breaks "lamplightersandchimneysweepers" inside the word, which is wider than its box/u);
});

it("names a word broken on the line straight after a written line break without the word before the break", async () => {
  const text = await saved("lamp watch.pptx", [
    "content:",
    "- a brass key",
    "text box · x 9.00 y 4.00 w 2.00 h 1.60 · text 14 pt: iron hood↵lamplightersandchimneysweepers meet",
  ]);
  expect(text).toMatch(/breaks "lamplightersandchimneysweepers" inside the word, which is wider than its box/u);
});

it("flags no word where a line after a written line break ends at a hyphen", async () => {
  const text = await saved("lamp trade.pptx", [
    "content:",
    "- a brass key",
    "text box · x 9.00 y 4.00 w 2.00 h 1.60 · text 14 pt: iron hood↵lamplighters-chimneysweepers",
  ]);
  expect(text).toMatch(/a text box added: "iron hood↵lamplighters-chimneysweepers"/u);
  expect(text).not.toMatch(/inside the word/u);
});
