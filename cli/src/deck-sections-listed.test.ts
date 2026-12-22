// A section renamed in deck.md's slide list: with the same name on its slides' head lines it is held, not called
// unwritten; alone it renames the section, as if typed on those heads; a name that no head takes, or that another
// section has, is refused and put back.
import { readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, section: string): string =>
  `# slide · layout "Title Only" · section "${section}"\ntitle: ${title}`;

/** A deck of two sections, "Peat" of two slides and "Marl" of one, after its cover. */
async function sectioned(): Promise<string> {
  const { file, saved } = await newDeck(slide("Depth", "Peat"), slide("Width", "Peat"), slide("Weight", "Marl"));
  expect(saved).not.toContain("Not written");
  return file;
}

function rewrite(file: string, name: string, from: string, to: string): void {
  const path = join(`${file}.ao`, name);
  const text = readFileSync(path, "utf8");
  expect(text).toContain(`section "${from}"`);
  writeFileSync(path, text.replace(`section "${from}"`, `section "${to}"`));
}
const slides = (file: string): string[] =>
  readdirSync(join(`${file}.ao`, "slides"))
    .sort()
    .map((x) => join("slides", x));

/** The section on each slide's head line, then the sections deck.md lists. */
function sections(file: string): string {
  const named = (name: string): string[] =>
    [...readFileSync(join(`${file}.ao`, name), "utf8").matchAll(/^#.* section "([^"]*)"/gmu)].map((m) => m[1] ?? "");
  return `${slides(file).flatMap(named).join(" ")} | ${named("deck.md").join(" ")}`;
}

it("holds a section's new name in deck.md's list where its slides' heads take it too", async () => {
  const file = await sectioned();
  rewrite(file, "deck.md", "Peat", "Loam");
  for (const s of slides(file).slice(1, 3)) rewrite(file, s, "Peat", "Loam");
  const s = await ao("save", file);
  expect(s.text).toContain('section "Peat" renamed "Loam"');
  expect(s.text).not.toContain("Not written");
  expect(s.exit).toBe(0);
  expect(sections(file)).toMatch(/Loam Loam Marl \| .*Loam Marl$/u);
});

it("renames a section by its line in deck.md's list alone", async () => {
  const file = await sectioned();
  rewrite(file, "deck.md", "Peat", "Loam⍽2");
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toContain('renamed "Loam');
  expect(sections(file)).toMatch(/Loam⍽2 Loam⍽2 Marl \| .*Loam⍽2 Marl$/u);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("refuses a name no head takes, and another section's, and puts the line back", async () => {
  const file = await sectioned();
  const refused = /- deck\.md line \d+: not written: deck\.md's slide list is read only: it is back as /u;
  rewrite(file, "deck.md", "Peat", "Marl");
  const same = await ao("save", file);
  expect(same.exit).toBe(1);
  expect(same.text).toMatch(refused);
  rewrite(file, "deck.md", "Peat", "Loam");
  for (const s of slides(file).slice(1, 3)) rewrite(file, s, "Peat", "Silt");
  const other = await ao("save", file);
  expect(other.text).toContain('section "Peat" renamed "Silt"');
  expect(other.text).toMatch(refused);
  expect(sections(file)).toMatch(/Silt Silt Marl \| .*Silt Marl$/u);
});
