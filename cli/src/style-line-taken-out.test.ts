// styles.md written over with fewer lines, as an agent that sets only the file's properties does: a style's line, the
// heading or the properties line taken out asks nothing of the file, so the save writes the rest, says the line is back
// and leaves styles.md whole. A style's line on the file's first line is read as any other, and a word no look reads
// is named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;

const stylesOf = (file: string): string => join(`${file}.ao`, "styles.md");
const stylesText = (file: string): string => readFileSync(stylesOf(file), "utf8");
const editStyles = (file: string, edit: (lines: string[]) => string[]): void =>
  writeFileSync(stylesOf(file), edit(stylesText(file).split("\n")).join("\n"));

/** An open file of two headings' styles and body text. */
async function hives(): Promise<string> {
  const file = wordFile(
    "Hive log.docx",
    [para("Hive log", "Heading1"), para("Spring", "Heading2"), para("The bees flew early.")].join(""),
  );
  await runAo(["open", file], {});
  return file;
}
const isProperties = (l: string): boolean => l.startsWith("File properties:");

it("styles.md written over with its properties line alone saves the properties, and the rest is back", async () => {
  const file = await hives();
  const had = stylesText(file);
  editStyles(file, (ls) =>
    ls.filter(isProperties).map((l) => l.replace(/title "[^"]*"/u, 'title "Hives in spring"')),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain(
    "note: styles.md: the lines of Normal, Heading 1, Heading 2, taken out, are written again",
  );
  expect(saved.text).not.toContain("left in your files as you wrote them");
  expect(stylesText(file)).toBe(had.replace(/title "[^"]*"/u, 'title "Hives in spring"'));
});

it("a style's line alone taken out writes nothing, says so and is back", async () => {
  const file = await hives();
  const had = stylesText(file);
  editStyles(file, (ls) => ls.filter((l) => !l.includes("Heading 2 · ")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("nothing was written, since the lines you took out of styles.md");
  expect(saved.text).toContain("styles.md: the line of Heading 2, taken out, is written again");
  expect(stylesText(file)).toBe(had);
});

it("the properties line taken out clears none of them, and the body's change is written", async () => {
  const file = await hives();
  const had = stylesText(file).split("\n").find(isProperties);
  editStyles(file, (ls) => ls.filter((l) => !isProperties(l)));
  editBody(file, (ls) => ls.map((l) => l.replace("early", "late")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("the file's properties line taken out here is written again");
  expect(mainXml(file)).toContain("The bees flew late.");
  expect(stylesText(file).split("\n").find(isProperties)).toBe(had);
});

it("a style's line on the first line of styles.md is read, its new look written", async () => {
  const file = await hives();
  editStyles(file, (ls) => {
    const at = ls.findIndex((l) => l.includes("Heading 1 · "));
    return ls.slice(at).map((l, k) => (k === 0 ? l.replace(/(Heading 1 · \S+) \d+/u, "$1 31") : l));
  });
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file, "/word/styles.xml")).toContain('<w:sz w:val="62"/>');
});

it("a word of a style's line that no look reads is named", async () => {
  const file = await hives();
  editStyles(file, (ls) =>
    ls.map((l) => (l.includes("Heading 2 · ") ? l.replace(/( · )(\d+ lines?)$/u, "$1colour 2F54 · $2") : l)),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(1);
  expect(saved.text).toMatch(/styles\.md line \d+: "colour 2F54" is not written\. styles\.md changes/u);
});

it("a style's line typed again under its own tag is that line's new look", async () => {
  const file = await hives();
  editStyles(file, (ls) =>
    ls.map((l) => (l.startsWith("no marker") ? "[Normal]   Cambria 12 · 6 pt after" : l)),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(stylesText(file)).toMatch(/^no marker +Normal · Cambria 12 · 6 pt after · 1 line$/mu);
});
