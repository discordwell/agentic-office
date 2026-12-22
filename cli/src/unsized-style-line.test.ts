// A Word file that gives a style no size, as other programs write files: its line in styles.md shows its font and marks
// alone, or no face at all. A face typed there is written as on any line, the font, the size and the marks that differ;
// a word that is no face is refused with the form a face takes.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  DEFAULT_LIMITS,
  openPackage,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const STYLES = "/word/styles.xml" as PartName;
const FONT_ALONE =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:rPrDefault></w:docDefaults>';
const NOTHING = "<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>";

/** A file of two paragraphs opened, its styles part these defaults and a Normal that says nothing. */
async function opened(defaults: string): Promise<string> {
  const p = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const file = wordFile("Skiff hire.docx", p("Skiffs go out from nine.") + p("Each skiff seats four."));
  const read = openPackage(readFileSync(file), DEFAULT_LIMITS);
  if (!read.ok) throw new Error(read.refusal.detail);
  const text = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${defaults}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
  const made = replaceParts(read.doc, [{ part: STYLES, text }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  writeFileSync(file, savePackage(made.doc));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}
const normalLine = (file: string): string =>
  readFileSync(join(`${file}.ao`, "styles.md"), "utf8")
    .split("\n")
    .find((l) => l.startsWith("no marker")) ?? "";

/** The save after the Normal line's words are `words`. */
async function typed(file: string, words: string) {
  const at = join(`${file}.ao`, "styles.md");
  const line = `no marker   Normal · ${words} · 2 lines`;
  writeFileSync(at, readFileSync(at, "utf8").replace(normalLine(file), line));
  return runAo(["save", file], {});
}
/** The run properties of the saved Normal. */
const face = (file: string): string =>
  /w:styleId="Normal">[\s\S]*?<w:rPr>([\s\S]*?)<\/w:rPr><\/w:style>/u.exec(mainXml(file, STYLES))?.[1] ?? "";

it("takes a font and a size typed where the line shows neither", async () => {
  const file = await opened(NOTHING);
  expect(normalLine(file)).toBe("no marker   Normal · 2 lines");
  const saved = await typed(file, "Georgia 11 bold · 6 pt after");
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("no font or size, not bold → Georgia 11 pt bold");
  expect(face(file)).toMatch(/<w:rFonts [^>]*w:ascii="Georgia"/u);
  expect(face(file)).toContain('<w:sz w:val="22"/>');
  expect(face(file)).toContain("<w:b/>");
  expect(normalLine(file)).toBe("no marker   Normal · Georgia 11 bold · 6 pt after · 2 lines");
});

for (const [words, font, size] of [
  ["Arial 11", null, "22"],
  ["Georgia", "Georgia", null],
  ["Georgia 11", "Georgia", "22"],
  ["Arial bold", null, null],
] as const)
  it(`takes "${words}" typed where the line shows Arial alone, and writes only what differs`, async () => {
    const file = await opened(FONT_ALONE);
    expect(normalLine(file)).toBe("no marker   Normal · Arial · 2 lines");
    const saved = await typed(file, words);
    expect(saved.exit, saved.text).toBe(0);
    expect(/w:ascii="([^"]+)"/u.exec(face(file))?.[1] ?? null).toBe(font);
    expect(/<w:sz w:val="(\d+)"/u.exec(face(file))?.[1] ?? null).toBe(size);
    expect(face(file).includes("<w:b/>")).toBe(words.endsWith("bold"));
    expect(normalLine(file)).toBe(`no marker   Normal · ${words} · 2 lines`);
  });

it("refuses a word that is no face, by that word, with the form a face takes", async () => {
  const none = await typed(await opened(NOTHING), "sparkly");
  expect(none.exit).toBe(1);
  expect(none.text).toContain('"sparkly" is not written. ');
  expect(none.text).toContain("as <font> N bold");
  const beside = await typed(await opened(FONT_ALONE), "Arial 11 · sparkly");
  expect(beside.exit).toBe(1);
  expect(beside.text).toContain('"sparkly" is not written. ');
});
