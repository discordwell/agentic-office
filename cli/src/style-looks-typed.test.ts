// An item of a style's line of styles.md in the words people use for it, `space after 6 pt`, `center` or `navy`, is that
// look of the style, where the save refused it; a rule's width beside it is no size of the style's words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** The Normal style's XML after a save with `item` typed in place of its room after. */
async function typed(item: string) {
  const file = written("Lock notes.docx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], {});
  editBody(file, (ls) => ["The gate opens at six.", ...ls.filter((l) => l.includes("⟦end of"))]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "styles.md");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^no marker .* · 8 pt after · /mu);
  writeFileSync(path, text.replace(/^(no marker .*) · 8 pt after · /mu, `$1 · ${item} · `));
  const out = await runAo(["save", file], {});
  const xml = /<w:style [^>]*w:styleId="Normal"[^>]*>.*?<\/w:style>/su.exec(mainXml(file, "/word/styles.xml"))?.[0] ?? "";
  return { ...out, xml };
}

it.each([
  ["space after 6 pt", /<w:spacing [^>]*w:after="120"/u],
  ["space before 12 pt, space after 6 pt", /<w:spacing (?=[^>]*w:before="240")(?=[^>]*w:after="120")/u],
  ["center", /<w:jc w:val="center"\/>/u],
  ["text color C00000", /<w:color w:val="C00000"\/>/u],
  ["red", /<w:color w:val="FF0000"\/>/u],
  ["line spacing 1.5", /<w:spacing [^>]*w:line="360"/u],
  ["font: Georgia, 14 pt", /<w:rFonts [^>]*w:ascii="Georgia"[^]*<w:sz w:val="28"\/>/u],
])("%s", async (item, holds) => {
  const { exit, text, xml } = await typed(item);
  expect(exit, text).toBe(0);
  expect(xml).toMatch(holds);
  expect(text).toContain(`\`${item}\` read as \``);
});

it.each(["boxed, 1 pt", "border bottom 1 pt", "letter spacing 1 pt"])("%s sets no size of the style's words", async (item) => {
  const { exit, xml } = await typed(item);
  expect(exit).toBe(1);
  expect(xml).not.toMatch(/<w:sz w:val="[1-9]"\/>/u);
});
