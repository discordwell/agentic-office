// styles.md shows a style's face as "Calibri 11", and body.md a line's as "Calibri 11 pt". A size typed in styles.md
// with its unit, as body.md writes one, is that size.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const SHOWN = "Calibri 11 · 8 pt after";
/** A new file of one line, saved. */
async function saved(): Promise<string> {
  const file = written("Lock notes.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => ["The gate opens at six.", ...ls.filter((l) => l.includes("⟦end of"))]);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}
const stylesPath = (file: string): string => join(`${file}.ao`, "styles.md");
/** The line of the style Normal in styles.md. */
const normal = (file: string): string =>
  readFileSync(stylesPath(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("no marker")) ?? "";
/** A save with `words` typed for the Normal style's face and space after. */
async function typed(file: string, words: string) {
  const text = readFileSync(stylesPath(file), "utf8");
  expect(normal(file)).toContain(SHOWN);
  writeFileSync(stylesPath(file), text.replace(SHOWN, words));
  return runAo(["save", file], {});
}
const normalXml = (file: string): string =>
  /<w:style [^>]*w:styleId="Normal"[^>]*>[\s\S]*?<\/w:style>/u.exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

describe("a style's size typed with its unit", () => {
  it.each([
    ["Arial 20 pt · 8 pt after", "Arial 20 · 8 pt after"],
    ["Arial 20pt · 8 pt after", "Arial 20 · 8 pt after"],
    ["Arial 20 pt bold · 8 pt after", "Arial 20 bold · 8 pt after"],
    ["Arial 20 pt, 6 pt after", "Arial 20 · 6 pt after"],
  ])("%s", async (words, shown) => {
    const file = await saved();
    const out = await typed(file, words);
    expect(out.exit, out.text).toBe(0);
    expect(normal(file)).toContain(shown);
    expect(normalXml(file)).toContain('<w:sz w:val="40"/>');
    expect(normalXml(file)).toContain('w:ascii="Arial"');
  });
});

it("a size typed with no font is refused with the font it goes with", async () => {
  const file = await saved();
  const out = await typed(file, "20 pt · 8 pt after");
  expect(out.exit, out.text).toBe(1);
  expect(out.text).toContain("its size goes with its font, as Calibri 20.");
});

it("an indent typed on a style's line is refused by its name, not read as a font of 18 pt", async () => {
  const file = await saved();
  const out = await typed(file, "indent 18 pt · 8 pt after");
  expect(out.exit, out.text).toBe(1);
  expect(out.text).toContain('"indent 18 pt" is not written.');
  expect(normalXml(file)).not.toContain("indent");
});
