// The style of a header's or footer's paragraphs has its line in styles.md, as a body line's style has, and a look
// written on that line is saved for its paragraphs. A second line typed for a style that has its line is refused with
// that line's number, where the save dropped it and said no change was needed.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new file with a header and a line of body, saved. */
async function withHeader(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  writeFileSync(`${file}.ao/header-footer.md`, "[section 1 · header]\nHive notes\n");
  editBody(file, (ls) => [
    "Frames were checked.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

const stylesOf = (file: string): string[] =>
  readFileSync(`${file}.ao/styles.md`, "utf8").split("\n");
const setStyles = (file: string, lines: readonly string[]): void =>
  writeFileSync(`${file}.ao/styles.md`, lines.join("\n"));

/** The w:style element of `id` in the file's styles part. */
const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "word/styles.xml"),
  )?.[0] ?? "";

it("shows the Header style's line, and saves a look written on it", async () => {
  const file = await withHeader("Hive notes.docx");
  const lines = stylesOf(file);
  const header = lines.findIndex((l) => l.startsWith("[Header] "));
  expect(header, lines.join("\n")).toBeGreaterThan(0);
  const look = "[Header]    Calibri 8 · colour 7F7F7F";
  setStyles(file, lines.map((l, k) => (k === header ? look : l)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(out.text).toContain("its 1 paragraph in the headers and footers follow");
  const xml = styleXml(file, "Header");
  expect([xml.includes('<w:sz w:val="16"/>'), xml.includes('<w:color w:val="7F7F7F"/>')]).toEqual([
    true,
    true,
  ]);
});

it("refuses a second line for a style, naming the line it has", async () => {
  const file = await withHeader("Frame notes.docx");
  editBody(file, (ls) => ["## Frames", ...ls]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const lines = stylesOf(file);
  const heading = lines.findIndex((l) => l.startsWith("##  "));
  setStyles(file, lines.flatMap((l, k) => (k === heading ? [l, "[Heading 2]  Calibri 20"] : [l])));
  const out = await runAo(["save", file], {});
  const said = `styles.md line ${heading + 1} is the style Heading 2's: write its new look there`;
  expect({ exit: out.exit, said: out.text.split("\n")[1] }).toEqual({
    exit: 1,
    said: `- styles.md line ${heading + 2}: ${said}, and delete this one.`,
  });
});
