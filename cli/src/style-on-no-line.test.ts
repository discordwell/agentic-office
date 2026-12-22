// A line of styles.md for a style no paragraph has once the save is done is written to the style: one whose lines the
// same save gave another style, and one the file defines or Word has that no line took yet.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

/** A file with two headings of level 2, saved and open again. */
async function lofts(): Promise<string> {
  const file = written("Lofts.docx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], {});
  editBody(file, (ls) => [
    "# Quay stores",
    "## Nets",
    "In the net loft.",
    "## Sails",
    "In the sail loft.",
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

function editStyles(file: string, edit: (lines: string[]) => string[]): void {
  const path = join(`${file}.ao`, "styles.md");
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
}
/** `rows` typed above the line that lists the styles on no line. */
const typed =
  (...rows: string[]) =>
  (lines: string[]): string[] =>
    lines.flatMap((l) => (l.startsWith("Defined, on no line yet") ? [...rows, l] : [l]));

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
])("in a %s save, the look of a style on no line", (_, flags) => {
  it("is written where the same save gives the style's lines another, whose look it changes too", async () => {
    const file = await lofts();
    editBody(file, (ls) => ls.map((l) => l.replace("} ## ", "} ### ")));
    editStyles(file, (ls) =>
      typed("[Heading 3]  Georgia 12 bold")(
        ls.map((l) => (l.startsWith("## ") ? l.replace(/Heading 2 · \w+ \d+ bold/u, "Heading 2 · Georgia 15 bold") : l)),
      ),
    );
    const out = await runAo(["save", file, ...flags], {});
    expect({
      exit: out.exit,
      old: styleXml(file, "Heading2").includes('<w:sz w:val="30"/>'),
      now: styleXml(file, "Heading3").includes('w:ascii="Georgia"'),
      moved: mainXml(file).match(/<w:pStyle w:val="Heading3"\/>/gu)?.length,
      said: out.text.match(/no line has this style, so its look shows once one takes it/gu)?.length,
    }).toEqual({ exit: 0, old: true, now: true, moved: 2, said: 1 });
  });

  it("is written for two styles in one save, and a line that takes one later has it", async () => {
    const file = await lofts();
    editStyles(file, typed("[Quote]  Georgia 11 italic", "[Subtitle]  Georgia 13"));
    const out = await runAo(["save", file, ...flags], {});
    expect({
      exit: out.exit,
      quote: styleXml(file, "Quote").includes('w:ascii="Georgia"'),
      subtitle: styleXml(file, "Subtitle").includes('<w:sz w:val="26"/>'),
      body: mainXml(file).includes("Georgia"),
    }).toEqual({ exit: 0, quote: true, subtitle: true, body: false });
    editBody(file, (ls) => ls.map((l) => l.replace("In the net loft.", "[Quote] In the net loft.")));
    const later = await runAo(["save", file, ...flags], {});
    expect(later.exit, later.text).toBe(0);
    expect(later.text).toContain("Georgia 11 pt italic");
  });
});

it("a look typed for a style on no line keeps what the line does not say of it", async () => {
  const file = await lofts();
  const was = styleXml(file, "Heading3");
  editStyles(file, typed("[Heading 3]  Georgia 12 bold", "[Quote]  Georgia 12 italic", "[Subtitle]  centered"));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  const spacing = /<w:spacing [^>]*\/>/u;
  expect(styleXml(file, "Heading3")).toContain(spacing.exec(was)?.[0]);
  expect(styleXml(file, "Heading3")).toContain("<w:keepNext/>");
  // Word's own Quote, defined by this save: its colour and the space before and after it are Word's.
  expect(styleXml(file, "Quote")).toContain('<w:color w:val="404040"');
  expect(styleXml(file, "Quote")).toMatch(/w:before="200"/u);
  expect(styleXml(file, "Subtitle")).toContain('<w:jc w:val="center"/>');
  expect(styleXml(file, "Subtitle")).toContain('<w:color w:val="595959"/><w:sz w:val="28"/>');
  expect(out.text).not.toMatch(/space (?:before|after) [\d.]+ pt →|colour \w+ → /u);
});

it("a line for a style neither the file nor Word has says that a save makes none", async () => {
  const file = await lofts();
  editStyles(file, typed("[Tide note]  Georgia 9 italic"));
  const out = await runAo(["save", file], {});
  expect(out.exit).toBe(1);
  expect(out.text).toContain("The document has no paragraph style Tide note, and a save makes no style of a new name");
});
