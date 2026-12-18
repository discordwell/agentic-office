// A paragraph style only table cells use has its line in styles.md, its cells counted with the body's lines, and a
// change typed on that line is written to the style, as a body line's style's is.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const stylesOf = (file: string): string => readFileSync(join(`${file}.ao`, "styles.md"), "utf8");

/** A new Word file with a line, then a table whose cells hold a heading and a titled line, saved. */
async function crates(): Promise<string> {
  const file = written("Crates.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    "Top.",
    "| Crate ¶ # Box 1 ¶ Class nets |",
    "| Crate ¶ # Box 2 ¶ [Title] Class rope |",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  const out = await runAo(["save", file], {});
  expect(out.text).not.toMatch(/Not saved/u);
  return file;
}

describe("a style only cells use", () => {
  it("has its line in styles.md, its cells counted with the body's lines", async () => {
    const styles = stylesOf(await crates());
    expect(styles).toMatch(/^#\s+Heading 1 · .* · 2 lines$/mu);
    expect(styles).toMatch(/^\[Title\]\s+.* · 1 line$/mu);
    // Top., the paragraph after the table, and the cells' three plain paragraphs.
    expect(styles).toMatch(/^no marker\s+Normal · .* · 5 lines$/mu);
    expect(styles).not.toMatch(/Defined, on no line yet: .*\[Heading 1\]/u);
  });

  for (const track of [false, true])
    it(`takes a change typed on its line${track ? ", tracked" : ""}`, async () => {
      const file = await crates();
      if (track) expect((await runAo(["open", file, "--track", "--fresh"], {})).exit).toBe(0);
      const path = join(`${file}.ao`, "styles.md");
      const was = readFileSync(path, "utf8");
      const line = /^#\s+Heading 1 · .*$/mu.exec(was)?.[0] ?? "";
      expect(line).toMatch(/ pt before · /u);
      writeFileSync(path, was.replace(line, line.replace(/[\d.]+ pt before/u, "30 pt before")));
      const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(out.text).not.toMatch(/Not saved/u);
      expect(out.text).toContain(
        "styles.md line 4: the Heading 1 style spaced, for all its paragraphs: 30 pt before",
      );
      const heading = /<w:style [^>]*w:styleId="Heading1"[\s\S]*?<\/w:style>/u.exec(
        mainXml(file, "/word/styles.xml"),
      )?.[0];
      expect(heading).toMatch(/<w:spacing [^>]*w:before="600"/u);
      expect(stylesOf(file)).toMatch(/^#\s+Heading 1 · .*30 pt before.* · 2 lines$/mu);
    });
});
